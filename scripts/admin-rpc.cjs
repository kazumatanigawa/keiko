// Disposable PostgreSQL database. Only the relations used by the tested RPCs are needed.
const {PGlite}=require('@electric-sql/pglite');
const {readFileSync}=require('node:fs');
const assert=require('node:assert/strict');
const migration=readFileSync('supabase/migrations/2026110101_home_hub_team_admin_saas.sql','utf8');
const functions=[...migration.matchAll(/create or replace function public\.(\w+)\([\s\S]*?\$function\$;/gi)];
const coach='10000000-0000-0000-0000-000000000001', member='10000000-0000-0000-0000-000000000002';
const team='20000000-0000-0000-0000-000000000001', other='20000000-0000-0000-0000-000000000002';
async function run(){
  const db=new PGlite();
  await db.exec(`
    create schema auth;
    create function auth.role() returns text language sql as $$ select 'service_role' $$;
    create function auth.uid() returns uuid language sql as $$ select '${member}'::uuid $$;
    create table profiles(id uuid, display_name text, status text default 'active', app_role text default 'player',
      user_type text default 'student', first_name text,last_name text,first_name_kana text,last_name_kana text,created_at timestamptz);
    create table teams(id uuid,team_name text,status text default 'active',category text default 'school',team_type text,created_at timestamptz);
    create table team_members(user_id uuid,team_id uuid,team_role text,admin_status text default 'active',access_ends_at timestamptz,joined_at timestamptz);
    create table team_subscriptions(team_id uuid,status text);
    create table student_profiles(user_id uuid,school_name text,grade text,term text,role_label text);
    create table practice_logs(id uuid default gen_random_uuid(),team_id uuid,user_id uuid,visibility text,learning text,practice_date date default current_date,
      condition int,next_action text,good_new text,memo text,created_at timestamptz default now(),updated_at timestamptz);
    create table team_notes(id uuid default gen_random_uuid(),team_id uuid,author_user_id uuid,visibility text,status text default 'active',author_name_snapshot text,title text,body text,created_at timestamptz,updated_at timestamptz);
    create table team_note_comments(id uuid,team_id uuid,note_id uuid,author_user_id uuid,status text,body text,created_at timestamptz,updated_at timestamptz);
    create table team_admin_audit_events(actor_user_id uuid,team_id uuid,action text,target_type text,target_id text,metadata jsonb);
    create table announcements(id uuid primary key,author_user_id uuid,scope text,team_id uuid,title text,body text,priority text,action_label text,action_url text,starts_at timestamptz,expires_at timestamptz,status text,updated_at timestamptz);
    create table announcement_reads(user_id uuid, announcement_id uuid);
    create table home_resources(id uuid,resource_type text,title text,description text,image_url text,destination_url text,sort_order int,created_at timestamptz,status text,starts_at timestamptz,expires_at timestamptz,audience text,team_type_filter text);
    insert into profiles(id,display_name) values ('${coach}','指導者'),('${member}','部員');
    insert into teams(id,team_name) values ('${team}','青葉'),('${other}','OUTSIDE');
    insert into team_members(user_id,team_id,team_role) values ('${coach}','${team}','coach'),('${member}','${team}','member'),('${member}','${other}','member');
    insert into practice_logs(team_id,user_id,visibility,learning) values
      ('${team}','${member}','team','公開分'),('${team}','${member}','private','PRIVATE'),('${other}','${member}','team','OUTSIDE');
    insert into team_notes(team_id,author_user_id,visibility,title) values
      ('${team}','${member}','team','共有'),('${team}','${member}','private','PRIVATE'),('${other}','${member}','team','OUTSIDE');
  `);
  for(const [sql,name] of functions){
    if(/^(keiko_is_|get_keiko_(home_hub|admin_access|scoped_admin_)|save_keiko_admin_announcement)/.test(name))await db.exec(sql);
  }
  async function rpc(name,...args){
    const query='select public.'+name+'('+args.map((_,i)=>'$'+(i+1)).join(',')+') as result';
    return (await db.query(query,args)).rows[0].result;
  }
  const access=await rpc('get_keiko_admin_access',coach);
  const overview=await rpc('get_keiko_scoped_admin_overview',coach);
  const users=await rpc('get_keiko_scoped_admin_users',coach,'',null,'',50,0);
  const profile=await rpc('get_keiko_scoped_admin_user_detail',coach,member,100);
  const sections=[];
  for(const tab of ['logs','notes','members'])sections.push(await rpc('get_keiko_scoped_admin_team_detail',coach,team,tab,50,0));
  assert.deepEqual(access.teams.map(t=>t.teamId),[team]);
  assert.deepEqual(overview.summary,{activeUsers:2,activeTeams:1,practiceLogs:1,activeNotes:1,logsLast7Days:1});
  assert.equal(users.users.find(u=>u.userId===member).practiceLogCount,1);
  assert.deepEqual(sections.map(s=>s.total),[1,1,2]);
  assert.deepEqual([profile.logs.length,profile.notes.length],[1,1]);
  assert.doesNotMatch(JSON.stringify([access,overview,users,profile,sections]),new RegExp(other+'|PRIVATE|OUTSIDE'));
  await assert.rejects(rpc('get_keiko_scoped_admin_team_detail',coach,other,'logs',50,0),/team_forbidden/);
  await assert.rejects(rpc('get_keiko_admin_access',member),/admin_required/);
  console.log('PASS T02 scoped RPCs');
  await db.exec(`update profiles set app_role='operator' where id='${coach}'; begin; set local timezone='Asia/Tokyo';`);
  const now=(await db.query('select now()::text as t')).rows[0].t;
  const future=new Date(Date.parse(now)+60000).toISOString();
  const past=new Date(Date.parse(now)-60000).toISOString();
  for(const [title,start,end,status] of [['draft',past,null,'draft'],['before',future,null,'published'],['start',now,future,'published'],['end',past,now,'published'],['archived',past,null,'archived']]){
    await rpc('save_keiko_admin_announcement',coach,null,'all',null,title,'テスト','normal','','',start,end,status);
  }
  const home=await rpc('get_keiko_home_hub',null);
  assert.deepEqual(home.announcements.map(a=>a.title),['start']);
  await db.exec('rollback');
  await db.close();
  console.log('PASS T05 home hub and publication boundaries');
}
run().catch(e=>{console.error(e.message,e.where);process.exitCode=1});
