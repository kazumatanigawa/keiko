// Run with Node and Playwright installed. All requests are intercepted, including login and writes.
const browserType = require('playwright')[process.env.BROWSER || 'chromium'];
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const html = fs.readFileSync(path.join(__dirname, '../admin.html'), 'utf8');
const teams = ['青葉高校 和太鼓部','夕凪太鼓','こだまジュニア','若竹太鼓の会','南風太鼓'].map((teamName,i)=>({
  teamId:String(i+1), teamName, teamType:i?'general':'student', memberCount:28-i*3,
  logCount:382-i*73, noteCount:34-i*5, latestActivityAt:`2026-06-${28-i}T08:30Z`
}));
const users = Array.from({length:51},(_,i)=>({
  userId:String(i+1),displayName:['青井 葵','朝倉 蓮','小川 結','森野 遥','山吹 光'][i]||`架空部員 ${i+1}`,
  teams:[teams[0]], userType:'student',status:'active',teamRole:'member',grade:'2年',
  practiceLogCount:15,noteCount:4,commentCount:3,latestActivityAt:teams[0].latestActivityAt
}));
users[1].displayName='長い氏名のテスト'.repeat(6);
users[1].teams=[teams[0],{...teams[1],teamName:'長い所属名'.repeat(10)}];
users[2].displayName='';
users[2].latestActivityAt=null;
users[50].displayName='架空部員51 '+ '長い氏名'.repeat(28);
const log = (user,i)=>({
  ...user,teamId:'1',visibility:'team',teamName:teams[0].teamName,practiceDate:i>2?'2026-06-27':'2026-06-28',condition:4,
  learning:i===50?'長文の学び。'.repeat(20)+'<b>テスト</b>':i%2?'打ち始めに目線を合わせると、全員の音がそろった。':'腕の力を抜くと、太鼓の響きが長くなった。',
  nextAction:'基礎打ちの最初の5分は、ばちの跳ね返りを意識する。',
  goodNew:'最後の一打まで、みんなの音を聴けた。'
});
const note = user=>({
  teamId:'1',authorUserId:user.userId,authorName:user.displayName,title:'発表会の振り返り',body:'次回は曲のつなぎを重点的に練習します。',
  visibility:'team',teamName:teams[0].teamName,createdAt:teams[0].latestActivityAt,status:'active'
});
async function check(browser,width,accessMode,count=2){
  const extra=width===390;
  const initialMode=accessMode;
  let limit=51,role='member',fail='',late=false,release;
  const gate=new Promise(resolve=>{release=resolve});
  let operator=accessMode==='operator';
  const page=await browser.newPage({viewport:{width,height:width<720?844:960},isMobile:width<720,hasTouch:width<720,
    timezoneId:'America/Los_Angeles',locale:'ja-JP',serviceWorkers:'block'});
  page.setDefaultTimeout(6500);
  const calls=[],errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  let assigned=operator?teams:teams.slice(0,count);
  function mock(p){
    const user=users.find(u=>u.userId===p.userId);
    switch(p.action){
      case 'login': return {access_token:'fake',refresh_token:'test',expires_in:3600,name:operator?'運営 花子':'指導 太郎'};
      case 'getAdminAccess': return {accessMode,teams:assigned};
      case 'getAdminOverview': return {teams:assigned,summary:!operator?{activeUsers:51,activeTeams:assigned.length,practiceLogs:51,activeNotes:51,logsLast7Days:0}:{activeUsers:118,activeTeams:5,practiceLogs:1180,activeNotes:120,logsLast7Days:86}};
      case 'searchAdminUsers': {
        const matches=users.slice(0,limit).filter(u=>u.displayName.includes(p.query)&&(!p.status||u.status===p.status)&&(!p.teamId||p.teamId==='1'));
        return {users:matches.slice(p.offset,p.offset+p.limit),total:matches.length};
      }
      case 'getAdminUserDetail': return {profile:user,teams:user.teams,logs:Array.from({length:user.userId==='1'?100:1},()=>log(user,Number(user.userId)-1)),notes:[note(user)],comments:[]};
      case 'getAdminTeamDetail': {
        const team=assigned.find(t=>t.teamId===p.teamId);
        if(!team)throw Error('unexpected team');
        const list=p.teamId==='2'?[]:p.section==='logs'?users.map(log):p.section==='members'?users.map(u=>({...u,teamRole:u.userId==='1'?role:'member'})):users.map(note);
        return {team,section:p.section,summary:{memberCount:51,logCount:51,noteCount:51,commentCount:0},offset:p.offset,total:list.length,items:list.slice(p.offset,p.offset+p.limit)};
      }
      case 'getAdminAnnouncements':
      case 'saveAdminAnnouncement':
      case 'setTeamStaffRole':
        if(!operator)throw Error('unexpected operator action');
        if(p.action==='setTeamStaffRole')role=p.role;
        return {announcements:[]};
      default: throw Error(p.action);
    }
  }
  await page.route('**/*',async route=>{
    const req=route.request();
    if(req.url()==='https://admin.invalid/')return route.fulfill({contentType:'text/html',body:html});
    if(req.method()!=='POST'||!req.url().endsWith('/functions/v1/keiko-api'))return route.abort();
    const p=req.postDataJSON();
    calls.push(p);
    if(p.action===fail){
      fail='';
      return route.abort('internetdisconnected');
    }
    if(fail==='expired'&&p.action==='searchAdminUsers'){
      fail='';
      return route.fulfill({json:{status:'error',code:'auth_required'}});
    }
    if(late&&p.action==='getAdminUserDetail'&&p.userId==='1')await gate;
    if(['saveAdminAnnouncement','setTeamStaffRole'].includes(p.action))await new Promise(r=>setTimeout(r,200));
    try{return route.fulfill({json:{status:'ok',...mock(p)}})}
    catch(error){errors.push(error.message);return route.abort()}
  });
  const el=s=>page.locator(s).first();
  const click=async s=>width<720?el(s).tap():el(s).click();
  const wait=async s=>el(s).waitFor({state:'visible'});
  async function capture(name){
    await page.waitForTimeout(80);
    const overflow=await page.evaluate(()=>[document.documentElement,...document.querySelectorAll('.show .drawer,.table-wrap,.nav,.workspace')]
      .filter(e=>e.scrollWidth>e.clientWidth+1).map(e=>[e.className,e.scrollWidth,e.clientWidth]));
    assert.deepEqual(overflow,[],name+' '+width+' '+JSON.stringify(overflow));
    if(process.env.CAPTURES&&[390,1440].includes(width)){
      fs.mkdirSync(process.env.CAPTURES,{recursive:true});
      await page.screenshot({path:path.join(process.env.CAPTURES,name+'-'+width+'.png')});
    }
  }
  const hits=action=>calls.filter(p=>p.action===action);
  async function login(){
    await el('#loginName').fill('架空管理者');
    await el('#loginPin').fill('1234');
    await click('#loginButton');
  }
  async function back(){
    await click('#closeDrawer');
    await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
  }
  const text=async s=>el(s).innerText();
  const scroll=()=>page.evaluate(()=>[scrollY,document.querySelector('.table-wrap').scrollTop]);
  console.log('Running',width,accessMode,count);
  await page.goto('https://admin.invalid/');
  await login();
  if(accessMode==='unknown'){
    await wait('#loginError:has-text("再ログイン")');
    assert(!await el('#appShell').isVisible());
    assert.equal(hits('getAdminOverview').length,0);
  }else if(operator){
    await wait('#metrics .metric');
    assert.equal(await page.locator('.metric').count(),5);
    assert.match(await text('.metric-value'),/86/);
    assert.equal(await text('#pageDescription'),'全チーム');
    assert.equal(hits('searchAdminUsers').length,0);
    await capture('overview');
    await click('#quickSearch button');
    await wait('.user-button');
    await capture('users');
    if(width===320){
      await page.addStyleTag({content:'body{font-size:32px!important;--small:28px;--body:32px;--heading:48px;--value:56px}'}).then(async style=>{
        await capture('zoom');
        await style.evaluate(node=>node.remove());
      });
    }
    if(width<=720)await click('#filterToggle');
    await el('#teamFilter').selectOption('1');
    await el('#statusFilter').selectOption('active');
    await wait('#nextButton:enabled');
    await click('#nextButton');
    await wait('[data-user-notes-id="51"]:visible');
    const link=el('[data-user-notes-id="51"]:visible');
    await link.evaluate(e=>e.scrollIntoView({block:'center'}));
    const before=await scroll();
    await click('[data-user-notes-id="51"]:visible');
    await wait('[data-tab=notes].active');
    await capture('notes');
    await back();
    const after=await scroll();
    assert(before.every((n,i)=>Math.abs(n-after[i])<2),JSON.stringify({before,after}));
    assert.equal(await el('#teamFilter').inputValue(),'1');
    assert.equal(await el('#statusFilter').inputValue(),'active');
    assert.match(await text('#pageInfo'),/^51/);
    await click('#refreshButton');
    await wait('#refreshButton:enabled');
    assert.equal(hits('searchAdminUsers').at(-1).offset,50);
    assert.equal(hits('searchAdminUsers').at(-1).status,'active');
    limit=50;
    await click('#refreshButton');
    await wait('[data-user-id="1"]');
    assert.equal(hits('searchAdminUsers').at(-1).offset,0);
    await el('#searchInput').fill('青井');
    await click('#searchButton');
    await wait('#userCount:text-is("検索結果 1人")');
    await click('#clearFilters');
    await wait('#userCount:has-text("50人")');
    if(extra){
      late=true;
      await click('[data-user-id="1"]');
      await wait('#drawerBody .loading');
      await back();
      await click('[data-user-id="2"]');
      await wait('#detailTimeline .entry');
      release();
      await page.waitForTimeout(150);
      assert.equal(await text('#drawerTitle'),users[1].displayName);
      await page.keyboard.press('Shift+Tab');
      assert(await page.evaluate(()=>document.querySelector('#drawer').contains(document.activeElement)));
      await page.keyboard.press('Escape');
      await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
      assert.equal(await page.evaluate(()=>document.activeElement.dataset.userId),'2');
      await click('[data-user-id="1"]');
      await wait('#drawerBody .kana:has-text("取得分を表示")');
      await back();
      const stamp=await text('#syncState');
      fail='searchAdminUsers';
      await click('#refreshButton');
      await wait('#userLoading button');
      assert.equal(await text('#syncState'),stamp);
      assert.equal(await text('#pageInfo'),'');
      await click('#userLoading button');
      await wait('.user-button');
      await el('#searchInput').fill('対象なし');
      await click('#searchButton');
      await wait('#userRows .empty');
      assert.match(await text('#userCount'),/0人/);
      await click('[data-view=teams]');
      await click('#teamGrid [data-team-id="1"]');
      await click('[data-team-tab=members]');
      await wait('[data-save-role]');
      assert(await el('[data-save-role]').isDisabled());
      for(const accept of [false,true]){
        await el('.role-editor select').selectOption('coach');
        page.once('dialog',d=>{
          assert.match(d.message(),/青葉高校.*青井 葵.*メンバー.*指導者/);
          return accept?d.accept():d.dismiss();
        });
        await el('[data-save-role]').evaluate(b=>{b.click();if(b.disabled)b.click()});
        if(accept)await wait('[data-role-label]:has-text("指導者")');
        assert.equal(hits('setTeamStaffRole').length,Number(accept));
        assert.equal(await el('.role-editor select').inputValue(),accept?'coach':'member');
      }
      await back();
      await click('[data-view=announcements]');
      assert.equal(await el('#announcementStatus').inputValue(),'draft');
      await el('#announcementTitle').fill('架空の稽古会');
      await el('#announcementBody').fill('集合時間を確認してください。');
      await el('#announcementPriority').selectOption('urgent');
      await el('#announcementStatus').selectOption('published');
      await el('#announcementStartsAt').fill('2030-12-15T09:00');
      await el('#announcementExpiresAt').fill('2030-12-15T08:59');
      assert(await el('#announcementSubmitButton').isDisabled());
      await el('#announcementExpiresAt').fill('2030-12-15T09:00');
      assert(await el('#announcementSubmitButton').isDisabled());
      await el('#announcementExpiresAt').fill('2030-12-15T10:00');
      await el('#announcementSubmitButton').scrollIntoViewIfNeeded();
      await capture('announcement');
      for(const accept of [false,true]){
        page.once('dialog',d=>{
          assert.match(d.message(),/全KEIKOユーザー[\s\S]*9:00.*10:00.*日本時間/);
          return accept?d.accept():d.dismiss();
        });
        await el('#announcementSubmitButton').evaluate(b=>{b.click();if(b.closest('[inert]'))b.click()});
        if(accept)await wait('#announcementResult:has-text("保存しました")');
        assert.equal(hits('saveAdminAnnouncement').length,Number(accept));
      }
      assert.equal(hits('saveAdminAnnouncement')[0].startsAt,'2030-12-15T00:00:00.000Z');
      assert.equal(await el('#announcementStatus').inputValue(),'draft');
      await wait('#announcementForm:not([inert])');
      await el('#announcementTitle').fill('保存結果不明');
      await el('#announcementBody').fill('通信断のテスト');
      const reads=hits('getAdminAnnouncements').length;
      fail='saveAdminAnnouncement';
      await click('#announcementSaveButton');
      await wait('#announcementResult:has-text("再送する前")');
      await wait('#announcementForm:not([inert])');
      assert.equal(hits('saveAdminAnnouncement').length,2);
      assert.equal(hits('getAdminAnnouncements').length,reads+1);
      await click('.sidebar-footer summary');
      await click('#logoutButton');
      await wait('#loginName');
      operator=false;
      accessMode='team_admin';
      assigned=teams.slice(0,1);
      await login();
      await wait('#teamTimeline .entry');
      assert(!await page.locator('body').innerText().then(t=>t.includes('運営 花子')));
      assert.equal(await page.locator('.operator-only-nav:visible').count(),0);
      fail='expired';
      await click('#usersNavButton');
      await wait('#loginError:has-text("再ログイン")');
      assert(!await el('#appShell').isVisible());
    }
  }else{
    await wait('#appShell');
    assert.equal(await page.locator('.operator-only-nav:visible').count(),0);
    if(count===0){
      await wait('#assignedBody:has-text("担当チームがありません")');
      assert.match(await text('#assignedBody'),/お問い合わせ/);
      assert.equal(hits('getAdminTeamDetail').length,0);
    }else{
      if(count>1){
        assert.equal(hits('getAdminTeamDetail').length,0);
        await capture('choose');
        await click('[data-choice="1"]');
      }
      await wait('#teamTimeline .entry');
      assert.equal(hits('getAdminTeamDetail')[0].section,'logs');
      assert.equal(hits('getAdminTeamDetail')[0].teamId,'1');
      assert.equal(await el('.log-link b').innerText(),'次の行動');
      await capture('coach');
      await click('.log-link');
      await wait('#logAuthor');
      await capture('log');
      await click('#logAuthor');
      await wait('#detailTimeline .entry');
      await click('#closeDrawer');
      await wait('#logAuthor');
      await back();
      if(count>1){
        await click('#switchTeam');
        await click('[data-choice="2"]');
        await wait('#teamTimeline .empty');
        await click('#switchTeam');
        await click('[data-choice="1"]');
        await wait('.entry-author');
        const author=el('[data-team-user-id="9"]');
        await author.evaluate(e=>e.scrollIntoView({block:'center'}));
        const y=await page.evaluate(()=>scrollY);
        assert(y>0);
        await click('[data-team-user-id="9"]');
        await wait('#detailTimeline .entry');
        await page.goBack();
        await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
        assert(Math.abs(await page.evaluate(()=>scrollY)-y)<2);
        await click('#teamNextButton');
        await click('[data-team-user-id="51"]');
        await wait('#detailTimeline .entry');
        assert.match(await text('#detailTimeline'),/<b>テスト<\/b>/);
        await capture('detail');
        await back();
        assert.match(await text('.detail-pagination'),/^51/);
        await click('[data-team-tab=members]');
        await wait('#teamTimeline .entry-author');
        assert.equal(await page.locator('.role-editor').count(),0);
        await capture('members');
        if(extra){
          fail='getAdminTeamDetail';
          await click('#refreshButton');
          await wait('#assignedBody .error');
          await click('#assignedBody .error button');
          await wait('[data-team-tab=members].active');
        }
      }
    }
  }
  assert.deepEqual(errors,[]);
  console.log('PASS',width,initialMode,count);
  await page.close();
}
(async()=>{
  const browser=await browserType.launch({executablePath:process.env.CHROMIUM});
  try{
    for(const width of [390,320,768,1024,1440]){
      await check(browser,width,'operator');
      await check(browser,width,'team_admin');
    }
    await check(browser,390,'team_admin',1);
    await check(browser,390,'team_admin',0);
    await check(browser,390,'unknown',0);
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1});
