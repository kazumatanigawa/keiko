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
const users = Array.from({length:60},(_,i)=>({
  userId:String(i+1),displayName:['青井 葵','朝倉 蓮','小川 結','森野 遥','山吹 光'][i]||`架空部員 ${i+1}`,
  teams:[teams[0]], userType:'student',status:'active',teamRole:'member',grade:'2年',
  practiceLogCount:15,noteCount:4,commentCount:3,latestActivityAt:teams[0].latestActivityAt
}));
const log = (user,i)=>({
  ...user,visibility:'team',teamName:teams[0].teamName,practiceDate:i>2?'2026-06-27':'2026-06-28',condition:4,
  learning:i===53?'長文の学び。'.repeat(20)+'<b>テスト</b>':i%2?'打ち始めに目線を合わせると、全員の音がそろった。':'腕の力を抜くと、太鼓の響きが長くなった。',
  nextAction:'基礎打ちの最初の5分は、ばちの跳ね返りを意識する。',
  goodNew:'最後の一打まで、みんなの音を聴けた。'
});
const note = user=>({
  authorUserId:user.userId,authorName:user.displayName,title:'発表会の振り返り',body:'次回は曲のつなぎを重点的に練習します。',
  visibility:'team',teamName:teams[0].teamName,createdAt:teams[0].latestActivityAt,status:'active'
});
async function check(browser,width,accessMode){
  const operator=accessMode==='operator';
  const page=await browser.newPage({viewport:{width,height:width<720?844:960},isMobile:width<720,hasTouch:width<720,
    timezoneId:'Asia/Tokyo',locale:'ja-JP',serviceWorkers:'block'});
  page.setDefaultTimeout(4000);
  const calls=[],errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  const assigned=operator?teams:teams.slice(0,2);
  function mock(p){
    const user=users.find(u=>u.userId===p.userId);
    switch(p.action){
      case 'login': return {access_token:'fake',refresh_token:'test',expires_in:3600,name:operator?'運営 花子':'指導 太郎'};
      case 'getAdminAccess': return {accessMode,teams:assigned};
      case 'getAdminOverview': return {teams:assigned,summary:{activeUsers:118,activeTeams:5,practiceLogs:1180,activeNotes:120,logsLast7Days:86}};
      case 'searchAdminUsers': {
        const matches=users.filter(u=>u.displayName.includes(p.query)&&(!p.status||u.status===p.status)&&(!p.teamId||p.teamId==='1'));
        return {users:matches.slice(p.offset,p.offset+p.limit),total:matches.length};
      }
      case 'getAdminUserDetail': return {profile:user,teams:user.teams,logs:[log(user,Number(user.userId)-1)],notes:[note(user)],comments:[]};
      case 'getAdminTeamDetail': {
        const team=assigned.find(t=>t.teamId===p.teamId);
        if(!team)throw Error('unexpected team');
        const list=p.teamId==='2'?[]:p.section==='logs'?users.map(log):p.section==='members'?users:users.map(note);
        return {team,summary:team,offset:p.offset,total:list.length,items:list.slice(p.offset,p.offset+p.limit)};
      }
      case 'getAdminAnnouncements':
      case 'saveAdminAnnouncement':
      case 'setTeamStaffRole':
        if(!operator)throw Error('unexpected operator action');
        return {};
      default: throw Error(p.action);
    }
  }
  await page.route('**/*',async route=>{
    const req=route.request();
    if(req.url()==='https://admin.invalid/')return route.fulfill({contentType:'text/html',body:html});
    if(req.method()!=='POST'||!req.url().endsWith('/functions/v1/keiko-api'))return route.abort();
    const p=req.postDataJSON();
    calls.push(p);
    try{return route.fulfill({json:{status:'ok',...mock(p)}})}
    catch(error){errors.push(error.message);return route.abort()}
  });
  const el=s=>page.locator(s).first();
  const click=async s=>width<720?el(s).tap():el(s).click();
  const wait=async s=>el(s).waitFor({state:'visible'});
  async function capture(name){
    await page.waitForTimeout(310);
    const overflow=await page.evaluate(()=>[document.documentElement,...document.querySelectorAll('.show .drawer,.table-wrap,.nav,.workspace')]
      .filter(e=>e.scrollWidth>e.clientWidth+1).map(e=>[e.className,e.scrollWidth,e.clientWidth]));
    assert.deepEqual(overflow,[],name+' '+width+' '+JSON.stringify(overflow));
    if(process.env.CAPTURES&&[390,1440].includes(width)){
      fs.mkdirSync(process.env.CAPTURES,{recursive:true});
      await page.screenshot({path:path.join(process.env.CAPTURES,name+'-'+width+'.png')});
    }
  }
  await page.goto('https://admin.invalid/');
  await el('#loginName').fill('架空管理者');
  await el('#loginPin').fill('1234');
  await click('#loginButton');
  await wait('#appShell');
  assert(!calls.some(p=>p.action==='searchAdminUsers'));
  if(operator){
    assert.equal(await el('.metric-value').innerText(),'86');
    await capture('overview');
    await click('.activity');
    await click('[data-team-tab=notes]');
    await wait('#teamTimeline .entry-author');
    await page.locator('.entry-author').nth(9).click();
    await wait('[data-tab=notes].active');
    await click('#closeDrawer');
    await wait('[data-team-tab=notes].active');
    assert(await el('#drawer').evaluate(e=>e.scrollTop>0));
    await click('[data-team-tab=members]');
    await el('.role-editor select').selectOption('coach');
    for(const confirm of [false,true]){
      page.once('dialog',d=>confirm?d.accept():d.dismiss());
      await click('[data-save-role]');
      if(confirm)await wait('#toast.show');
      assert.equal(calls.filter(p=>p.action==='setTeamStaffRole').length,Number(confirm));
    }
    await page.goBack();
    await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
    await click('#usersNavButton');
    await wait('.user-button');
    if([390,1440].includes(width))await page.waitForSelector('#toast:not(.show)',{state:'attached'});
    await capture('users');
    await el('#teamFilter').selectOption('1');
    await el('#statusFilter').selectOption('active');
    await el('#searchInput').fill('架空');
    await click('#searchButton');
    await wait('#nextButton:enabled');
    await click('#nextButton');
    await wait('[data-user-notes-id="56"]');
    await click('[data-user-notes-id]');
    await wait('[data-tab=notes].active');
    await click('#closeDrawer');
    await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
    assert.equal(await el('#searchInput').inputValue(),'架空');
    assert.equal(await el('#teamFilter').inputValue(),'1');
    assert.match(await el('#pageInfo').innerText(),/^51/);
    await click('[data-view=announcements]');
    await capture('announcement');
    await el('#announcementTitle').fill('テスト');
    await el('#announcementBody').fill('架空のお知らせ');
    for(const confirm of [false,true]){
      page.once('dialog',d=>confirm?d.accept():d.dismiss());
      await click('#announcementSubmitButton');
      if(confirm)await page.waitForFunction(()=>!document.querySelector('#announcementTitle').value);
      assert.equal(calls.filter(p=>p.action==='saveAdminAnnouncement').length,Number(confirm));
    }
  }else{
    await wait('#teamTimeline .entry');
    assert.equal(calls.at(-1).section,'logs');
    assert.equal(await page.locator('.operator-only-nav:visible').count(),0);
    await capture('coach');
    await click('.log-link');
    await wait('#logAuthor');
    await capture('log');
    await click('#logAuthor');
    await wait('#detailTimeline .entry');
    await click('#closeDrawer');
    await wait('#logAuthor');
    await click('#closeDrawer');
    await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
    await el('#teamPicker').selectOption('2');
    await wait('#teamTimeline .empty');
    await el('#teamPicker').selectOption('1');
    await click('#teamNextButton');
    await wait('[data-team-user-id="54"]');
    await el('[data-team-user-id="54"]').evaluate(e=>e.scrollIntoView({block:'center'}));
    const y=await page.evaluate(()=>scrollY);
    assert(y>0);
    await click('[data-team-user-id="54"]');
    await wait('#detailTimeline .entry');
    assert.match(await el('#detailTimeline').innerText(),/<b>テスト<\/b>/);
    await capture('detail');
    await page.goBack();
    await page.waitForFunction(()=>!document.querySelector('#appShell').inert);
    assert(Math.abs(await page.evaluate(()=>scrollY)-y)<2);
    assert.match(await el('.detail-pagination').innerText(),/^51/);
    await click('[data-team-tab=members]');
    await wait('#teamTimeline .entry-author');
    assert.equal(await page.locator('.role-editor').count(),0);
    await capture('members');
  }
  assert.deepEqual(errors,[]);
  console.log('PASS',width,accessMode);
  await page.close();
}
(async()=>{
  const browser=await browserType.launch({executablePath:process.env.CHROMIUM});
  try{
    for(const width of [390,1440,320,375,768,1024]){
      for(const role of ['operator','team_admin'])await check(browser,width,role);
    }
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1});
