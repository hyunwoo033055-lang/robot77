// 스프레드시트에 연결된 Apps Script에서만 사용합니다.
const HOME = 'https://hyunwoo033055-lang.github.io/robot77/';
function bookId_(){return PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');}

function doGet() {
  return notice_('GitHub Pages에서 Google 계정으로 로그인해 주세요.');
}
function notice_(message) {
  return HtmlService.createHtmlOutput('<main style="font:16px/1.6 system-ui;padding:9vw;color:#162c52"><h2>KINETA LAB</h2><p>'+message+'</p><a target="_top" href="'+HOME+'">로그인 화면으로 돌아가기</a></main>')
    .setTitle('KINETA LAB').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function request_(url,options) {
  const r=UrlFetchApp.fetch(url,Object.assign({muteHttpExceptions:true,followRedirects:false},options));
  if(r.getResponseCode()!==200)throw Error('OAuth response rejected');
  return JSON.parse(r.getContentText());
}
function doPost(e) {
  const p=e&&e.parameter;
  if(!p || typeof p.grant!=='string'||!p.grant||p.grant.length>4096||
     typeof p.verifier!=='string'||!/^[-_a-zA-Z0-9]{43}$/.test(p.verifier))
    return notice_('잘못된 인증 요청입니다.');
  const props=PropertiesService.getScriptProperties();
  const client=props.getProperty('CLIENT_ID'),secret=props.getProperty('CLIENT_SECRET');
  if(!client||!secret)return notice_('관리자가 로그인 설정을 완료해야 합니다.');
  let user;
  try{
    const token=request_('https://oauth2.googleapis.com/token',{method:'post',payload:{
      client_id:client,client_secret:secret,code:p.grant,code_verifier:p.verifier,
      grant_type:'authorization_code',redirect_uri:HOME
    }});
    if(!token.access_token)throw Error('No access token');
    user=request_('https://openidconnect.googleapis.com/v1/userinfo',{
      headers:{Authorization:'Bearer '+token.access_token}
    });
    if(typeof user.sub!=='string'||!user.sub||user.sub.length>255||
       typeof user.email!=='string'||!user.email.includes('@')||user.email_verified!==true)throw Error('Identity');
  }catch(_){return notice_('Google 계정을 확인하지 못했습니다. 로그인 화면에서 다시 시작하세요.')}
  try{
    const app=HtmlService.createHtmlOutputFromFile('Lab').setTitle('KINETA LAB 2.0')
      .addMetaTag('viewport','width=device-width, initial-scale=1');
    record_(user);
    return app;
  }catch(_){return notice_('실험실을 열지 못했습니다. 관리자에게 Users 탭과 Lab.html 설정 확인을 요청하세요.')}
}
function record_(user) {
  const lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try{
    const sheet=SpreadsheetApp.openById(bookId_()).getSheetByName('Users');
    if(!sheet||sheet.getRange('A1:E1').getDisplayValues()[0].join('|')!=='Google 이메일|Google 계정 ID|최초 로그인 (KST)|최근 로그인 (KST)|로그인 수')throw Error('Sheet schema');
    const last=sheet.getLastRow();
    const id='google:'+user.sub;
    const old=last>1?sheet.getRange(2,2,last-1,1).createTextFinder(id).matchEntireCell(true).matchCase(true).findNext():null;
    const row=old?old.getRow():last+1;
    if(row>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),100);
    const now=Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss');
    const prev=old?sheet.getRange(row,3,1,3).getValues()[0]:[now,now,0];
    const email=/^[=+@\-\s]/.test(user.email)?"'"+user.email:user.email;
    sheet.getRange(row,1,1,4).setNumberFormat('@');
    sheet.getRange(row,1,1,5).setValues([[email,id,prev[0],now,Number(prev[2])+1]]);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock()}
}
// 편집기에서 운영자가 한 번 실행합니다. 사용자 데이터는 추가하지 않습니다.
function checkSetup_(){
 const book=SpreadsheetApp.getActiveSpreadsheet();
 if(!book)throw Error('관리 시트에 연결된 편집기에서 실행하세요.');
 const s=book.getSheetByName('Users');
 if(!s||s.getRange('A1').getValue()!=='Google 이메일')throw Error('Users 탭 확인');
 const p=PropertiesService.getScriptProperties();
 if(!p.getProperty('CLIENT_ID')||!p.getProperty('CLIENT_SECRET'))throw Error('스크립트 속성 확인');
 HtmlService.createHtmlOutputFromFile('Lab');
 p.setProperty('SPREADSHEET_ID',book.getId());
 if(UrlFetchApp.fetch('https://accounts.google.com/.well-known/openid-configuration').getResponseCode()!==200)throw Error('Google 연결 오류');
 console.log('시트, Lab 파일, 인증 설정의 존재와 Google 연결을 확인했습니다.');
}
