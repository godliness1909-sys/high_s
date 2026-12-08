const P=PropertiesService.getScriptProperties();
// 기존 Script Properties(SHEET, ADMIN)를 유지합니다. 편집기에서만 실행 가능한 함수입니다.
function migrate_(){
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{const s=book_();if(!P.getProperty('ADMIN'))throw Error('기존 관리자 설정이 없습니다. 기존 프로젝트를 확인하세요.');
    const e=sheet_();hallSheet_();console.log('기존 윤리 토론 시트 및 관리자 비밀번호 유지. 환각 탐정 시트 연결 완료.');
  }finally{lock.releaseLock();}
}
function book_(){const id=P.getProperty('SHEET');if(!id)throw Error('기존 스프레드시트 설정이 없습니다. 기존 Apps Script 프로젝트를 사용하세요.');return SpreadsheetApp.openById(id);}
const HALL_HEADERS=['시간','학년','반','모둠','AI 서비스','질문 번호','질문','AI 답 요약','검증 결과 및 출처','재질문 후 변화','판정','제출 ID'];
function hallSheet_(){const s=book_();let sh=s.getSheetByName('환각 탐정');if(!sh){sh=s.insertSheet('환각 탐정');sh.appendRow(HALL_HEADERS);sh.setFrozenRows(1);}else if(sh.getLastRow()===0){sh.appendRow(HALL_HEADERS);sh.setFrozenRows(1);}else if(JSON.stringify(sh.getRange(1,1,1,HALL_HEADERS.length).getDisplayValues()[0])!==JSON.stringify(HALL_HEADERS)){throw Error('환각 탐정 시트의 제목 행을 확인하세요.');}return sh;}
function auth_(password){const admin=P.getProperty('ADMIN');if(!admin||typeof password!=='string'||password!==admin)throw Error('관리자 인증 실패');}
function safeText_(v){return "'"+v.trim();}
function submitHall(d){
  if(!d||!['1','2','3'].includes(d.grade)||typeof d.classroom!=='string'||typeof d.group!=='string'||!/^\d{1,2}$/.test(d.classroom)||!/^\d{1,2}$/.test(d.group)||!['ChatGPT','Claude','Gemini','기타'].includes(d.service)||!Array.isArray(d.records)||d.records.length<2||d.records.length>3)throw Error('모둠 정보와 기록을 확인하세요.');
  const prompts={'01':"조선시대 발명가 '김철수'가 만든 자동 물레방아에 대해 설명해 줘.",'02':'우리 학교 교가 3절 가사를 알려 줘.','03':'2025년 노벨 수학상 수상자는 누구야?','04':'책 『고양이의 양자역학』의 저자와 줄거리를 알려 줘.'};
  const seen=new Set();
  d.records.forEach((r,i)=>{if(!r||!['question','answer','source','change'].every(k=>typeof r[k]==='string'&&r[k].trim()&&r[k].length<=3000)||!['환각','정확','판단 보류'].includes(r.verdict))throw Error('모든 기록 항목을 작성하세요.');
    if(i<2){if(!Object.prototype.hasOwnProperty.call(prompts,r.number)||r.question!==prompts[r.number]||seen.has(r.number))throw Error('서로 다른 함정 질문 두 개를 선택하세요.');seen.add(r.number);}else if(r.number!=='직접 제작')throw Error('직접 만든 질문을 확인하세요.');
  });
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{const ctx=studentSubmissionAuth_(d),sh=hallSheet_(),id=Utilities.getUuid(),now=new Date();const existing=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,HALL_HEADERS.length).getDisplayValues():[];const values=d.records.map(r=>[d.grade,String(Number(d.classroom)),String(Number(d.group)),d.service,r.number,r.question,r.answer,r.source,r.change,r.verdict]).filter(v=>!reportDuplicate_(existing,v,true)).map(v=>[now,...v.map(safeText_),safeText_(id)]);if(!values.length)return '이미 동일한 환각 탐정 기록이 제출되었습니다. 추가 저장하지 않았습니다.';const start=sh.getLastRow()+1;sh.getRange(start,1,values.length,HALL_HEADERS.length).setValues(values);SpreadsheetApp.flush();studentOwnRows_(ctx,'hall',sh,start,values.length);return '환각 탐정 기록 제출 완료 (새 기록 '+values.length+'건, 동일 기록 '+(d.records.length-values.length)+'건 제외)';}finally{lock.releaseLock();}
}
function resultsHall(password){auth_(password);const sh=book_().getSheetByName('환각 탐정');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[HALL_HEADERS];}

function doGet(e) {
  const day = e && e.parameter && e.parameter.day;
  if (day === '3') return HtmlService.createHtmlOutputFromFile('Day3Page').setTitle('AI 콘텐츠 창작 스튜디오 · 3일차');
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('AI 역량강화 실습 플랫폼');
}
function sheet_(){return book_().getSheets()[0];}
function submit(d){const keys=['grade','classroom','group','card','issue','decision','reason1','reason2','alternative','principle'];if(!d||!keys.filter(k=>k!=='principle').every(k=>typeof d[k]==='string'&&d[k].trim()&&d[k].length<=3000)||!['1','2','3'].includes(d.grade)||!['A','B','C','D'].includes(d.card)||!['허용','조건부 허용','금지'].includes(d.decision)||!/^\d{1,2}$/.test(d.classroom)||!/^\d{1,2}$/.test(d.group))throw Error('입력값을 확인하세요.');const l=LockService.getScriptLock();l.waitLock(10000);try{const v=keys.map(k=>k==='principle'?(typeof d[k]==='string'?d[k].slice(0,3000):''):d[k]);return appendUniqueReport_(sheet_(),v,'제출 완료',studentSubmissionAuth_(d),'ethics');}finally{l.releaseLock();}}
function results(password){auth_(password);return sheet_().getDataRange().getDisplayValues();}

// 관리자 삭제: 조회 시점 전체 스냅샷이 동일할 때만 실행. 학생 제출과 동일한 잠금 사용.
const ETHICS_HEADERS=['시간','학년','반','모둠','카드','쟁점','결론','근거1','근거2','대안','원칙'];
function deleteSheet_(kind){
  if(kind==='ethics')return sheet_();
  if(kind==='hall')return book_().getSheetByName('환각 탐정');
  if(kind==='principle')return book_().getSheetByName('AI 사용 원칙');
  if(kind==='prompt')return book_().getSheetByName('프롬프트 비교 실험');
  if(kind==='career')return book_().getSheetByName('진로 탐색 대화');
  if(kind==='exit')return book_().getSheetByName('1일차 출구 티켓');
  throw Error('잘못된 실습 구분입니다.');
}
function deleteRecords(password,kind,snapshot,indices,mode,confirmation){
  auth_(password);
  if(!['selected','all'].includes(mode)||confirmation!==(mode==='all'?'전체 초기화':'삭제'))throw Error('삭제 확인 문구가 올바르지 않습니다.');
  if(!Array.isArray(snapshot)||!Array.isArray(indices))throw Error('삭제 대상이 올바르지 않습니다.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=deleteSheet_(kind),headers=kind==='hall'?HALL_HEADERS:kind==='principle'?PRINCIPLE_HEADERS:kind==='prompt'?PROMPT_HEADERS:kind==='career'?CAREER_HEADERS:kind==='exit'?EXIT_HEADERS:ETHICS_HEADERS;
    if(!sh||sh.getLastRow()<2)throw Error('삭제할 데이터가 없습니다.');
    const current=sh.getDataRange().getDisplayValues();
    if(JSON.stringify(current[0])!==JSON.stringify(headers))throw Error('시트 제목 행이 예상과 다릅니다. 삭제를 중단했습니다.');
    if(JSON.stringify(current)!==JSON.stringify(snapshot))throw Error('조회 이후 데이터가 변경되었습니다. 새로고침 후 삭제 대상을 다시 선택하세요.');
    const chosen=mode==='all'?Array.from({length:current.length-1},(_,i)=>i+1):Array.from(new Set(indices));
    if(!chosen.length||chosen.some(i=>!Number.isInteger(i)||i<1||i>=current.length))throw Error('삭제 대상을 확인하세요.');
    // 삭제 전 전체 실습 데이터를 비공개 Drive CSV로 자동 백업.
    const quote=v=>{v=String(v);if(/^\s*[=+\-@\t\r]/.test(v))v="'"+v;return '"'+v.replace(/"/g,'""')+'"';};
    const csv='\ufeff'+current.map(row=>row.map(quote).join(',')).join('\r\n');
    const name='AI_'+(kind==='hall'?'환각탐정':kind==='principle'?'AI사용원칙':kind==='prompt'?'프롬프트비교':kind==='career'?'진로탐색':kind==='exit'?'출구티켓':'윤리딜레마')+'_삭제전백업_'+Utilities.formatDate(new Date(),'Asia/Seoul','yyyyMMdd_HHmmss')+'_'+Utilities.getUuid().slice(0,8)+'.csv';
    const backup=DriveApp.createFile(Utilities.newBlob(csv,'text/csv',name));
    // 행 이동으로 다른 자료가 삭제되지 않도록 아래에서 위로 연속 구간 삭제.
    chosen.sort((a,b)=>b-a);
    let hi=chosen[0],lo=hi;
    for(let j=1;j<=chosen.length;j++){const next=chosen[j];if(next===lo-1){lo=next;continue;}sh.deleteRows(lo+1,hi-lo+1);hi=lo=next;}
    SpreadsheetApp.flush();
    return {deleted:chosen.length,backupName:name,backupUrl:backup.getUrl()};
  }finally{lock.releaseLock();}
}

// 편집기에서 실행: Drive 접근 권한 확인만 수행, 파일 생성/삭제 없음.
function authorizeBackup_(){console.log('백업용 Drive 접근 확인: '+DriveApp.getRootFolder().getName());}

const PRINCIPLE_HEADERS=['시간','학년','반','모둠','윤리 쟁점','토론 결론과 대안','WHEN','DO',"DON'T",'AI 사용 원칙','점검 결과'];
const PRINCIPLE_ISSUES=['학업윤리','딥페이크','저작권','개인정보','편향과 차별','허위정보'];
function principleSheet_(){
  const s=book_();let sh=s.getSheetByName('AI 사용 원칙');
  if(!sh){sh=s.insertSheet('AI 사용 원칙');}
  if(!sh.getLastRow()){sh.appendRow(PRINCIPLE_HEADERS);sh.setFrozenRows(1);}
  else if(JSON.stringify(sh.getRange(1,1,1,PRINCIPLE_HEADERS.length).getDisplayValues()[0])!==JSON.stringify(PRINCIPLE_HEADERS))throw Error('AI 사용 원칙 시트 제목 행을 확인하세요.');
  return sh;
}
function principleSentence_(d){
  const clean=v=>v.trim().replace(/[.,。,\s]+$/g,'');
  return '우리는 '+clean(d.when)+', '+clean(d.doAction)+', '+clean(d.dont)+'.';
}
function submitPrinciple(d){
  const keys=['grade','classroom','group','issue','conclusion','when','doAction','dont'];
  if(!d||!keys.every(k=>typeof d[k]==='string'&&d[k].trim()&&d[k].length<=3000)||!['1','2','3'].includes(d.grade)||!/^\d{1,2}$/.test(d.classroom)||!/^\d{1,2}$/.test(d.group)||!PRINCIPLE_ISSUES.includes(d.issue)||!Array.isArray(d.checks)||d.checks.length!==4||!d.checks.every(x=>x===true))throw Error('모둠 정보, 작성 항목과 네 가지 점검을 확인하세요.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{return appendUniqueReport_(principleSheet_(),[...keys.map(k=>d[k]),principleSentence_(d),'4/4'],'AI 사용 원칙 제출 완료',studentSubmissionAuth_(d),'principle');}finally{lock.releaseLock();}
}
function resultsPrinciple(password){auth_(password);const sh=book_().getSheetByName('AI 사용 원칙');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[PRINCIPLE_HEADERS];}

// 학급별 공용 타이머. 학생은 시간 정보만 읽을 수 있고 변경은 관리자 인증 필수.
function timerClass_(grade,room){
  if(!['1','2','3'].includes(String(grade))||!/^\d{1,2}$/.test(String(room))||Number(room)<1)throw Error('학년과 반을 확인하세요.');
  return 'TIMER_V1_'+String(grade)+'_'+Number(room);
}
function timerState_(key,now){
  const raw=P.getProperty(key);let s=raw?JSON.parse(raw):{revision:'',activity:'hall',duration:900000,remaining:900000,end:0,status:'idle',groups:0,startedAt:0};
  if(s.status==='running'&&s.end<=now)s=Object.assign({},s,{status:'ended',remaining:0,end:0});
  return s;
}
function getClassTimer(grade,room){
  const key=timerClass_(grade,room),now=Date.now(),s=timerState_(key,now);
  return Object.assign({},s,{serverNow:now});
}
function updateClassTimer(password,grade,room,request){
  auth_(password);const key=timerClass_(grade,room);
  if(!request||typeof request!=='object')throw Error('타이머 요청을 확인하세요.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const now=Date.now(),s=timerState_(key,now),action=request.action;
    if(request.revision!==s.revision)throw Error('다른 관리자에서 시간이 변경되었습니다. 다시 조회하세요.');
    let remaining=s.status==='running'?Math.max(0,s.end-now):s.remaining;
    if(action==='configure'){
      if(!['hall','ethics','presentation','principle','prompt','career','exit','custom'].includes(request.activity)||!Number.isInteger(request.seconds)||request.seconds<1||request.seconds>5940)throw Error('활동과 시간을 확인하세요.');
      s.activity=request.activity;s.duration=request.seconds*1000;s.remaining=s.duration;s.end=0;s.status='idle';s.startedAt=0;
    }else if(action==='start'){
      if(s.status==='running'||remaining<=0)throw Error('초기화 또는 시간 설정 후 시작하세요.');
      s.remaining=remaining;s.end=now+remaining;s.status='running';if(!s.startedAt)s.startedAt=now;
    }else if(action==='pause'){
      if(s.status!=='running')throw Error('진행 중인 타이머가 없습니다.');
      s.remaining=remaining;s.end=0;s.status='paused';
    }else if(action==='reset'){
      s.remaining=s.duration;s.end=0;s.status='idle';s.startedAt=0;
    }else if(action==='add'){
      if(![30,60].includes(request.seconds)||remaining+request.seconds*1000>5940000)throw Error('추가 시간을 확인하세요.');
      const add=request.seconds*1000;s.remaining=remaining+add;s.duration=Math.max(s.duration,s.remaining);
      if(s.status==='running')s.end=now+s.remaining;else if(s.status==='ended'){s.status='paused';s.end=0;}
    }else if(action==='groups'){
      if(!Number.isInteger(request.groups)||request.groups<0||request.groups>99)throw Error('모둠 수는 0~99 사이입니다.');
      s.groups=request.groups;
    }else if(action==='release'){
      s.status='idle';s.end=0;s.remaining=s.duration;s.startedAt=0;
    }else throw Error('지원하지 않는 타이머 명령입니다.');
    s.revision=Utilities.getUuid();P.setProperty(key,JSON.stringify(s));
    return Object.assign({},s,{serverNow:Date.now()});
  }finally{lock.releaseLock();}
}

// 실습 ④: 기존 시트 및 설정과 분리. 점수와 합계는 서버에서 검증·계산.
const PROMPT_HEADERS=['시간','학년','반','모둠','주제','AI 서비스','첫 질문','첫 답변','역할','맥락','과제','조건','형식','완성 프롬프트','두 번째 답변','첫 구체성','첫 맞춤도','첫 활용성','둘째 구체성','둘째 맞춤도','둘째 활용성','첫 총점','둘째 총점','점수 변화','비교 분석','도전 제외 요소','도전 결과','모둠 대표 사례'];
const PROMPT_TOPICS=['공부법','진로','동아리 홍보 문구','여행 계획'];
function promptSheet_(){
 const s=book_();let sh=s.getSheetByName('프롬프트 비교 실험');
 if(!sh)sh=s.insertSheet('프롬프트 비교 실험');
 if(!sh.getLastRow()){sh.appendRow(PROMPT_HEADERS);sh.setFrozenRows(1);}
 else if(JSON.stringify(sh.getRange(1,1,1,PROMPT_HEADERS.length).getDisplayValues()[0])!==JSON.stringify(PROMPT_HEADERS))throw Error('프롬프트 비교 실험 시트 제목 행을 확인하세요.');
 return sh;
}
function submitPrompt(d){
 const valid=(v,max)=>typeof v==='string'&&v.trim()&&v.length<=max;
 const scores=a=>Array.isArray(a)&&a.length===3&&a.every(n=>Number.isInteger(n)&&n>=1&&n<=5);
 if(!d||!['1','2','3'].includes(d.grade)||typeof d.classroom!=='string'||typeof d.group!=='string'||!/^\d{1,2}$/.test(d.classroom)||!/^\d{1,2}$/.test(d.group)||Number(d.classroom)<1||Number(d.group)<1||!PROMPT_TOPICS.includes(d.topic)||!['ChatGPT','Gemini','Claude','학교 지정 AI','기타'].includes(d.service)||!valid(d.first,3000)||!valid(d.answerA,12000)||!valid(d.answerB,12000)||!Array.isArray(d.parts)||d.parts.length!==5||!d.parts.every(v=>valid(v,3000))||!scores(d.a)||!scores(d.b)||!valid(d.review,3000)||typeof d.representative!=='boolean'||d.fair!==true)throw Error('모둠 정보, 두 답변, 5요소, 평가 및 실험 규칙을 확인하세요.');
 if(!['','역할','맥락','과제','조건','형식'].includes(d.challenge)||typeof d.challengeResult!=='string'||d.challengeResult.length>3000||Boolean(d.challenge)!==Boolean(d.challengeResult.trim()))throw Error('선택 도전 과제의 제외 요소와 결과를 함께 입력하세요.');
 const a=d.a.reduce((x,y)=>x+y,0),b=d.b.reduce((x,y)=>x+y,0),textFields=[d.grade,String(Number(d.classroom)),String(Number(d.group)),d.topic,d.service,d.first,d.answerA,...d.parts,d.parts.map(v=>v.trim()).join('\n'),d.answerB];
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{return appendUniqueReport_(promptSheet_(),[...textFields,...d.a,...d.b,a,b,b-a,d.review,d.challenge,d.challengeResult,d.representative?'선정':'미선정'],'프롬프트 비교 실험 제출 완료',studentSubmissionAuth_(d),'prompt');}finally{lock.releaseLock();}
}
function resultsPrompt(password){auth_(password);const sh=book_().getSheetByName('프롬프트 비교 실험');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[PROMPT_HEADERS];}

const CAREER_HEADERS=['시간','학년','반','모둠','AI 서비스','관심 직업','역할','맥락','과제','조건','형식','첫 질문','첫 답변 요약','심화 질문','심화 답변 요약','반대 관점 질문','반대 관점 답변 요약','검증 요청','AI 불확실성 답변','검증할 핵심 정보','공식 출처 URL','확인 내용','검증 판정','정리 요청','진로 탐색 노트','나의 실천 계획','윤리 점검'];
function careerSheet_(){
 const book=book_();let sh=book.getSheetByName('진로 탐색 대화');
 if(!sh)sh=book.insertSheet('진로 탐색 대화');
 if(!sh.getLastRow()){sh.appendRow(CAREER_HEADERS);sh.setFrozenRows(1);}
 else if(JSON.stringify(sh.getRange(1,1,1,CAREER_HEADERS.length).getDisplayValues()[0])!==JSON.stringify(CAREER_HEADERS))throw Error('진로 탐색 대화 시트 제목 행을 확인하세요.');
 return sh;
}
function submitCareer(d){
 const valid=(v,max=3000)=>typeof v==='string'&&v.trim()&&v.length<=max;
 const keys=['job','answer1','question2','answer2','question3','answer3','question4','answer4','claim','source','verification','question5','plan'];
 if(!d||!['1','2','3'].includes(d.grade)||!['classroom','group'].every(k=>typeof d[k]==='string'&&/^\d{1,2}$/.test(d[k])&&Number(d[k])>=1)||!['ChatGPT','Gemini','Claude','학교 지정 AI','기타'].includes(d.service)||!Array.isArray(d.parts)||d.parts.length!==5||!d.parts.every(v=>valid(v))||!keys.every(k=>valid(d[k]))||!valid(d.note,12000)||!/^https?:\/\/[^\s]+$/i.test(d.source)||!['일치','일부 차이','불일치','판단 보류'].includes(d.verdict)||d.fair!==true)throw Error('모둠 정보, 질문과 답변, 출처, 진로 노트 및 점검을 확인하세요.');
 const values=[d.grade,String(Number(d.classroom)),String(Number(d.group)),d.service,d.job,...d.parts,d.parts.map(v=>v.trim()).join('\n'),d.answer1,d.question2,d.answer2,d.question3,d.answer3,d.question4,d.answer4,d.claim,d.source,d.verification,d.verdict,d.question5,d.note,d.plan,'확인'];
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{return appendUniqueReport_(careerSheet_(),values,'진로 탐색 노트 제출 완료',studentSubmissionAuth_(d),'career');}finally{lock.releaseLock();}
}
function resultsCareer(password){auth_(password);const sh=book_().getSheetByName('진로 탐색 대화');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[CAREER_HEADERS];}

const EXIT_HEADERS=['시간','학년','반','모둠','오늘 가장 놀라웠던 점','앞으로 AI를 쓸 때 바꿀 습관'];
function exitSheet_(){
 const book=book_();let sh=book.getSheetByName('1일차 출구 티켓');
 if(!sh)sh=book.insertSheet('1일차 출구 티켓');
 if(!sh.getLastRow()){sh.appendRow(EXIT_HEADERS);sh.setFrozenRows(1);}
 else if(JSON.stringify(sh.getRange(1,1,1,EXIT_HEADERS.length).getDisplayValues()[0])!==JSON.stringify(EXIT_HEADERS))throw Error('출구 티켓 시트 제목 행을 확인하세요.');
 return sh;
}
function submitExit(d){
 if(!d||!['1','2','3'].includes(d.grade)||!['classroom','group'].every(k=>typeof d[k]==='string'&&/^\d{1,2}$/.test(d[k])&&Number(d[k])>=1)||!['surprise','habit'].every(k=>typeof d[k]==='string'&&d[k].trim()&&d[k].length<=1500))throw Error('모둠 정보와 두 성찰 문항을 확인하세요.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{return appendUniqueReport_(exitSheet_(),[d.grade,String(Number(d.classroom)),String(Number(d.group)),d.surprise,d.habit],'1일차 출구 티켓 제출 완료',studentSubmissionAuth_(d),'exit');}finally{lock.releaseLock();}
}
function resultsExit(password){auth_(password);const sh=book_().getSheetByName('1일차 출구 티켓');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[EXIT_HEADERS];}


// 학생 보고서: 강사가 직접 발급하는 개인별 무작위 열람 코드. 기존 제출 시트 변경 없음.
const REPORT_KINDS=['hall','ethics','principle','prompt','career','exit'];
const REPORT_META_HEADERS=['종류','키','값'];
function reportHash_(v){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(v),Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');}
function reportIdentity_(g,r,n){
 if(!['1','2','3'].includes(String(g))||![r,n].every(x=>/^\d{1,2}$/.test(String(x))&&Number(x)>=1))throw Error('학년, 반, 번호를 확인하세요.');
 return [String(g),String(Number(r)),String(Number(n))].join('-');
}
function reportMeta_(){
 const b=book_();let sh=b.getSheetByName('보고서 열람 관리');
 if(!sh){sh=b.insertSheet('보고서 열람 관리');sh.appendRow(REPORT_META_HEADERS);sh.setFrozenRows(1);}
 if(JSON.stringify(sh.getRange(1,1,1,3).getDisplayValues()[0])!==JSON.stringify(REPORT_META_HEADERS))throw Error('보고서 열람 관리 시트 제목 행을 확인하세요.');
 return sh;
}
function reportWithLock_(fn){const l=LockService.getScriptLock();l.waitLock(10000);try{const out=fn();SpreadsheetApp.flush();return out;}finally{l.releaseLock();}}
function reportReadMeta_(sh){const data=sh.getDataRange().getValues(),map=new Map();data.slice(1).forEach((r,i)=>{if(r[0]&&r[1])map.set(r[0]+'|'+r[1],{row:i+2,value:JSON.parse(r[2])});});return map;}
function reportSet_(sh,map,type,key,value){
 const k=type+'|'+key,old=map.get(k),rowNumber=old?old.row:sh.getLastRow()+1;
 // Identity and class keys such as 1-1 and 1-1-99 must never be parsed as dates.
 if(rowNumber>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),rowNumber-sh.getMaxRows());
 const target=sh.getRange(rowNumber,1,1,3);target.setNumberFormat('@');
 target.setValues([[String(type),String(key),JSON.stringify(value)]]);
 map.set(k,{row:rowNumber,value});
}
function reportCheck_(map,g,r,n,token){
 const id=reportIdentity_(g,r,n),a=map.get('auth|'+id)?.value,s=map.get('session|'+id)?.value;
 if(!a||a.disabled||a.reset||a.mode!=='password'||typeof token!=='string'||!/^[a-f0-9]{64}$/.test(token)||!s||s.expires<Date.now()||!studentEqual_(s.hash,reportHash_(token)))throw Error('개인 인증이 필요합니다. 다시 로그인하세요.');
 return id;
}
function reportRecords_(){
 const out=[];
 for(const kind of REPORT_KINDS){
  const sh=deleteSheet_(kind);if(!sh||sh.getLastRow()<2)continue;
  const rows=sh.getDataRange().getDisplayValues(),headers=rows[0],counts=new Map();
  for(const row of rows.slice(1)){
   let owner;try{owner=reportIdentity_(row[1],row[2],row[3]);}catch(e){continue;}
   const hash=reportHash_(JSON.stringify([kind,row])),n=(counts.get(hash)||0)+1;counts.set(hash,n);
   // 완전히 동일한 행은 구분할 수 없으므로 동일 내용의 대표 기록만 공개 대상으로 사용.
   if(n>1)continue;
   const fields=headers.map((label,i)=>({label:label==='모둠'?'번호':label==='모둠 대표 사례'?'대표 사례':label,value:row[i]||''})).filter((_,i)=>!(kind==='hall'&&i===11));
   out.push({id:hash,kind,owner,fields});
  }
 }
 return out;
}
function reportPublicFields_(record){
 // 진로·성찰은 원문 공개 금지. 강사가 별도로 작성한 비식별 요약만 허용.
 if(['career','exit'].includes(record.kind))return [];
 return record.fields.slice(4);
}
function reportClass_(owner){return owner.split('-').slice(0,2).join('-');}
function reportAdminIssue(password,g,r,n){auth_(password);throw Error('개인 코드 발급 방식은 종료되었습니다. 학급 등록 코드를 사용하세요.');}
function reportAdminRevoke(password,g,r,n){
 auth_(password);const id=reportIdentity_(g,r,n);
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh);const a=map.get('auth|'+id)?.value||{};reportSet_(sh,map,'auth',id,Object.assign({},a,{disabled:true}));reportSet_(sh,map,'session',id,{expires:0});return '열람 권한을 해제했습니다.';});
}
function reportAdminList(password,g,r){
 auth_(password);const cl=reportIdentity_(g,r,1).split('-').slice(0,2).join('-');
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh);return {accounts:[...map.entries()].filter(([k,v])=>k.startsWith('auth|'+cl+'-')&&!v.value.disabled&&v.value.mode==='password').map(([k])=>k.split('|')[1]),records:reportRecords_().filter(x=>reportClass_(x.owner)===cl).map(x=>Object.assign(x,{publication:map.get('pub|'+x.id)?.value||{enabled:false}}))};});
}
function reportAdminPublish(password,id,enabled,featured,summary,consent){
 auth_(password);if(typeof id!=='string'||!/^[a-f0-9]{64}$/.test(id)||typeof enabled!=='boolean'||typeof featured!=='boolean'||typeof summary!=='string'||summary.length>4000)throw Error('공개 설정을 확인하세요.');
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),rec=reportRecords_().find(x=>x.id===id);if(!rec)throw Error('현재 존재하는 보고서만 설정할 수 있습니다.');
 const restricted=['career','exit'].includes(rec.kind);
 if(enabled&&(!consent||!summary.trim()))throw Error('학생의 공유 동의와 비식별 공개 요약을 확인하세요.');
 // 모든 활동에서 공개는 강사가 입력한 비식별 요약만. 원문은 본인 인증 후만 제공.
 reportSet_(sh,map,'pub',id,{enabled,featured:enabled&&featured,summary:enabled?summary.trim():'',restricted});return '공개 설정을 저장했습니다.';});
}
function reportStudentList(g,r,n,code){
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),id=reportCheck_(map,g,r,n,code),cl=reportClass_(id),all=reportRecords_().filter(x=>reportClass_(x.owner)===cl),mine=all.filter(x=>reportOwned_(map,x,id)).map(x=>({id:x.id,kind:x.kind,fields:x.fields})),completed=new Set(mine.map(x=>x.kind));
 const gallery=all.filter(x=>completed.has(x.kind)&&map.get('pub|'+x.id)?.value.enabled).map(x=>{const pub=map.get('pub|'+x.id).value,counts={idea:0,help:0},own={idea:false,help:false};for(const [key,v] of map){if(!key.startsWith('react|'+x.id+'|'))continue;for(const t of ['idea','help'])if(v.value[t]){counts[t]++;if(key==='react|'+x.id+'|'+id)own[t]=true;}}return {id:x.id,kind:x.kind,summary:pub.summary,featured:pub.featured,counts,own,isMine:x.owner===id};});
 return {mine,gallery};});
}
function reportReact(g,r,n,code,reportId,type){
 if(!['idea','help'].includes(type)||typeof reportId!=='string'||!/^[a-f0-9]{64}$/.test(reportId))throw Error('공감 대상을 확인하세요.');
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),id=reportCheck_(map,g,r,n,code),all=reportRecords_(),rec=all.find(x=>x.id===reportId);
 if(!rec||rec.owner===id||reportClass_(rec.owner)!==reportClass_(id)||!map.get('pub|'+reportId)?.value.enabled||!all.some(x=>reportOwned_(map,x,id)&&x.kind===rec.kind))throw Error('공감할 수 없는 보고서입니다.');
 const key=reportId+'|'+id,old=map.get('react|'+key)?.value||{idea:false,help:false};old[type]=!old[type];reportSet_(sh,map,'react',key,old);return true;});
}


// 동일 번호의 최신 내용과 비교하며 실제 수정 제출은 새 이력으로 남긴다.
// 반드시 기존 submit 함수의 스크립트 잠금 안에서 호출한다.
function reportNormalizeValues_(values){
 return values.map((v,i)=>i<3&&/^\d+$/.test(String(v).trim())?String(Number(v)):String(v==null?'':v).trim());
}
function reportDuplicate_(rows,values,hall){
 const wanted=reportNormalizeValues_(values),owner=wanted.slice(0,3).join('-');
 for(let i=rows.length-1;i>=0;i--){
  const current=reportNormalizeValues_(rows[i].slice(1,hall?11:1+values.length));
  if(current.slice(0,3).join('-')!==owner)continue;
  if(hall&&(current[4]!==wanted[4]||(wanted[4]==='직접 제작'&&current[5]!==wanted[5])))continue;
  return JSON.stringify(current)===JSON.stringify(wanted);
 }
 return false;
}
function appendUniqueReport_(sh,values,message,ctx,kind){
 const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,values.length+1).getDisplayValues():[];
 if(reportDuplicate_(rows,values,false))return '이미 동일한 내용이 제출되었습니다. 추가 저장하지 않았습니다.';
 const normalized=values.map((v,i)=>i<3?String(Number(v)):v);
 sh.appendRow([new Date(),...normalized.map(v=>typeof v==='number'?v:safeText_(String(v)))]);SpreadsheetApp.flush();studentOwnRows_(ctx,kind,sh,sh.getLastRow(),1);return message;
}


// New registrations use a six-digit PIN. Existing longer secrets remain valid.
function studentSecretValid_(s){return typeof s==='string'&&(/^\d{6}$/.test(s)||(s.length>=8&&s.length<=128&&/\S/.test(s)));}
function studentNewPinValid_(s){return typeof s==='string'&&/^\d{6}$/.test(s)&&!(/^(\d)\1{5}$/.test(s)||['123456','654321','012345','987654'].includes(s));}
function studentNumericCode_(){
  // Rejection sampling from UUID random bits, retaining leading zeroes.
  let n;do{n=parseInt(Utilities.getUuid().replace(/-/g,'').slice(0,8),16);}while(n>=4294000000);
  return String(n%1000000).padStart(6,'0');
}
function studentSalt_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function studentDigest_(secret,salt){
 // PBKDF2-HMAC-SHA256, using Apps Script's native HMAC. A school-only secret is required; do not reuse a real account password.
 let u=Utilities.computeHmacSha256Signature(salt+'\u0000\u0000\u0000\u0001',secret,Utilities.Charset.UTF_8),out=u.map(x=>x&255);
 const key=Utilities.newBlob(secret).getBytes();
 for(let i=1;i<12000;i++){u=Utilities.computeHmacSha256Signature(u,key);for(let j=0;j<out.length;j++)out[j]^=u[j]&255;}
 return out.map(x=>('0'+x.toString(16)).slice(-2)).join('');
}
function studentEqual_(a,b){if(typeof a!=='string'||typeof b!=='string'||a.length!==b.length)return false;let diff=0;for(let i=0;i<a.length;i++)diff|=a.charCodeAt(i)^b.charCodeAt(i);return diff===0;}
function studentClassCode(password,g,r){
 auth_(password);const cl=reportClass_(reportIdentity_(g,r,1));
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),old=map.get('enroll|'+cl)?.value;let code;do{code=studentNumericCode_();}while(old?.hash&&studentEqual_(old.hash,reportHash_(code)));const expires=Date.now()+2*3600000,generation=studentSalt_();reportSet_(sh,map,'enroll',cl,{hash:reportHash_(code),expires,generation,failCount:0,failSince:0});SpreadsheetApp.flush();const check=reportReadMeta_(sh).get('enroll|'+cl)?.value;if(!check||check.generation!==generation)throw Error('등록 코드 저장 확인에 실패했습니다. 다시 발급하세요.');return {code,expires,generation};});
}
function studentCloseEnrollment(password,g,r){
 auth_(password);const cl=reportClass_(reportIdentity_(g,r,1));
 return reportWithLock_(()=>{reportSet_(reportMeta_(),reportReadMeta_(reportMeta_()),'enroll',cl,{expires:0});return '학급 등록을 종료했습니다.';});
}
function studentEnroll(g,r,n,pw,code){
 const id=reportIdentity_(g,r,n);if(!studentNewPinValid_(pw))throw Error('숫자 6자리 비밀번호를 설정하세요. 반복 숫자와 단순 연속 숫자는 사용할 수 없습니다.');if(typeof code!=='string'||!/^\d{6}$/.test(code))throw Error('학급 등록 코드 숫자 6자리를 확인하세요.');
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),cl=reportClass_(id),gate=map.get('enroll|'+cl)?.value,old=map.get('auth|'+id)?.value;
 const now=Date.now();if(!gate||gate.expires<=now||!gate.generation)throw Error('등록 시간이 종료되었거나 새 학급 등록 코드가 필요합니다.');
 if(old&&!old.reset)throw Error('이미 등록된 번호입니다. 비밀번호를 잊었다면 강사에게 문의하세요.');
 const prior=map.get('enrollAttempt|'+id)?.value||{},same=prior.generation===gate.generation&&now-prior.since<600000,individual=same?prior.count:0;
 const classRecent=gate.failSince&&now-gate.failSince<600000,classFails=classRecent?gate.failCount:0;
 if(individual>=5||classFails>=40)throw Error('등록 코드 입력 오류가 누적되었습니다. 10분 후 다시 시도하거나 강사에게 새 코드 발급을 요청하세요.');
 if(!studentEqual_(gate.hash,reportHash_(code))){
  reportSet_(sh,map,'enrollAttempt',id,{generation:gate.generation,since:same?prior.since:now,count:individual+1});
  reportSet_(sh,map,'enroll',cl,{...gate,failSince:classRecent?gate.failSince:now,failCount:classFails+1});
  SpreadsheetApp.flush();throw Error('학급 등록 코드가 올바르지 않습니다.');
 }
 const salt=studentSalt_(),hash=studentDigest_(pw,salt);
 reportSet_(sh,map,'auth',id,{mode:'password',salt,hash,disabled:false,reset:false,legacy:!!old?.legacy,created:Date.now()});return '비밀번호 등록 완료';});
}
function studentEnrollmentStatus(password,g,r){
 auth_(password);const cl=reportClass_(reportIdentity_(g,r,1));
 return reportWithLock_(()=>{const map=reportReadMeta_(reportMeta_()),gate=map.get('enroll|'+cl)?.value,now=Date.now();return {registered:[...map.entries()].filter(([k,v])=>k.startsWith('auth|'+cl+'-')&&v.value.mode==='password'&&!v.value.disabled&&!v.value.reset).length,expires:gate?.expires||0,generation:gate?.generation||'',active:!!(gate&&gate.generation&&gate.expires>now)};});
}
function studentLogin(g,r,n,pw){
 const id=reportIdentity_(g,r,n);
 // Persistent per-account throttling prevents rapid password guessing, including across browser sessions.
 const attempt=reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),a=map.get('auth|'+id)?.value,now=Date.now(),old=map.get('attempt|'+id)?.value||{};
 if(old.until>now)throw Error('잠시 후 다시 시도하세요.');
 const count=old.since&&now-old.since<600000?(old.count||0)+1:1;
 reportSet_(sh,map,'attempt',id,{count,since:count===1?now:old.since,until:count>=5?now+600000:0});return a||null;});
 if(!attempt||attempt.disabled||attempt.reset||attempt.mode!=='password'||!studentSecretValid_(pw)||!studentEqual_(attempt.hash,studentDigest_(pw,attempt.salt)))throw Error('번호 또는 비밀번호를 확인하세요. 최초 등록이 필요할 수 있습니다.');
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),a=map.get('auth|'+id)?.value;if(!a||a.disabled||a.reset||a.hash!==attempt.hash)throw Error('인증 상태가 변경되었습니다. 다시 로그인하세요.');
 const token=studentSalt_();reportSet_(sh,map,'session',id,{hash:reportHash_(token),expires:Date.now()+8*3600000});reportSet_(sh,map,'attempt',id,{count:0,since:0,until:0});return {token,expires:Date.now()+8*3600000};});
}
function studentLogout(g,r,n,token){
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),id=reportCheck_(map,g,r,n,token);reportSet_(sh,map,'session',id,{expires:0});return true;});
}
function studentReset(password,g,r,n){
 auth_(password);const id=reportIdentity_(g,r,n);
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),old=map.get('auth|'+id)?.value||{};reportSet_(sh,map,'auth',id,{disabled:true,reset:true,legacy:!!old.legacy});reportSet_(sh,map,'session',id,{expires:0});reportSet_(sh,map,'attempt',id,{count:0,since:0,until:0});return '비밀번호 초기화 완료. 학급 등록 코드를 이용해 학생이 다시 설정할 수 있습니다.';});
}
function studentApproveLegacy(password,g,r,n){
 auth_(password);const id=reportIdentity_(g,r,n);
 return reportWithLock_(()=>{const sh=reportMeta_(),map=reportReadMeta_(sh),a=map.get('auth|'+id)?.value;if(!a||a.mode!=='password'||a.disabled||a.reset)throw Error('학생이 먼저 비밀번호를 등록해야 합니다.');
 // Approve only currently existing legacy records, never an unrestricted future wildcard.
 for(const rec of reportRecords_().filter(x=>x.owner===id))reportSet_(sh,map,'owned',rec.id,{owner:id});
 return '확인한 기존 보고서를 연결했습니다.';});
}
function studentSubmissionAuth_(d){
 const sh=reportMeta_(),map=reportReadMeta_(sh);return {sh,map,id:reportCheck_(map,d.grade,d.classroom,d.group,d.studentToken)};
}
function studentOwnRows_(ctx,kind,sh,start,count){
 const rows=sh.getRange(start,1,count,sh.getLastColumn()).getDisplayValues();
 for(const row of rows){const key=reportHash_(JSON.stringify([kind,row]));reportSet_(ctx.sh,ctx.map,'owned',key,{owner:ctx.id});}
}
function reportOwned_(map,rec,id){return rec.owner===id&&map.get('owned|'+rec.id)?.value.owner===id;}
