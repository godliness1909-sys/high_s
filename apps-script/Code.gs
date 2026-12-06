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
  try{const sh=hallSheet_(),id=Utilities.getUuid(),now=new Date();const values=d.records.map(r=>[now,...[d.grade,d.classroom,d.group,d.service,r.number,r.question,r.answer,r.source,r.change,r.verdict,id].map(safeText_)]);sh.getRange(sh.getLastRow()+1,1,values.length,HALL_HEADERS.length).setValues(values);SpreadsheetApp.flush();return '환각 탐정 기록 제출 완료 ('+values.length+'건)';}finally{lock.releaseLock();}
}
function resultsHall(password){auth_(password);const sh=book_().getSheetByName('환각 탐정');return sh&&sh.getLastRow()?sh.getDataRange().getDisplayValues():[HALL_HEADERS];}

function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('AI 역량강화 실습 플랫폼');}
function sheet_(){return book_().getSheets()[0];}
function submit(d){const keys=['grade','classroom','group','card','issue','decision','reason1','reason2','alternative','principle'];if(!d||!keys.every(k=>typeof d[k]==='string'&&d[k].trim()&&d[k].length<=3000)||!['1','2','3'].includes(d.grade)||!['A','B','C','D'].includes(d.card)||!['허용','조건부 허용','금지'].includes(d.decision)||!/^\d{1,2}$/.test(d.classroom)||!/^\d{1,2}$/.test(d.group))throw Error('입력값을 확인하세요.');const l=LockService.getScriptLock();l.waitLock(10000);try{sheet_().appendRow([new Date(),...keys.map(k=>"'"+d[k].trim())]);SpreadsheetApp.flush();return '제출 완료';}finally{l.releaseLock();}}
function results(password){auth_(password);return sheet_().getDataRange().getDisplayValues();}
