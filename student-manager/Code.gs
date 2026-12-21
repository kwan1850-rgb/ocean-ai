/**
 * 수련활동 학생 관리 - 구글 시트 연결 코드
 * 1) 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여넣기
 * 2) 위쪽 함수 목록에서 setup 을 고르고 [실행] (처음 한 번만, 샘플 데이터가 만들어짐)
 * 3) [배포] > [새 배포] > 유형: 웹 앱
 *    - 실행 계정: 나 / 액세스 권한: 모든 사용자
 * 4) 나온 웹 앱 주소(…/exec)를 학생 관리 앱의 '구글 시트 연결 설정'에 붙여넣기
 * 수정 비밀번호(PIN)는 처음에 1234 입니다. 아래 PIN 값을 바꾸고 setup 대신 setPin 을 실행하면 바뀝니다.
 */
const PIN = '1234';

const SHEETS = {
  '명단': ['반', '번호', '이름'],
  '연락처': ['구분', '이름', '연락처', '담당'],
  '현황': ['활동', '반', '번호', '상태', '사유', '대기장소', '수정자', '시각']
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(SHEETS[name]);
  });
  // '1-1' 같은 반 이름이 날짜로 바뀌지 않도록 글자 형식으로 고정
  ss.getSheetByName('명단').getRange('A:A').setNumberFormat('@');
  ss.getSheetByName('현황').getRange('B:B').setNumberFormat('@');
  ss.getSheetByName('연락처').getRange('D:D').setNumberFormat('@');
  const roster = ss.getSheetByName('명단');
  if (roster.getLastRow() === 1) {
    const first = ['서준','하린','지우','도윤','예린','시우','채원','민재','수아','건우','유나','태오','다은','현우','소율','준서','나연','은호','가온','로하','시아','지호','윤슬','태린'];
    const last = ['강','윤','한','송','임','오','서','문'];
    const rows = [];
    ['1-1','1-2','1-3'].forEach((c, ci) => {
      for (let i = 0; i < 8; i++) rows.push([c, i + 1, last[(i + ci) % 8] + first[ci * 8 + i]]);
    });
    roster.getRange(2, 1, rows.length, 3).setValues(rows);
  }
  const contacts = ss.getSheetByName('연락처');
  if (contacts.getLastRow() === 1) {
    const rows = [
      ['연구사','정해원','010-1234-5601','운영 총괄'],
      ['지도사','김파도','010-1234-5611','해양활동'],
      ['지도사','이물결','010-1234-5612','안전체험'],
      ['지도사','박모래','010-1234-5613','모험활동'],
      ['담임','최하늘','010-1234-5621','1-1'],
      ['담임','조은빛','010-1234-5622','1-2'],
      ['담임','신바람','010-1234-5623','1-3']
    ];
    contacts.getRange(2, 1, rows.length, 4).setValues(rows);
    contacts.getRange('C:C').setNumberFormat('@');
  }
  setPin();
}

function setPin() {
  PropertiesService.getScriptProperties().setProperty('PIN', PIN);
}

function read_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  const v = sh.getDataRange().getDisplayValues();
  const head = v.shift();
  return v.filter(r => r.join('') !== '').map(r => {
    const o = {};
    head.forEach((h, i) => o[h] = r[i]);
    return o;
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ roster: read_('명단'), contacts: read_('연락처'), status: read_('현황') });
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const pin = PropertiesService.getScriptProperties().getProperty('PIN');
  if (String(d.pin) !== String(pin)) return json_({ ok: false, error: 'PIN' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('현황');
    const v = sh.getDataRange().getDisplayValues();
    const row = [d['활동'], d['반'], d['번호'], d['상태'], d['사유'], d['대기장소'], d['수정자'], d['시각']];
    let at = -1;
    for (let i = 1; i < v.length; i++) {
      if (v[i][0] === d['활동'] && v[i][1] === String(d['반']) && v[i][2] === String(d['번호'])) { at = i + 1; break; }
    }
    if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
