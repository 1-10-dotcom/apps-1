/**
 * 마음챙김 · 오늘의 기분 — Google Apps Script
 *
 * 1) script.google.com 에서 새 프로젝트를 만들고 이 코드를 붙여넣습니다.
 * 2) 함수 선택에서 setup 을 고른 뒤 [실행] → 권한 허용.
 *    → 내 구글 드라이브에 "마음챙김" 스프레드시트가 만들어집니다.
 * 3) [배포] → [새 배포] → 유형: 웹 앱
 *    - 다음 사용자 인증 정보로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 *    → 나오는 /exec 주소를 index.html 의 SCRIPT_URL 에 넣습니다.
 */

const SHEET_FILE_NAME = '마음챙김';
const SHEET_TAB_NAME = '응답';
const HEADERS = ['제출 시각', '날짜', '학년', '반', '번호', '이름', '기분', '이모지', '이유'];
const MOODS = ['행복해요', '신나요', '편안해요', '피곤해요', '걱정돼요', '속상해요'];

/** 처음 한 번 실행: 스프레드시트 생성 + 권한 승인 */
function setup() {
  const ss = getSpreadsheet_();
  Logger.log('스프레드시트 준비 완료: ' + ss.getUrl());
}

/** 학생 제출 받기 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const row = validate_(data);

    const sheet = getSheet_();
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
    sheet.appendRow([
      now,
      Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
      row.grade, row.klass, row.number,
      row.name, row.mood, row.emoji, row.reason
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/** 연결 확인용 (브라우저에서 /exec 주소를 열면 확인 가능) */
function doGet() {
  return json_({ ok: true, message: '마음챙김 수집 서버가 동작 중입니다.' });
}

/* ---------------- 내부 함수 ---------------- */

function validate_(d) {
  const int = (v, min, max, label) => {
    const n = parseInt(v, 10);
    if (!(n >= min && n <= max)) throw new Error(label + ' 값이 올바르지 않습니다.');
    return n;
  };
  const text = (v, max, label) => {
    const s = String(v == null ? '' : v).trim();
    if (!s) throw new Error(label + '을(를) 입력해 주세요.');
    return safe_(s.slice(0, max));
  };
  const mood = String(d.mood || '');
  if (MOODS.indexOf(mood) === -1) throw new Error('기분 값이 올바르지 않습니다.');

  return {
    grade: int(d.grade, 1, 3, '학년'),
    klass: int(d.klass, 1, 7, '반'),
    number: int(d.number, 1, 32, '번호'),
    name: text(d.name, 20, '이름'),
    mood: mood,
    emoji: safe_(String(d.emoji || '').slice(0, 4)),
    reason: text(d.reason, 500, '이유')
  };
}

/** 수식으로 해석되지 않도록 방지 (=, +, -, @ 로 시작하는 값) */
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (_) { /* 삭제된 경우 새로 생성 */ }
  }
  const ss = SpreadsheetApp.create(SHEET_FILE_NAME);
  const sheet = ss.getSheets()[0];
  sheet.setName(SHEET_TAB_NAME);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#ffe1d2')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(6, 90);
  sheet.setColumnWidth(9, 420);
  sheet.getRange('I:I').setWrap(true);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function getSheet_() {
  const ss = getSpreadsheet_();
  return ss.getSheetByName(SHEET_TAB_NAME) || ss.getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
