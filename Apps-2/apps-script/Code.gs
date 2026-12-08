/**
 * 학생상담 신청 — Google Apps Script
 *
 * 데이터는 내 구글 드라이브의 「학생상담」 스프레드시트에 저장됩니다.
 *
 * 1) script.google.com 에서 새 프로젝트를 만들고 이 코드를 붙여넣습니다.
 * 2) 함수 선택에서 setup 을 고른 뒤 [실행] → 권한 허용.
 *    → 「학생상담」 시트의 머리글 서식이 정리됩니다.
 * 3) [배포] → [새 배포] → 유형: 웹 앱
 *    - 다음 사용자 인증 정보로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 *    → 나오는 /exec 주소를 Apps-2/index.html 의 SCRIPT_URL 에 넣습니다.
 */

// 「학생상담」 스프레드시트 ID (주소창 /d/ 와 /edit 사이의 값)
const SHEET_ID = '1GLEMpqHY1N4hqwU6dIectAr_yoi8lcQHN-8Ul7WqexQ';
const SHEET_FILE_NAME = '학생상담';
const HEADERS = ['제출일시', '학년', '반', '번호', '이름', '희망날짜', '희망교시', '상담내용', '처리상태'];

/** 처음 한 번 실행: 권한 승인 + 머리글 정리 */
function setup() {
  const sheet = getSheet_();
  Logger.log('스프레드시트 준비 완료: ' + sheet.getParent().getUrl());
}

/** 학생 제출 받기 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const row = validate_(data);

    const sheet = getSheet_();
    sheet.appendRow([
      new Date(),
      row.grade, row.klass, row.number, row.name,
      row.date, row.period + '교시',
      row.content,
      '대기'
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
  return json_({ ok: true, message: '학생상담 신청 서버가 동작 중입니다.' });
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

  const date = String(d.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('희망 날짜가 올바르지 않습니다.');

  return {
    grade: int(d.grade, 1, 3, '학년'),
    klass: int(d.klass, 1, 7, '반'),
    number: int(d.number, 1, 32, '번호'),
    name: text(d.name, 20, '이름'),
    date: date,
    period: int(d.period, 1, 9, '희망 교시'),
    content: text(d.content, 1000, '상담 내용')
  };
}

/** 수식으로 해석되지 않도록 방지 (=, +, -, @ 로 시작하는 값) */
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function getSpreadsheet_() {
  try {
    return SpreadsheetApp.openById(SHEET_ID);
  } catch (_) {
    // 파일이 지워졌거나 접근할 수 없으면 새로 만듭니다.
    const props = PropertiesService.getScriptProperties();
    const saved = props.getProperty('FALLBACK_SHEET_ID');
    if (saved) {
      try { return SpreadsheetApp.openById(saved); } catch (_) {}
    }
    const ss = SpreadsheetApp.create(SHEET_FILE_NAME);
    props.setProperty('FALLBACK_SHEET_ID', ss.getId());
    return ss;
  }
}

function getSheet_() {
  const sheet = getSpreadsheet_().getSheets()[0];
  const first = sheet.getRange(1, 1, 1, HEADERS.length);
  const current = first.getValues()[0];
  if (current.join('|') !== HEADERS.join('|')) {
    first.setValues([HEADERS]);
  }
  if (sheet.getFrozenRows() !== 1) {
    first.setFontWeight('bold')
      .setBackground('#fde2cf')
      .setFontColor('#5b3a29')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(6, 110);
    sheet.setColumnWidth(8, 420);
    sheet.getRange('H:H').setWrap(true);
    // 처리상태 드롭다운
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['대기', '확정', '완료', '취소'], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange('I2:I').setDataValidation(rule);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
