/**
 * 동원컴퓨터학원 홈페이지 연결 스크립트
 * - 홈페이지가 '과정', '공지' 탭 내용을 읽어 갑니다 (시트는 비공개 그대로).
 * - 홈페이지 상담신청이 '상담신청' 탭에 한 줄씩 쌓이고, 메일로 알림이 갑니다.
 *
 * 처음 한 번: 위쪽에서 함수 'setup' 을 골라 [실행] → 탭 3개와 지금 일정이 채워집니다.
 */

// 상담 알림을 받을 메일 주소. 비워 두면 이 시트 주인의 구글 메일로 갑니다.
// 여러 명이면 쉼표로: 'a@gmail.com,b@naver.com'
const NOTIFY_EMAIL = '';

// 연결된 구글 시트: 처음 setup 때 자동으로 만들고 번호를 기억합니다
function book_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('동원컴퓨터학원 홈페이지 관리');
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

const SHEET_COURSE = '과정';
const SHEET_NOTICE = '공지';
const SHEET_CONSULT = '상담신청';

/* 홈페이지가 과정·공지를 읽어 가는 곳 */
function doGet() {
  const ss = book_();
  return json_({ courses: rows_(ss, SHEET_COURSE), notices: rows_(ss, SHEET_NOTICE), at: new Date().toISOString() });
}

/* 홈페이지 상담신청이 들어오는 곳 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.hp) return json_({ ok: true }); // 스팸 로봇 걸러내기
    const name = clean_(d.name, 30), phone = clean_(d.phone, 30);
    if (!name || !phone) return json_({ ok: false, error: 'missing' });

    const ss = book_();
    const sh = ss.getSheetByName(SHEET_CONSULT) || ss.insertSheet(SHEET_CONSULT);
    if (sh.getLastRow() === 0) sh.appendRow(['접수일시', '이름', '연락처', '현재상태', '희망분야', '문의내용', '처리상태', '메모']);
    const row = [new Date(), name, phone, clean_(d.status, 30), clean_(d.fields, 100), clean_(d.msg, 500), '미처리', ''];
    sh.appendRow(row);

    const to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    const body =
      '홈페이지로 상담신청이 들어왔습니다.\n\n' +
      '이름: ' + name + '\n연락처: ' + phone + '\n현재상태: ' + row[3] +
      '\n희망분야: ' + row[4] + '\n문의내용: ' + (row[5] || '-') +
      '\n\n전체 목록: ' + ss.getUrl();
    MailApp.sendEmail(to, '[홈페이지 상담신청] ' + name + ' / ' + phone, body);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* 처음 한 번 실행: 탭 만들고 12·1월 일정 채우기 */
function setup() {
  const ss = book_();
  const make = (name, head, data, widths) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() > 0) return sh; // 이미 내용이 있으면 건드리지 않음
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1c2c6b').setFontColor('#ffffff');
    if (data.length) sh.getRange(2, 1, data.length, head.length).setNumberFormat('@').setValues(data);
    sh.setFrozenRows(1);
    (widths || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
    return sh;
  };
  make(SHEET_COURSE,
    ['반', '구분', '과정명', '개강일', '종료일', '요일', '시간', '지원', '분야', '배너', '배너제목', '배너문구', '표시'],
    [
      ['종일', '국가기간·전략산업직종', '(AI활용) ERP물류/회계사무원', '2026-12-21', '2027-04-26', '월~금', '09:10~16:40', '훈련장려금 매월 최대 20만원', 'ERP', 'O', '(AI활용) ERP물류/회계사무원 양성과정', 'ERP정보관리사 · 전산회계 · 컴활을 한 과정에서', 'O'],
      ['오전', '자격증', 'ITQ (한글+엑셀)', '2026-12-14', '2027-01-20', '월~금', '09:20~12:10', '국비 65% 지원', 'ITQ', '', '', '', 'O'],
      ['오전', '자격증', '전산회계 1급 + 전산세무 2급', '2026-12-15', '2027-02-10', '월~금', '09:30~13:20', '국비 65% 지원', '회계·세무', '', '', '', 'O'],
      ['오전', '한달완성', '컴퓨터활용능력 2급 (필기/실기)', '2027-01-21', '2027-03-03', '월~금', '09:20~12:10', '본인부담 251,640원 (국비 55%)', '컴활', '', '', '', 'O'],
      ['오후', '아파트 경리회계', '관리소 ERP 운영사 2급', '2026-12-15', '2027-01-29', '월~금', '14:00~15:50', '본인부담 149,240원', 'ERP', '', '', '', 'O'],
      ['오후', '한달완성', '컴퓨터활용능력 1급 (필기/실기)', '2027-01-07', '2027-02-25', '주3회 (첫 주 주5일)', '12:30~16:20', '본인부담 283,100원 (국비 55%)', '컴활', 'O', '컴퓨터활용능력 1급 필기 + 실기 대비반', '엑셀과 액세스까지 한 번에 준비', 'O'],
      ['저녁', '도면설계', '오토캐드(2D 도면설계) / CAT 2급', '2027-01-04', '2027-02-22', '월·화·목', '19:00~21:50', '본인부담 137,130원 (국비 65%)', 'CAD', 'O', '오토캐드 2D 도면설계 CAT 2급 취득과정', '퇴근 후 월·화·목 저녁 수업', 'O'],
      ['저녁', 'AI융복합', 'AI활용 엑셀 실무 데이터 관리', '2027-01-11', '2027-02-04', '월·화·목', '19:00~21:50', '본인부담 113,240원 (국비 55%)', 'AI', '', '', '', 'O']
    ],
    [60, 150, 260, 95, 95, 130, 100, 230, 80, 50, 280, 280, 50]);
  make(SHEET_NOTICE,
    ['머리말', '제목', '날짜', '내용', '표시'],
    [
      ['모집', '12·1월 개강 교육일정표 안내', '2026-12-07', '12·1월에 개강하는 과정을 모집합니다. 모집 중인 과정에서 시간대별로 확인해 주세요.', 'O'],
      ['신규', '[저녁반] AI활용 엑셀 실무 데이터 관리 1.11(월) 개강', '2026-12-07', '월·화·목 19:00~21:50, 본인부담 113,240원(국비 55%)', 'O'],
      ['신규', '[오전반] 한달완성 컴퓨터활용능력 2급 1.21(목) 개강', '2026-12-07', '월~금 09:20~12:10, 본인부담 251,640원(국비 55%)', 'O'],
      ['모집', '[종일반] (AI활용) ERP물류/회계사무원 12.21(월) 개강 · 훈련장려금 지원', '2026-12-07', '훈련장려금 매월 최대 20만원, 국민취업지원제도 1유형은 매월 최대 60만원 추가', 'O'],
      ['안내', '국민취업지원제도 1유형·기초생활수급자 본인부담 무료 안내', '2026-12-07', '해당되시는 분은 본인부담금 없이 수강할 수 있습니다. 상담 때 확인해 드립니다.', 'O']
    ],
    [70, 420, 95, 420, 50]);
  const cs = make(SHEET_CONSULT, ['접수일시', '이름', '연락처', '현재상태', '희망분야', '문의내용', '처리상태', '메모'], [], [140, 80, 120, 110, 160, 300, 80, 200]);
  cs.getRange('B:F').setNumberFormat('@'); // 연락처 앞자리 0이 사라지지 않게
  const first = ss.getSheets()[0];
  if (first.getName().indexOf('시트') === 0 && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
}

/* ---- 내부용 ---- */
function rows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues();
  const head = v.shift().map(h => String(h).trim());
  return v.filter(r => r.join('').trim()).map(r => {
    const o = {};
    head.forEach((h, i) => { if (h) o[h] = String(r[i]).trim(); });
    return o;
  });
}
function clean_(v, max) {
  // 시트에서 수식으로 실행되지 않게 앞글자 막기
  return String(v == null ? '' : v).slice(0, max).replace(/^[=+\-@]/, "'$&").trim();
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
