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
    const name = clean_(d.name, 30), phone = clean_(d.phone, 30);
    // 숨은 칸(hp)이 채워졌어도 전화번호 형식이 맞으면 사람(자동완성)일 수 있으니 저장하고 표시만 남김
    const realPhone = /^0\d{8,10}$/.test(String(phone).replace(/\D/g, ''));
    if (d.hp && !realPhone) return json_({ ok: true, saved: false }); // 스팸 로봇 걸러내기
    if (!name || !phone) return json_({ ok: false, error: 'missing' });

    const ss = book_();
    const sh = ss.getSheetByName(SHEET_CONSULT) || ss.insertSheet(SHEET_CONSULT);
    if (sh.getLastRow() === 0) sh.appendRow(['접수일시', '이름', '연락처', '현재상태', '희망분야', '문의내용', '처리상태', '메모']);
    if (sh.getRange(1, 9).getValue() !== '연락방법') sh.getRange(1, 9, 1, 2).setValues([['연락방법', '가능시간']]);
    if (sh.getRange(1, 11).getValue() !== '카드보유') sh.getRange(1, 11, 1, 2).setValues([['카드보유', '수업가능시간']]);
    const row = [new Date(), name, phone, clean_(d.status, 30), clean_(d.fields, 100), clean_(d.msg, 500),
      '미처리', d.hp ? '자동입력 확인필요' : '', clean_(d.contact || '-', 30), clean_(d.times || '-', 100),
      clean_(d.card || '', 20), clean_(d.slot || '', 20)];
    sh.appendRow(row);

    const to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    const body =
      '홈페이지로 상담신청이 들어왔습니다.\n\n' +
      '이름: ' + name + '\n연락처: ' + phone + '\n희망분야: ' + (row[4] || '-') +
      '\n내일배움카드: ' + (row[10] || '-') + '\n수업 가능 시간: ' + (row[11] || '-') +
      '\n현재상태: ' + (row[3] || '-') + '\n문의내용: ' + (row[5] || '-') +
      '\n\n※ 연락은 문자 먼저 → 전화 순서로 해 주세요.\n전체 목록: ' + ss.getUrl();
    try { MailApp.sendEmail(to, '[홈페이지 상담신청] ' + name + ' / ' + phone, body); } catch (mailErr) {}
    return json_({ ok: true, saved: true });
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

/* 과정 탭에 상세 칸 추가 (한 번만 실행) */
function addDetailColumns() {
  const DET = {"erp": {"소개": "기업의 물류·회계 업무를 ERP 프로그램으로 처리하는 사무원을 키우는 국가기간·전략산업직종 과정입니다. ERP 실습에 회계와 엑셀, AI 활용까지 더해 사무직 취업을 준비합니다.", "대상": "물류·회계 사무직으로 취업하려는 분 | 사무 경력 없이 새로 시작하는 분 | 자격증과 실무를 함께 갖추고 싶은 분", "내용": "ERP 시스템 이해와 물류(구매·재고·영업) 실습 | 전산회계 기초와 회계 처리 | 엑셀 실무와 컴퓨터활용능력 대비 | AI 도구로 사무 업무 빠르게 하기 | 이력서·면접 등 취업 상담", "자격증": "ERP정보관리사 물류 2급 | 전산회계 | 컴퓨터활용능력"}, "acc": {"소개": "회계 원리부터 전산회계 프로그램 실무, 부가가치세·원천세 기초까지 단계별로 배워 전산회계 1급과 전산세무 2급을 함께 준비하는 과정입니다.", "대상": "경리·회계·세무 사무직 취업을 준비하는 분 | 회계 기초를 처음부터 다시 다지고 싶은 분 | 사업장 장부를 직접 다뤄야 하는 분", "내용": "회계 원리와 분개 | 전산회계 프로그램(KcLep) 실습 | 결산과 재무제표 | 부가가치세·원천징수 기초 | 기출문제 실전 풀이", "자격증": "전산회계 1급 | 전산세무 2급"}, "itq": {"소개": "사무실에서 가장 많이 쓰는 한글 문서 작성과 엑셀 기초를 실습하며 ITQ 자격을 취득하는 과정입니다.", "대상": "사무직 취업을 준비하는 분 | 문서·엑셀 작업이 서툰 분 | 첫 컴퓨터 자격증이 필요한 분", "내용": "한글: 문서 편집, 표·도형, 문서 꾸미기 | 엑셀: 기본 함수, 차트, 데이터 정리 | ITQ 기출 실전 연습", "자격증": "ITQ 한글 | ITQ 엑셀"}, "xls1": {"소개": "엑셀 고급 기능과 액세스(데이터베이스)를 함께 배워 컴퓨터활용능력 1급 필기와 실기를 한 번에 준비하는 과정입니다.", "대상": "컴활 2급을 넘어 1급에 도전하는 분 | 엑셀을 업무에 깊이 쓰는 분 | 공기업·사무직 가산점이 필요한 분", "내용": "필기: 컴퓨터 일반, 스프레드시트, 데이터베이스 | 엑셀: 고급 함수, 피벗, 매크로 | 액세스: 테이블, 쿼리, 폼, 보고서 | 기출 실전 풀이", "자격증": "컴퓨터활용능력 1급"}, "xls2": {"소개": "한 달 동안 매일 수업으로 컴퓨터활용능력 2급 필기와 실기를 함께 끝내는 집중 과정입니다.", "대상": "사무직 취업을 준비하는 분 | 엑셀을 체계적으로 배우고 싶은 분 | 짧은 기간에 자격증이 필요한 분", "내용": "필기: 컴퓨터 일반, 스프레드시트 일반 | 실기: 엑셀 함수, 차트, 데이터 분석 | 기출 실전 풀이와 시험 대비", "자격증": "컴퓨터활용능력 2급"}, "apt": {"소개": "아파트 관리사무소 경리 업무에 쓰는 ERP 프로그램을 실습하고 관리소 ERP 운영사 2급을 준비하는 과정입니다. 학원에 자체 시험장이 있어 배운 곳에서 시험을 볼 수 있습니다.", "대상": "관리사무소 경리로 취업하려는 분 | 경리 실무 경험을 쌓고 싶은 분 | 짧은 시간에 자격을 갖추고 싶은 분", "내용": "공동주택 관리비 부과와 회계 흐름 | 관리소 ERP 프로그램 실습 | 자격시험 기출 대비", "자격증": "관리소 ERP 운영사 2급"}, "cad": {"소개": "오토캐드로 2D 도면을 그리는 기본기부터 실무 도면 작성까지 배우고 CAT 2급을 준비하는 저녁 과정입니다. 퇴근 후 직장인도 다닐 수 있습니다.", "대상": "설계·생산·현장 사무직 취업을 준비하는 분 | 도면을 읽고 그려야 하는 직장인 | 캐드를 처음 배우는 분", "내용": "오토캐드 화면과 기본 명령어 | 선·원·치수 등 2D 도면 작성 | 실무 도면 따라 그리기 | CAT 2급 실전 대비", "자격증": "CAT 2급"}, "ai": {"소개": "엑셀 데이터 관리 실무에 챗GPT 같은 AI 도구를 더해, 수식 만들기와 자료 정리를 빠르게 하는 방법을 배우는 저녁 과정입니다.", "대상": "엑셀 업무 시간을 줄이고 싶은 직장인 | 총무·사무 업무를 준비하는 분 | AI를 업무에 써 보고 싶은 분", "내용": "엑셀 데이터 정리와 핵심 함수 | 피벗과 차트로 보고서 만들기 | AI로 수식·업무 자동화 | 비품·자료 관리 실무", "자격증": "수료 후 관련 자격 연계 상담"}};
  const HOURS = {'컴퓨터활용능력 2급 (필기/실기)': '80시간 (27일)', '컴퓨터활용능력 1급 (필기/실기)': '90시간 (23일)'};
  const keyOf = n => /관리소|아파트/.test(n) ? 'apt' : /물류/.test(n) ? 'erp' : /AI/i.test(n) ? 'ai' : /캐드|CAD/i.test(n) ? 'cad' : /회계|세무/.test(n) ? 'acc' : /ITQ/i.test(n) ? 'itq' : /1급/.test(n) ? 'xls1' : 'xls2';
  const sh = book_().getSheetByName(SHEET_COURSE);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const add = ['총시간', '소개', '대상', '내용', '자격증', '이미지', '고용24링크'].filter(h => head.indexOf(h) < 0);
  if (!add.length) return;
  const start = head.length + 1;
  sh.getRange(1, start, 1, add.length).setValues([add]).setFontWeight('bold').setBackground('#1c2c6b').setFontColor('#ffffff');
  const nameCol = head.indexOf('과정명') + 1, n = sh.getLastRow() - 1;
  if (n > 0) {
    const names = sh.getRange(2, nameCol, n, 1).getValues().map(r => String(r[0]));
    const rows = names.map(nm => { const d = DET[keyOf(nm)] || {}; return add.map(h => h === '총시간' ? (HOURS[nm] || '') : h === '이미지' || h === '고용24링크' ? '' : (d[h] || '')); });
    sh.getRange(2, start, n, add.length).setNumberFormat('@').setValues(rows).setWrap(true);
  }
  add.forEach((h, i) => sh.setColumnWidth(start + i, h === '소개' || h === '내용' ? 360 : h === '대상' ? 300 : 140));
}

/* 과정 세부내용 갱신 (2026-12-08 고용24·일정표 기준) */
function updateCourses1208() {
  const U = {"(AI활용) ERP물류/회계사무원": {"지원": "무료~300,000원 (국비 92%) · 훈련장려금 매월 최대 20만원", "총시간": "600시간 (86일, 1일 7시간)", "훈련비": "3,972,000원", "소개": "물류·회계 사무직 취업을 목표로 ERP 프로그램 실무, 전산회계·세무, 컴퓨터활용능력, AI활용 사무실무까지 약 4개월 동안 한 과정에서 준비하는 국가기간·전략산업직종 훈련입니다. 훈련비의 92%를 국비로 지원하고, 출석 기준을 채우면 훈련장려금을 매월 최대 20만원 받습니다(국민취업지원제도 1유형은 매월 최대 60만원 추가).", "대상": "물류·회계 사무직 취업을 준비하는 분 | 경력 단절 후 재취업을 준비하는 분 | 비전공자, 컴퓨터가 처음인 분 | AI를 활용한 사무 능력을 갖추고 싶은 분", "내용": "ERP 물류 실무: 구매·재고·영업 관리 | ERP 회계 실무와 전산회계 1급 | 전산세무 2급: 부가가치세·원천징수 | 컴퓨터활용능력 1·2급 엑셀 실무 | 생성형 AI로 문서·보고서 작성, 엑셀 데이터 정리·분석 | 이력서·면접 등 취업 상담", "자격증": "ERP정보관리사 물류 2급 | ERP정보관리사 회계 2급 | 전산회계 1급 | 전산세무 2급 | 컴퓨터활용능력 1·2급"}, "ITQ (한글+엑셀)": {"지원": "무료~179,090원 (국비 65%)", "총시간": "78시간 (26일, 1일 3시간)", "훈련비": "511,680원"}, "전산회계 1급 + 전산세무 2급": {"지원": "무료~344,400원 (국비 65%)", "총시간": "150시간 (38일, 1일 4시간)", "훈련비": "984,000원"}, "컴퓨터활용능력 2급 (필기/실기)": {"지원": "무료~251,640원 (국비 55%)", "총시간": "80시간 (27일, 1일 3시간)", "훈련비": "559,200원"}, "관리소 ERP 운영사 2급": {"지원": "무료~149,240원 (국비 65%)", "총시간": "65시간 (32일, 1일 2시간)", "훈련비": "426,400원"}, "컴퓨터활용능력 1급 (필기/실기)": {"지원": "무료~283,100원 (국비 55%)", "총시간": "90시간 (23일, 1일 4시간)", "훈련비": "629,100원"}, "오토캐드(2D 도면설계) / CAT 2급": {"지원": "무료~137,130원 (국비 65%)", "총시간": "60시간 (20일, 1일 3시간)", "훈련비": "391,800원"}, "AI활용 엑셀 실무 데이터 관리": {"지원": "무료~113,240원 (국비 55%)", "총시간": "36시간 (12일, 1일 3시간)", "훈련비": ""}};
  const sh = book_().getSheetByName(SHEET_COURSE);
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (head.indexOf('훈련비') < 0) {
    sh.getRange(1, head.length + 1).setValue('훈련비').setFontWeight('bold').setBackground('#1c2c6b').setFontColor('#ffffff');
    head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  }
  const col = h => head.indexOf(h) + 1;
  const n = sh.getLastRow() - 1;
  const names = sh.getRange(2, col('과정명'), n, 1).getValues();
  names.forEach((r, i) => {
    const u = U[String(r[0]).trim()];
    if (!u) return;
    Object.keys(u).forEach(k => { if (col(k) > 0) sh.getRange(i + 2, col(k)).setNumberFormat('@').setValue(u[k]); });
  });
}

/* ERP 국기과정 자격증 수정 (2026-12-08) */
function fixErpCert() {
  const sh = book_().getSheetByName(SHEET_COURSE);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = h => head.indexOf(h) + 1;
  const names = sh.getRange(2, col('과정명'), sh.getLastRow() - 1, 1).getValues();
  names.forEach((r, i) => {
    if (String(r[0]).indexOf('ERP물류') < 0) return;
    sh.getRange(i + 2, col('자격증')).setValue('ERP정보관리사 물류 2급 | ERP정보관리사 회계 2급 | 전산회계 1급 | 전산세무 2급 | 컴퓨터활용능력 1·2급(선택) | AI활용 사무');
    sh.getRange(i + 2, col('내용')).setValue('ERP 물류 실무: 구매·재고·영업 관리 | ERP 회계 실무와 전산회계 1급 | 전산세무 2급: 부가가치세·원천징수 | 컴퓨터활용능력 1·2급 엑셀 실무 (선택) | AI활용 사무: 생성형 AI로 문서·보고서 작성, 엑셀 데이터 정리·분석 | 이력서·면접 등 취업 상담');
  });
}

/* 과정별 고용24 상세 링크 넣기 (2026-12-09) */
function setW24Links() {
  const B = 'https://www.work24.go.kr/hr/a/a/3100/selectTracseDetl.do?crseTracseSe=C0061&trainstCstmrId=500020055471';
  const L = {
    'ERP물류': ['AIG20250000533874', 3], 'ITQ': ['AIG20260000544864', 4], '전산세무': ['AIG20250000521884', 1],
    '2급 (필기': ['AIG20260000571142', 1], '관리소': ['AIG20250000519929', 4], '1급 (필기': ['AIG20260000571553', 1], '오토캐드': ['AIG20260000572487', 1]
  };
  const sh = book_().getSheetByName(SHEET_COURSE);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = h => head.indexOf(h) + 1;
  const names = sh.getRange(2, col('과정명'), sh.getLastRow() - 1, 1).getValues();
  names.forEach((r, i) => {
    const k = Object.keys(L).find(k => String(r[0]).indexOf(k) >= 0);
    if (!k) return;
    sh.getRange(i + 2, col('고용24링크')).setValue(B + '&tracseId=' + L[k][0] + '&tracseTme=' + L[k][1]);
  });
}

/* 광고용 고정 주소(slug) 칸 추가·채우기 (2026-12-09) */
function addSlugs() {
  const sh = book_().getSheetByName(SHEET_COURSE);
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (head.indexOf('slug') < 0) { sh.getRange(1, head.length + 1).setValue('slug'); head.push('slug'); }
  const cs = head.indexOf('slug') + 1, cn = head.indexOf('과정명') + 1;
  const R = [['관리소','mgmt'],['물류','erp'],['세무','tax'],['ITQ','itq'],['캐드','cad'],['1급 (필기','comp1'],['컴퓨터활용능력 1급','comp1'],['2급 (필기','comp2'],['컴퓨터활용능력 2급','comp2'],['AI활용 엑셀','aiexcel']];
  const n = sh.getLastRow() - 1; if (n < 1) return;
  const names = sh.getRange(2, cn, n, 1).getValues(), cur = sh.getRange(2, cs, n, 1).getValues();
  const out = names.map((r, i) => { if (String(cur[i][0]).trim()) return [cur[i][0]]; const h = R.find(x => String(r[0]).indexOf(x[0]) >= 0); return [h ? h[1] : '']; });
  sh.getRange(2, cs, n, 1).setValues(out);
}

/* 2026 겨울방학 특강 줄 추가 (2026-12-09) — 실제 실행본은 Apps Script 편집기에 있음 */
// addWinterSpecial(): 과정 탭 맨 아래에 반='방학특강', 개강일 2026-12-21, slug 'winter' 줄을 한 번만 추가

/* 상담신청 '처리상태' 선택 목록 + 색깔 (2026-12-10) */
function setupStatusDropdown() {
  const ss = book_();
  const sh = ss.getSheetByName(SHEET_CONSULT) || ss.insertSheet(SHEET_CONSULT);
  if (sh.getLastRow() === 0) sh.appendRow(['접수일시', '이름', '연락처', '현재상태', '희망분야', '문의내용', '처리상태', '메모', '연락방법', '가능시간']);
  if (sh.getRange(1, 9).getValue() !== '연락방법') sh.getRange(1, 9, 1, 2).setValues([['연락방법', '가능시간']]);
  const L = ['미처리', '연락완료', '부재중', '등록', '보류', '취소'];
  const rng = sh.getRange(2, 7, 1999, 1);
  rng.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(L, true).setAllowInvalid(true).build());
  const C = { '미처리': ['#fde2e1', '#b42318'], '부재중': ['#fff4cc', '#8a5a00'], '연락완료': ['#e0ecff', '#1d4ed8'], '등록': ['#dcfce7', '#15803d'], '보류': ['#eeeeee', '#555555'], '취소': ['#f3f4f6', '#9ca3af'] };
  const keep = sh.getConditionalFormatRules().filter(r => !r.getRanges().some(x => x.getColumn() === 7));
  const add = L.map(k => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(C[k][0]).setFontColor(C[k][1]).setBold(k === '미처리').setRanges([rng]).build());
  sh.setConditionalFormatRules(keep.concat(add));
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, 10).setFontWeight('bold');
}

/* 과정 탭에 '마감' 체크박스 칸 추가 (2026-12-11) — 체크하면 홈페이지에 '모집마감' 도장, 줄은 연한 빨강 */
function addFullColumn() {
  const sh = book_().getSheetByName(SHEET_COURSE);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  let col = head.indexOf('마감') + 1;
  if (!col) {
    col = head.length + 1;
    sh.getRange(1, col).setValue('마감').setFontWeight('bold').setBackground('#1c2c6b').setFontColor('#ffffff').setHorizontalAlignment('center');
  }
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, col, n, 1).insertCheckboxes().setHorizontalAlignment('center');
  sh.setColumnWidth(col, 60);
  const L = sh.getRange(1, col).getA1Notation().replace(/\d+/, '');
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$' + L + '2=TRUE')
    .setBackground('#fde2e2').setFontColor('#b71c1c')
    .setRanges([sh.getRange(2, 1, Math.max(n, 1) + 50, col)]).build();
  const rules = sh.getConditionalFormatRules().filter(r => !r.getBooleanCondition() || String(r.getBooleanCondition().getCriteriaValues()[0]).indexOf('$' + L + '2=TRUE') < 0);
  rules.push(rule);
  sh.setConditionalFormatRules(rules);
}

/* 테스트 신청 줄 지우기 (이름이 '테스트'인 줄) */
function deleteTestRows() {
  const sh = book_().getSheetByName(SHEET_CONSULT);
  const v = sh.getRange(1, 2, sh.getLastRow(), 1).getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]).trim() === '테스트') sh.deleteRow(i + 1);
}
