/** @OnlyCurrentDoc */
// ↑ 이 스크립트가 붙어 있는 시트 하나에만 접근하도록 권한을 제한

/**
 * 2027학년도 업무 분장 희망원 → 구글 시트 저장 (Google Apps Script 웹 앱)
 *
 * 설치: 구글 시트 → 확장 프로그램 → Apps Script → 이 파일 내용을 붙여넣기 → 저장
 *       → 배포 → 새 배포 → 유형: 웹 앱
 *         - 다음 사용자 인증 정보로 실행: 나
 *         - 액세스 권한이 있는 사용자: 모든 사용자
 *       → 배포 후 나오는 웹 앱 URL(…/exec)을 index.html 의 SHEET_URL 에 넣기
 *
 * 동작: 시트 두 개에 저장
 *   - '응답'(최종본): 교사(성명 + 생년월일)마다 한 줄. 다시 제출하면 최신 내용으로 덮어씀.
 *   - '전체기록': 제출할 때마다 한 줄씩 계속 추가. 덮어쓰지 않음.
 *
 * 코드를 고친 뒤에는 배포 관리 → 편집(연필) → 버전: 새 버전 → 배포 (웹 앱 URL은 그대로)
 */

const SHEET_NAME = '응답';      // 최종본 (기존 이름 유지: 이미 쌓인 자료를 그대로 씀)
const LOG_SHEET_NAME = '전체기록';

// 제출 마감 일시 (한국 시간). 예: '2026-12-12 17:00'
// 이 시각이 지나면 제출을 받지 않음. 비워 두면('') 마감 없이 계속 받음.
const DEADLINE = '2027-01-31 17:00';

// '2027-1-31 17:00', '2027-01-31 17:00', '2027. 1. 31. 17:00' 모두 인식 (한국 시간)
function deadlineTime_() {
  const m = String(DEADLINE).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})\D*?(?:(\d{1,2}):(\d{2}))?\s*$/);
  if (!m) return null;
  const [, y, mo, d, h = '23', mi = '59'] = m;
  return Date.UTC(+y, +mo - 1, +d, +h - 9, +mi);  // KST(UTC+9) → UTC
}

function isClosed_() {
  if (!DEADLINE) return false;
  const end = deadlineTime_();
  return end !== null && Date.now() > end;
}

// [시트 열 제목, 사이트에서 보내는 항목 이름]
const COLUMNS = [
  ['최종 제출 시각', '_time'],
  ['제출 횟수', '_count'],
  ['성명', 'name'],
  ['성별', 'gender'],
  ['생년월일', '_birth'],
  ['만 나이', 'age'],
  ['본교 발령일', '_join'],
  ['본교근무기간', '_joinWork'],
  ['전임교', 'prevSchool'],
  ['전임교 근무기간', '_prevWork'],
  ['연락처(본인)', 'tel'],
  ['비상시 연락처', 'tel2'],
  ['교육실경력', '_eduCareer'],
  ['2024년 업무', 'w2024'],
  ['2025년 업무', 'w2025'],
  ['2026년 업무', 'w2026'],
  ['전공교과', 'major'],
  ['2026 담임/부서', 'dept2026'],
  ['2026 교과 지도 학년', 'grade2026'],
  ['영역순위-부장', 'rkBujang'],
  ['영역순위-담임', 'rkDamim'],
  ['영역순위-비담임', 'rkBidam'],
  ['보직 1순위', 'bj1'],
  ['보직 2순위', 'bj2'],
  ['보직 3순위', 'bj3'],
  ['담임학년 1순위', 'gr1'],
  ['담임학년 2순위', 'gr2'],
  ['담임학년 3순위', 'gr3'],
  ['희망부서 1군 1순위', '_g1r1'],
  ['희망부서 1군 2순위', '_g1r2'],
  ['희망부서 1군 3순위', '_g1r3'],
  ['희망부서 2군 1순위', '_g2r1'],
  ['희망부서 2군 2순위', '_g2r2'],
  ['희망부서 2군 3순위', '_g2r3'],
  ['학년부장 추천-1학년', 'rec1'],
  ['학년부장 추천-2학년', 'rec2'],
  ['학년부장 추천-3학년', 'rec3'],
  ['특이사항', 'memo'],
];

const TEAMS_G1 = { t1: '교무기획', t2: '교육과정', t3: '교육연구', t4: '학생안전' };
const TEAMS_G2 = { t5: '미래교육자치', t6: '인문사회', t7: '진로진학상담', t8: '미래과학정보', t9: '예체능교육', t10: '학년부' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (isClosed_()) return json_({ ok: false, closed: true, error: '제출 기간이 끝났습니다.' });
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = String(d.name || '').trim();
    if (!name) return json_({ ok: false, error: '성명이 비어 있습니다.' });
    if (name.length > 30) return json_({ ok: false, error: '성명이 너무 깁니다.' });

    const row = buildRow_(d);
    lock.waitLock(20000);
    const sh = sheet_(SHEET_NAME);
    const values = sh.getDataRange().getValues();
    const iName = colIndex_('name'), iBirth = colIndex_('_birth'), iCount = colIndex_('_count');
    let target = -1;
    for (let r = 1; r < values.length; r++) {
      if (String(values[r][iName]).trim() === name && String(values[r][iBirth]) === String(row[iBirth])) { target = r; break; }
    }
    let rowNo;
    if (target === -1) { row[iCount] = '1'; rowNo = sh.getLastRow() + 1; }
    else { row[iCount] = String((Number(values[target][iCount]) || 1) + 1); rowNo = target + 1; }
    writeRow_(sh, rowNo, row);

    // 전체기록: 항상 맨 아래에 새 줄 추가 (제출 횟수 = 그 교사의 몇 번째 제출인지)
    const log = sheet_(LOG_SHEET_NAME);
    writeRow_(log, log.getLastRow() + 1, row);
    return json_({ ok: true, updated: target !== -1 });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// 브라우저에서 웹 앱 주소를 열었을 때 작동 여부 확인용
function doGet() {
  return json_({ ok: true, message: '업무 분장 희망원 수신 웹 앱이 작동 중입니다.', deadline: DEADLINE || '없음', closed: isClosed_() });
}

function buildRow_(d) {
  const s = v => (v === undefined || v === null) ? '' : String(v).slice(0, 2000);
  const ymd = (y, m, dd) => (s(y) && s(m) && s(dd)) ? `${s(y)}. ${s(m)}. ${s(dd)}.` : '';
  const ym = (y, m, unit) => (s(y) || s(m)) ? `${s(y) || 0}년 ${s(m) || 0}${unit}` : '';
  const ranks = (teams, rank) => Object.keys(teams).filter(k => s(d[k]) === String(rank)).map(k => teams[k]).join(', ');
  const derived = {
    _time: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    _count: '',
    _birth: ymd(d.bY, d.bM, d.bD),
    _join: ymd(d.jY, d.jM, d.jD),
    _joinWork: ym(d.jwY, d.jwM, '월'),
    _prevWork: ym(d.pY, d.pM, '개월'),
    _eduCareer: ym(d.eY, d.eM, '월'),
    _g1r1: ranks(TEAMS_G1, 1), _g1r2: ranks(TEAMS_G1, 2), _g1r3: ranks(TEAMS_G1, 3),
    _g2r1: ranks(TEAMS_G2, 1), _g2r2: ranks(TEAMS_G2, 2), _g2r3: ranks(TEAMS_G2, 3),
  };
  return COLUMNS.map(([, key]) => key in derived ? derived[key] : s(d[key]));
}

// 셀 서식을 '텍스트'로 지정한 뒤 기록: 전화번호 앞 0 유지, 날짜 자동 변환 방지, '='로 시작하는 입력도 수식이 되지 않음
function writeRow_(sh, rowNo, row) {
  const range = sh.getRange(rowNo, 1, 1, row.length);
  range.setNumberFormat('@');
  range.setValues([row]);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    const headers = COLUMNS.map(c => c[0]);
    if (name === LOG_SHEET_NAME) { headers[0] = '제출 시각'; headers[1] = '몇 번째 제출'; }
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold').setBackground('#eef0f3');
  }
  return sh;
}

function colIndex_(key) { return COLUMNS.findIndex(c => c[1] === key); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
