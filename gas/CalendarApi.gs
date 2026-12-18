/**
 * calendar.yulpo.es.kr (GitHub Pages) 프론트엔드용 API
 * - 기존 Code.gs 함수(getSettingsData, verifyPassword, normalizeDateStr, updateAllSettings)를 그대로 사용합니다.
 * - 2027학년도는 '2027 Events' 시트, 2026학년도(참고용·읽기 전용)는 기존 '행사자료' 시트를 읽습니다.
 * - 새 학년도를 추가하려면 CAL_YEARS에 한 줄 추가하고 CAL_DEFAULT_YEAR를 바꾸면 됩니다.
 */
const CAL_YEARS = {
  '2027': { sheet: '2027 Events', editable: true },
  '2026': { sheet: '행사자료', editable: false }
};
const CAL_DEFAULT_YEAR = '2027';
const CAL_HEADER = ['일', '요일', '교육활동', '대상', '일시', '장소', '담당자', '주간운영'];
const CAL_DAYS = ['일', '월', '화', '수', '목', '금', '토'];

/* ---------- 진입점 ---------- */
// Code.gs의 doGet 첫 줄에 다음 한 줄이 들어 있어야 합니다.
//   if (e && e.parameter && e.parameter.action) return calendarApiGet_(e);
function doPost(e) {
  return calendarApiPost_(e);
}

function calendarApiGet_(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === 'data') return calJson_(calGetData_(p.year));
    return calJson_({ ok: false, message: '알 수 없는 요청입니다.' });
  } catch (err) {
    return calJson_({ ok: false, message: String(err && err.message || err) });
  }
}

function calendarApiPost_(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (body.action) {
      case 'verify':   return calJson_(Object.assign({ ok: true }, verifyPassword(body.password)));
      case 'add':      return calJson_(calWrite_(body, 'add'));
      case 'update':   return calJson_(calWrite_(body, 'update'));
      case 'delete':   return calJson_(calWrite_(body, 'delete'));
      case 'settings': return calJson_(calSaveSettings_(body));
      default:         return calJson_({ ok: false, message: '알 수 없는 요청입니다.' });
    }
  } catch (err) {
    return calJson_({ ok: false, message: String(err && err.message || err) });
  }
}

/* ---------- 조회 ---------- */
function calGetData_(year) {
  const cfg = calYearCfg_(year);
  return {
    ok: true,
    year: cfg.year,
    editable: cfg.editable,
    defaultYear: CAL_DEFAULT_YEAR,
    years: Object.keys(CAL_YEARS).sort().reverse().map(y => ({ year: y, editable: CAL_YEARS[y].editable })),
    settings: calPublicSettings_(),
    schedules: calReadSchedules_(cfg)
  };
}

function calReadSchedules_(cfg) {
  const sheet = calGetSheet_(cfg);
  const result = [];
  if (!sheet) return result;
  const data = sheet.getDataRange().getValues();
  const baseYear = parseInt(cfg.year, 10);
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    const dateStr = normalizeDateStr(row[0], baseYear);
    if (!dateStr) continue;
    result.push({
      rowIndex: i + 1,
      date: dateStr,
      activity: calStr_(row[2]),
      target: calStr_(row[3]),
      time: calStr_(row[4]),
      location: calStr_(row[5]),
      manager: calStr_(row[6])
    });
  }
  result.sort((a, b) => a.date.localeCompare(b.date));
  return result;
}

/* ---------- 쓰기 (추가/수정/삭제) ---------- */
function calWrite_(body, mode) {
  const cfg = calYearCfg_(body.year);
  if (!cfg.editable) return { ok: false, message: cfg.year + '학년도 자료는 참고용(읽기 전용)입니다.' };
  const auth = verifyPassword(body.password);
  if (!auth.valid) return { ok: false, message: '권한이 없습니다. 다시 로그인해 주세요.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = calGetSheet_(cfg);
    if (mode === 'add') {
      const item = calCleanItem_(body.item);
      sheet.appendRow(calRow_(item));
    } else {
      const rowIndex = parseInt(body.rowIndex, 10);
      if (!(rowIndex >= 2 && rowIndex <= sheet.getLastRow())) return { ok: false, message: '대상 행을 찾을 수 없습니다.' };
      // 다른 사람이 먼저 바꾼 행을 덮어쓰지 않도록 확인
      if (body.expect) {
        const cur = sheet.getRange(rowIndex, 1, 1, 3).getValues()[0];
        const curDate = normalizeDateStr(cur[0], parseInt(cfg.year, 10));
        if (curDate !== body.expect.date || calStr_(cur[2]) !== calStr_(body.expect.activity)) {
          return { ok: false, message: '그 사이 다른 분이 자료를 바꿨어요. 새로고침한 뒤 다시 시도해 주세요.', reload: true };
        }
      }
      if (mode === 'update') {
        const item = calCleanItem_(body.item);
        sheet.getRange(rowIndex, 1, 1, 7).setValues([calRow_(item).slice(0, 7)]);
      } else {
        sheet.deleteRow(rowIndex);
      }
    }
    SpreadsheetApp.flush();
    return { ok: true, schedules: calReadSchedules_(cfg) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 설정 저장 (총괄 관리자) ---------- */
function calSaveSettings_(body) {
  const s = body.settings || {};
  const allowed = ['schoolName', 'schoolAddress', 'schoolPhone', 'schoolSite', 'schoolMail', 'userPassword', 'adminPassword'];
  const clean = {};
  allowed.forEach(k => {
    if (s[k] === undefined || s[k] === null) return;
    const v = String(s[k]).trim();
    if (/password/i.test(k) && v === '') return; // 비워 두면 기존 비밀번호 유지
    clean[k] = v;
  });
  const res = updateAllSettings(clean, body.password);
  if (!res.success) return { ok: false, message: res.message };
  return { ok: true, settings: calPublicSettings_() };
}

/* ---------- 시트 준비 ---------- */
function calGetSheet_(cfg) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(cfg.sheet);
  if (sheet) return sheet;
  if (!cfg.editable) return null;
  return calCreateYearSheet_(cfg);
}

/**
 * 새 학년도 시트를 만들고, 기존 '행사자료'에 있는 해당 연도 1~2월 행을 복사합니다.
 * (예: 2027 Events ← 2027-01, 2027-02 행) 원본은 그대로 둡니다.
 * 편집기에서 setup2027Sheet()를 직접 실행해도 됩니다.
 */
function calCreateYearSheet_(cfg) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.insertSheet(cfg.sheet);
  sheet.getRange(1, 1, 1, CAL_HEADER.length).setValues([CAL_HEADER]).setFontWeight('bold').setBackground('#e2e8f0');
  sheet.setFrozenRows(1);
  sheet.getRange('A:A').setNumberFormat('@'); // 날짜를 YYYY-MM-DD 글자로 보관

  const src = ss.getSheetByName('행사자료');
  if (src) {
    const prefix = new RegExp('^' + cfg.year + '-0[12]-');
    const data = src.getDataRange().getValues();
    const rows = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[0]) continue;
      const ds = normalizeDateStr(r[0], parseInt(cfg.year, 10) - 1); // 행사자료는 직전 학년도 기준
      if (!prefix.test(ds)) continue;
      const row = r.slice(0, 8).map(calStr_);
      while (row.length < 8) row.push('');
      row[0] = ds;
      row[1] = calDayOf_(ds) || row[1];
      rows.push(row);
    }
    rows.sort((a, b) => a[0].localeCompare(b[0]));
    if (rows.length) sheet.getRange(2, 1, rows.length, 8).setValues(rows);
  }
  return sheet;
}

function setup2027Sheet() {
  const cfg = calYearCfg_('2027');
  const sheet = calGetSheet_(cfg);
  Logger.log(cfg.sheet + ' 준비 완료: ' + (sheet.getLastRow() - 1) + '행');
}

/* ---------- 도우미 ---------- */
function calYearCfg_(year) {
  const y = String(year || CAL_DEFAULT_YEAR);
  const cfg = CAL_YEARS[y];
  if (!cfg) throw new Error('지원하지 않는 학년도입니다: ' + y);
  return { year: y, sheet: cfg.sheet, editable: cfg.editable };
}

function calPublicSettings_() {
  const s = getSettingsData();
  const out = {};
  Object.keys(s).forEach(k => { if (!/password/i.test(k)) out[k] = s[k]; });
  return out;
}

function calCleanItem_(item) {
  item = item || {};
  const date = calStr_(item.date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜 형식이 올바르지 않습니다.');
  const activity = calStr_(item.activity);
  if (!activity) throw new Error('교육활동(행사명)을 입력해 주세요.');
  return {
    date: date,
    activity: activity,
    target: calStr_(item.target),
    time: calStr_(item.time),
    location: calStr_(item.location),
    manager: calStr_(item.manager)
  };
}

function calRow_(it) {
  return [it.date, calDayOf_(it.date), it.activity, it.target, it.time, it.location, it.manager, ''];
}

function calDayOf_(ds) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ds || '');
  if (!m) return '';
  return CAL_DAYS[new Date(+m[1], +m[2] - 1, +m[3]).getDay()];
}

function calStr_(v) {
  if (v === undefined || v === null) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).trim();
}

function calJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
