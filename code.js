/**
 * 기장중학교 교사 회원 명부 쓰기 전용 웹 앱
 *
 * 독립형(스프레드시트에 묶이지 않은) Apps Script 웹앱입니다.
 * 연결할 스프레드시트는 웹앱 주소 뒤에 ?page=setup 을 붙여 연 '관리자 설정' 화면에서 고릅니다.
 *
 * 교무 도우미 웹 앱 전체의 서버 역할(시트 읽기·로그인·저장·시간표 캐시·회원 명부)을 담당합니다.
 */

/* ---------------- 공통: 스프레드시트 재사용 · 시트 읽기 캐시 · 로그인 시도 제한 ---------------- */
// 한 번의 요청(실행) 안에서는 같은 스프레드시트를 한 번만 엽니다. openById는 호출할 때마다 수백 ms가 걸립니다.
var SPREADSHEET_MEMO_ = {};
function openSpreadsheet_(id) {
  if (!SPREADSHEET_MEMO_[id]) {
    try {
      SPREADSHEET_MEMO_[id] = SpreadsheetApp.openById(id);
    } catch (error) {
      // 코드에 적힌 시트 ID가 이 스프레드시트와 다르거나(사본을 만든 경우 등) 접근 권한이 없으면,
      // 이 앱스크립트가 연결된 스프레드시트를 대신 사용합니다.
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (!active) throw new Error('스프레드시트를 열 권한이 없습니다. 사이트 설정 시트의 시트 주소가 지금 쓰는 스프레드시트 주소와 같은지 확인하세요. (' + errorMessage_(error) + ')');
      SPREADSHEET_MEMO_[id] = active;
    }
  }
  return SPREADSHEET_MEMO_[id];
}

// 자주 읽는 시트는 5분 동안 서버 캐시에 보관합니다. 웹앱에서 저장하거나 시트를 직접 편집하면(onEdit) 해당 시트 캐시를 바로 지웁니다.
const SHEET_CACHE_SECONDS = 300;
function sheetCacheKey_(name) {
  // 연결된 스프레드시트가 바뀌면 이전 시트의 캐시를 쓰지 않도록 시트 ID를 키에 넣습니다.
  let home = '';
  try { home = homeSpreadsheetId_().slice(0, 16); } catch (e) {}
  return 'sheet:v2:' + home + ':' + Utilities.base64EncodeWebSafe(String(name || ''), Utilities.Charset.UTF_8);
}
function cachedSheetRows_(spreadsheet, name) {
  const cache = CacheService.getScriptCache();
  const key = sheetCacheKey_(name);
  try {
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch (e) {}
  const rows = readSheetRowsRaw_(spreadsheet, name);
  try {
    const text = JSON.stringify(rows);
    if (Utilities.newBlob(text).getBytes().length < 95000) cache.put(key, text, SHEET_CACHE_SECONDS);
  } catch (e) {}
  return rows;
}
function invalidateSheetCache_(names) {
  try { CacheService.getScriptCache().removeAll(names.map(sheetCacheKey_)); } catch (e) {}
}

// 같은 아이디로 비밀번호를 5번 틀리면 10분 동안 로그인을 막습니다.
const LOGIN_MAX_FAILS = 5;
const LOGIN_LOCK_SECONDS = 600;
function loginFailKey_(loginId) {
  return 'loginfail:' + Utilities.base64EncodeWebSafe(String(loginId || '').trim(), Utilities.Charset.UTF_8).slice(0, 200);
}
function assertLoginNotLocked_(loginId) {
  const count = Number(CacheService.getScriptCache().get(loginFailKey_(loginId)) || 0);
  if (count >= LOGIN_MAX_FAILS) throw new Error('비밀번호를 ' + LOGIN_MAX_FAILS + '번 잘못 입력해 10분 동안 로그인이 제한됩니다. 잠시 후 다시 시도하세요.');
}
function recordLoginFail_(loginId) {
  const cache = CacheService.getScriptCache();
  const key = loginFailKey_(loginId);
  const count = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(count), LOGIN_LOCK_SECONDS);
}
function clearLoginFails_(loginId) {
  const cache = CacheService.getScriptCache();
  const key = loginFailKey_(loginId);
  if (cache.get(key)) cache.remove(key);
}

// 스프레드시트 ID를 코드에 고정하지 않습니다. 스크립트 속성 HOME_SPREADSHEET_ID에 저장된 스프레드시트를 씁니다.
// (예전처럼 스프레드시트에 묶어서 써도, 처음 한 번 연결된 스프레드시트를 자동으로 저장해 씁니다.)
const HOME_SPREADSHEET_PROPERTY = 'HOME_SPREADSHEET_ID';
var HOME_SPREADSHEET_MEMO_ = '';
function homeSpreadsheetId_() {
  if (HOME_SPREADSHEET_MEMO_) return HOME_SPREADSHEET_MEMO_;
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(HOME_SPREADSHEET_PROPERTY) || '';
  if (!id) {
    try {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (active) { id = active.getId(); props.setProperty(HOME_SPREADSHEET_PROPERTY, id); }
    } catch (e) {}
  }
  if (!id) throw new Error('연결된 스프레드시트가 없습니다. 웹앱 주소 뒤에 ?page=setup 을 붙여 관리자 설정 화면에서 스프레드시트를 연결하세요.');
  HOME_SPREADSHEET_MEMO_ = id;
  return id;
}
const CODE_VERSION = '2026-12-11-v15';
const ROSTER_SHEET_NAME = '교사 아이디 비번';
const TEACHER_PERMISSION_SHEET_NAME = '교사 권한 관리';
const ROSTER_SECRET_PROPERTY = 'SHEET_WRITE_SECRET';

/** 스프레드시트를 열 때 상단에 시간표 캐시 관리 메뉴를 표시합니다. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ 처음 설정')
    .addItem('🧰 필요한 시트 모두 만들기', 'setupAll')
    .addToUi();
  SpreadsheetApp.getUi()
    .createMenu('🗓️ 시간표 관리')
    .addItem('🔄 시간표 캐시 지금 업데이트', 'menuSyncTimetableCache_')
    .addItem('⏱️ 30분 자동 업데이트 켜기', 'menuEnableTimetableTrigger_')
    .addItem('⏹️ 30분 자동 업데이트 끄기', 'menuDisableTimetableTrigger_')
    .addSeparator()
    .addItem('ⓘ 시간표 캐시 상태 보기', 'menuShowTimetableSyncStatus_')
    .addToUi();
  SpreadsheetApp.getUi()
    .createMenu('🍱 조별 당번표 관리')
    .addItem('▦ 조별 반복 당번표 만들기', 'createWeeklyDutyRotationSheet')
    .addItem('↻ 이번 주 조 상태 업데이트', 'updateWeeklyDutyRotationStatus')
    .addItem('ⓘ 이번 주 당번 확인', 'showWeeklyDutyRotationStatus')
    .addToUi();
  SpreadsheetApp.getUi()
    .createMenu('👥 회원 명부 관리')
    .addItem('교사 권한 관리 시트 만들기·동기화', 'setupTeacherPermissionColumns')
    .addItem('권한 열 자동 만들기', 'setupTeacherPermissionColumns')
    .addToUi();
  SpreadsheetApp.getUi()
    .createMenu('📋 명렬표 관리')
    .addItem('📤 학년별 명렬표 엑셀 업로드', 'menuUploadRosterExcel_')
    .addItem('🔄 전체 명렬표 다시 만들기', 'rebuildAllRosterSheet_')
    .addSeparator()
    .addItem('👥 교직원 명렬 한글 업로드', 'menuUploadStaffRosterHwp_')
    .addToUi();
  SpreadsheetApp.getUi()
    .createMenu('🔗 사이트 설정 관리')
    .addItem('🆕 사이트 설정 시트 만들기', 'menuCreateSiteConfigSheet_')
    .addToUi();
}

/**
 * '학사일정' 시트를 사람이 직접 시트에서 편집(추가·수정)했을 때도 자동으로 날짜순 정렬합니다.
 * (웹앱을 거친 추가·수정은 dashboardWrite_ 안에서 별도로 정렬합니다.)
 * 스프레드시트 API로 값을 바꾸는 것(sort 포함)은 onEdit을 다시 부르지 않으므로 무한 반복 걱정은 없습니다.
 */
function onEdit(e) {
  handleSheetEdit(e);
}

function menuCreateSiteConfigSheet_() {
  const ui = SpreadsheetApp.getUi();
  try {
    const sheet = siteConfigSheet_();
    writeSiteConfigToSheet_(readSiteConfig_()); // 항목 이름을 항상 최신 한글 라벨로 맞춰줍니다.
    try { SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet); } catch (e) {}
    ui.alert('사이트 설정 시트 준비 완료', `'${SITE_CONFIG_SHEET_NAME}' 시트를 확인·정리했습니다. '주소/값' 칸을 직접 고치면 웹앱에 바로 반영됩니다.\n\n'시트 주소' 칸은 전체 링크를 그대로 붙여넣으셔도 됩니다.`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('오류', errorMessage_(error), ui.ButtonSet.OK);
  }
}

function menuSyncTimetableCache_() {
  const spreadsheet = homeSpreadsheet_();
  toast_('컴시간 원본에서 최신 시간표를 가져오는 중입니다...', '시간표 관리', 20);
  try {
    const result = syncTimetableCache();
    toast_(`${result.periods}개 기간, ${result.rows}개 수업 행을 시간표 캐시에 저장했습니다.`, '시간표 업데이트 완료', 10);
    SpreadsheetApp.getUi().alert('시간표 캐시 업데이트 완료', `${result.periods}개 기간의 ${result.rows}개 수업 행을 ‘시간표 캐시’ 시트에 저장했습니다.`, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    SpreadsheetApp.getUi().alert('시간표 캐시 업데이트 실패', errorMessage_(error), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function menuEnableTimetableTrigger_() {
  const spreadsheet = homeSpreadsheet_();
  toast_('30분 자동 업데이트를 설정하고 첫 동기화를 실행합니다...', '시간표 관리', 20);
  try {
    const result = createTimetableTrigger();
    SpreadsheetApp.getUi().alert('30분 자동 업데이트 설정 완료', `지금 시간표를 갱신했고, 이후 30분마다 자동 갱신합니다.\n(${result.rows}개 수업 행 저장)`, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    SpreadsheetApp.getUi().alert('자동 업데이트 설정 실패', errorMessage_(error), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function menuDisableTimetableTrigger_() {
  const count = removeTimetableTriggers_();
  SpreadsheetApp.getUi().alert('자동 업데이트 중지', `${count}개의 30분 자동 업데이트 트리거를 삭제했습니다.`, SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuShowTimetableSyncStatus_() {
  const spreadsheet = homeSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(TIMETABLE_SHEET_NAME);
  const rows = sheet ? Math.max(0, sheet.getLastRow() - 1) : 0;
  const lastSync = PropertiesService.getScriptProperties().getProperty('TIMETABLE_LAST_SYNC') || '기록 없음';
  SpreadsheetApp.getUi().alert('시간표 캐시 상태', `시간표 캐시 행 수: ${rows}\n마지막 성공 동기화: ${lastSync}\n30분 자동 갱신: ${hasTimetableTrigger_() ? '켜짐' : '꺼짐'}`, SpreadsheetApp.getUi().ButtonSet.OK);
}

const SITE_CONFIG_PROPERTY = 'GIJANG_SITE_CONFIG_V1';
const SITE_CONFIG_DEFAULTS = {
  sheetId: '', // 비워 두면 연결된 스프레드시트를 사용합니다.
  // ⚠️ 2026-09-23: "새 배포"로 다시 배포하면서 주소가 또 바뀌었습니다(AKfycby4cP... → AKfycbyCHl...).
  // '사이트 설정' 시트가 새로 만들어질 때 이 값이 그대로 들어가는데, 예전 주소로 채워지면
  // '바로가기 사이트 추가' 등 모든 저장 기능이 실패합니다. index.html의 WRITE_API_URL과
  // dashboard-config.js의 GIJANG_WRITE_API_URL과 항상 같은 값으로 맞춰주세요.
  // (앞으로는 이 주소를 다시 바꾸지 않으려면, "새 배포"가 아니라 기존 배포를
  // "편집(연필 아이콘) → 버전: 새 버전 → 배포"로 갱신하세요. 그래야 /exec 주소가 그대로 유지됩니다.)
  writeApiUrl: '', // 새 스프레드시트에서는 비워 둡니다. 배포 후 나온 /exec 주소를 '사이트 설정' 시트에 넣으세요.
  timetableOfficialUrl: 'http://comci.net:4082/th',
  timetableServerUrl: '',
  windowsInstallerUrl: 'https://github.com/teacher9sgoo-max/gijang-teacher-helper/releases/latest',
  schoolCode: '75378',
  // 바로가기 사이트 메뉴를 화면 어디에 보여줄지는 개인 설정이 아니라, 마스터가 한 번 정하면
  // 모든 교사에게 똑같이 적용되는 값이어야 하므로 (기기별 localStorage가 아니라) 여기 사이트
  // 설정에 저장합니다. 값: 'top'(상단 배너, 기본) · 'right' · 'left' · 'bottom'
  quickLinksPosition: 'top'
};
const QUICK_LINKS_POSITIONS = ['top', 'right', 'left', 'bottom'];

// 자료는 항상 연결된 스프레드시트(HOME_SPREADSHEET_ID)에서 읽고 씁니다.
// (예전에는 '사이트 설정' 시트의 시트 주소를 따랐지만, 시트를 복사해 쓰면 옛 시트로 저장되는 문제가 있어 연결 설정 하나로 통일했습니다.)
function configuredSpreadsheetId_() {
  return homeSpreadsheetId_();
}

// '사이트 설정' 시트는 항상 이 앱스크립트가 연결된 스프레드시트 안에 둡니다.
// 그래야 설정값 자체가 잘못돼도(예: sheetId를 엉뚱하게 저장) 설정 시트를 계속 찾아서 고칠 수 있습니다.
const SITE_CONFIG_SHEET_NAME = '사이트 설정';
const SITE_CONFIG_FIELDS = [
  { key: 'sheetId', label: '시트 주소(구글 스프레드시트 링크)' },
  { key: 'writeApiUrl', label: '앱스크립트 주소(웹앱 /exec 링크)' },
  { key: 'timetableOfficialUrl', label: '시간표 공식 사이트 주소' },
  { key: 'timetableServerUrl', label: '시간표 서버 주소(선택 사항)' },
  { key: 'windowsInstallerUrl', label: '설치파일 다운로드 주소' },
  { key: 'schoolCode', label: '학교 코드' },
  { key: 'quickLinksPosition', label: '바로가기 메뉴 위치(top/right/left/bottom)' }
];
const SITE_CONFIG_KEYS = SITE_CONFIG_FIELDS.map(function(f) { return f.key; });

function siteConfigFieldLabel_(key) {
  const found = SITE_CONFIG_FIELDS.filter(function(f) { return f.key === key; })[0];
  return found ? found.label : key;
}

// 시트의 A열에는 한글 라벨이 적히지만, 예전 버전(영문 키)으로 저장된 셀도 계속 인식합니다.
function siteConfigKeyFromCell_(cellText) {
  const text = String(cellText || '').trim();
  const byLabel = SITE_CONFIG_FIELDS.filter(function(f) { return f.label === text; })[0];
  if (byLabel) return byLabel.key;
  const byKey = SITE_CONFIG_FIELDS.filter(function(f) { return f.key === text; })[0];
  return byKey ? byKey.key : '';
}

// '시트 주소' 칸은 전체 링크를 그대로 붙여넣어도 되고, ID만 적어도 됩니다.
function extractSheetId_(value) {
  const text = String(value || '').trim();
  const matched = text.match(/\/d\/([A-Za-z0-9_-]{20,})/);
  if (matched) return matched[1];
  if (/^[A-Za-z0-9_-]{20,}$/.test(text)) return text;
  return '';
}

function siteConfigSheet_() {
  const spreadsheet = openSpreadsheet_(homeSpreadsheetId_());
  let sheet = spreadsheet.getSheetByName(SITE_CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SITE_CONFIG_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([['항목', '주소/값']]).setFontWeight('bold');
    const seedRows = SITE_CONFIG_FIELDS.map(function(f) {
      const value = f.key === 'sheetId'
        ? ('https://docs.google.com/spreadsheets/d/' + homeSpreadsheetId_() + '/edit')
        : String(SITE_CONFIG_DEFAULTS[f.key] || '');
      return [f.label, value];
    });
    sheet.getRange(2, 1, seedRows.length, 2).setValues(seedRows);
    sheet.getRange(2, 2, seedRows.length, 1).setNumberFormat('@STRING@');
    sheet.autoResizeColumns(1, 1);
    sheet.setColumnWidth(2, 420);
  }
  return sheet;
}

// '사이트 설정' 시트에 예전(더 이상 쓰지 않는) 앱스크립트 주소가 저장돼 있으면, 그 값을 무시하고
// 최신 기본 주소를 씁니다. (예전 배포 주소가 기본값으로 잘못 들어가 있던 문제를 시트에 이미
// 저장된 값까지 포함해서 자동으로 고쳐줍니다. 정상적인 최신 주소를 직접 저장한 경우에는 영향 없습니다.)
const LEGACY_WRITE_API_URLS_ = [
  'https://script.google.com/macros/s/AKfycbxGOJ4oPC2W1qqcger47LhvgDFhVuLLCBxoottOvT09pwp3-wyA91i6Yustckm7IG1Z/exec',
  'https://script.google.com/macros/s/AKfycbxucaf195_4iYTZOyTur0N7QMGUUAGoqUquJp26gXRBmqOnCDlABHl-HlIyTB1ibvew/exec',
  // 2026-09-23: "새 버전으로 배포"가 아니라 "새 배포"로 만들어서 주소가 또 바뀐 경우입니다.
  // (앱스 스크립트는 기존 배포를 "편집(연필 아이콘) → 새 버전"으로 갱신해야 주소가 그대로 유지되고,
  // "새 배포"를 누르면 완전히 다른 /exec 주소가 새로 생깁니다.)
  'https://script.google.com/macros/s/AKfycby4cPpIOv4szV-xQB8OaEYr4rWq2Qh84A6mhld--nTWCWDqxpNXqYsK9qdlglB7jbjm/exec',
  // 2026-09-23: 대화 중에 후보로 언급됐던 다른 주소들도 혹시 '사이트 설정' 시트에 저장돼 있을
  // 경우를 대비해 함께 무시 목록에 넣습니다. (바로가기 추가·개인 일정 추가가 "회원 명부 쓰기
  // 인증 실패"로 실패하는 원인이, 지금 쓰는 배포 주소 자체가 아니라 '사이트 설정' 시트에 저장된
  // 옛 주소를 프론트엔드가 최신 주소보다 우선해서 덮어써버리는 것으로 확인됐습니다.)
  'https://script.google.com/macros/s/AKfycbzJwCBvQc8ZSwHBV0vLrOLzOYNTc6qDGsJQfrn1QczF8pdCH7Fb0PJB23ycCUF4DLZj/exec',
  'https://script.google.com/macros/s/AKfycbxo9hGf1i6QuIAO8MbG5CE2OmGGOMSol56MH_4NV469ZLg2xMkaxf7nmutfNN5wUqLU/exec'
];

var SITE_CONFIG_MEMO_ = null;
const SITE_CONFIG_CACHE_KEY = 'siteConfig:v1';
function invalidateSiteConfigCache_() {
  SITE_CONFIG_MEMO_ = null;
  try { CacheService.getScriptCache().remove(SITE_CONFIG_CACHE_KEY); } catch (e) {}
}

// 사이트 설정은 모든 요청이 맨 처음 읽는 값이라, 실행 안에서는 한 번만 읽고 10분 동안 캐시에 보관합니다.
function readSiteConfig_() {
  if (SITE_CONFIG_MEMO_) return Object.assign({}, SITE_CONFIG_MEMO_);
  try {
    const hit = CacheService.getScriptCache().get(SITE_CONFIG_CACHE_KEY);
    if (hit) { SITE_CONFIG_MEMO_ = JSON.parse(hit); return Object.assign({}, SITE_CONFIG_MEMO_); }
  } catch (e) {}
  const config = readSiteConfigFromSheet_();
  SITE_CONFIG_MEMO_ = config;
  try { CacheService.getScriptCache().put(SITE_CONFIG_CACHE_KEY, JSON.stringify(config), 600); } catch (e) {}
  return Object.assign({}, config);
}

function readSiteConfigFromSheet_() {
  const config = Object.assign({}, SITE_CONFIG_DEFAULTS);
  try {
    const sheet = siteConfigSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
      rows.forEach(function(row) {
        const key = siteConfigKeyFromCell_(row[0]);
        const rawValue = String(row[1] || '').trim();
        if (!key || !rawValue) return;
        if (key === 'writeApiUrl' && LEGACY_WRITE_API_URLS_.indexOf(rawValue.replace(/\/$/, '')) >= 0) return;
        config[key] = key === 'sheetId' ? (extractSheetId_(rawValue) || config.sheetId) : rawValue;
      });
    }
  } catch (error) {
    // 시트를 못 읽는 경우(권한 문제 등)에도 기본값으로 계속 동작합니다.
  }
  try { config.sheetId = homeSpreadsheetId_(); } catch (e) {}
  return config;
}

function writeSiteConfigToSheet_(config) {
  const sheet = siteConfigSheet_();
  const lastRow = sheet.getLastRow();
  const existing = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  const rowByKey = {};
  existing.forEach(function(row, i) {
    const key = siteConfigKeyFromCell_(row[0]);
    if (key) rowByKey[key] = i + 2;
  });
  SITE_CONFIG_FIELDS.forEach(function(field) {
    const key = field.key;
    const value = key === 'sheetId'
      ? ('https://docs.google.com/spreadsheets/d/' + String(config[key] || '') + '/edit')
      : String(config[key] == null ? '' : config[key]);
    const rowNumber = rowByKey[key] || (sheet.getLastRow() + 1);
    sheet.getRange(rowNumber, 1).setValue(field.label); // 예전 영문 키였다면 한글 라벨로 갱신
    sheet.getRange(rowNumber, 2).setNumberFormat('@STRING@').setValue(value);
  });
}

function cleanSiteUrl_(value) {
  const text = String(value == null ? '' : value).trim();
  if (!text) return '';
  if (!/^https?:\/\//i.test(text)) throw new Error('주소는 http:// 또는 https://로 시작해야 합니다.');
  return text.replace(/\/$/, '');
}

function siteConfigGet_() { return json_({ success: true, config: readSiteConfig_() }); }

function siteConfigUpdate_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.isMaster) throw new Error('사이트 설정은 마스터 계정만 변경할 수 있습니다.');
  const input = request.config || {};
  let notice = '';
  if (input.sheetId != null && String(input.sheetId).trim()) {
    const id = extractSheetId_(input.sheetId);
    if (!id) throw new Error('시트 주소(링크) 또는 ID가 올바르지 않습니다.');
    // 다른 스프레드시트 주소를 저장하면 그 스프레드시트로 연결을 바꾸고 필요한 시트를 만듭니다.
    if (id !== homeSpreadsheetId_()) notice = connectSpreadsheet_(id).message;
  }
  const config = readSiteConfig_();
  config.sheetId = homeSpreadsheetId_();
  ['writeApiUrl', 'timetableOfficialUrl', 'timetableServerUrl', 'windowsInstallerUrl'].forEach(function(key) {
    if (input[key] != null) config[key] = cleanSiteUrl_(input[key]);
  });
  if (input.schoolCode != null) config.schoolCode = String(input.schoolCode).trim();
  if (input.quickLinksPosition != null) {
    const pos = String(input.quickLinksPosition).trim().toLowerCase();
    if (QUICK_LINKS_POSITIONS.indexOf(pos) < 0) throw new Error('바로가기 메뉴 위치는 top/right/left/bottom 중 하나여야 합니다.');
    config.quickLinksPosition = pos;
  }
  writeSiteConfigToSheet_(config);
  invalidateSiteConfigCache_();
  PropertiesService.getScriptProperties().setProperty(SITE_CONFIG_PROPERTY, JSON.stringify(config)); // 백업용으로 계속 같이 저장
  return json_({ success: true, config: config, notice: notice, message: notice || '사이트 설정이 저장되었습니다.' });
}

/* ---------------- 시트 읽기·로그인을 서버가 대신 처리 (스프레드시트를 비공개로 돌려도 동작) ---------------- */
// 시트별 읽기 권한
//  - PUBLIC_READ_SHEETS: 로그인 전 대시보드에 필요한 공개 자료
//  - PRIVATE_RECORD_SHEETS: 교사 개인 기록(수업 진도·학생 활동 기록). 마스터를 포함해 누구도 시트를 통째로 읽을 수 없고,
//    각 교사는 personalRecords로 '본인 기록'만 받습니다.
//  - MASTER_READ_SHEETS: 마스터만 통째로 읽을 수 있는 자료
//  - 그 밖의 시트(전체 명렬표·교사 명부·교사 권한 관리 등): 로그인한 교사만 읽을 수 있음
const PUBLIC_READ_SHEETS = ['학사일정', '담임교사 전달사항', '급식당번', '조별 반복 당번표', '교사 바로가기 링크', '개인 달력 설정', '개인 일정', '시간표 캐시'];
const PRIVATE_RECORD_SHEETS = ['학생 활동 기록', '수업 진도'];
const MASTER_READ_SHEETS = ['사이트 설정'];
const PRIVATE_RECORD_MESSAGE = '수업 진도·학생 활동 기록은 본인 기록만 볼 수 있습니다.';
const LOGIN_REQUIRED_MESSAGE = '로그인이 필요한 자료입니다.';

function readSheetRowsRaw_(spreadsheet, name) {
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) throw new Error("'" + name + "' 시트를 찾지 못했습니다.");
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return [];
  const rows = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  if (name === ROSTER_SHEET_NAME && rows.length) {
    // '교사 아이디 비번' 시트는 비밀번호 칸을 항상 비워서 돌려줍니다. 브라우저는 절대 실제 비밀번호를 받지 않습니다.
    const header = rows[0].map(function(v) { return String(v || '').replace(/\s+/g, '').trim(); });
    const pwIndex = header.findIndex(function(h) { return ['비밀번호', '비번', '패스워드'].indexOf(h) >= 0; });
    if (pwIndex >= 0) {
      for (var i = 1; i < rows.length; i++) rows[i][pwIndex] = '';
    }
  }
  return rows;
}

// 요청에 로그인 정보가 있으면 확인해서 계정을 돌려주고, 없으면 null(비로그인)입니다.
function viewerFromRequest_(request) {
  if (!String(request.loginId || '').trim() || !String(request.password || '')) return null;
  return accountWithPermissions_(request.loginId, request.password);
}

function canReadSheet_(name, viewer) {
  if (PRIVATE_RECORD_SHEETS.indexOf(name) >= 0) return false; // 마스터도 불가. 본인 기록은 personalRecords로만 조회
  if (PUBLIC_READ_SHEETS.indexOf(name) >= 0) return true;
  if (MASTER_READ_SHEETS.indexOf(name) >= 0) return !!(viewer && viewer.isMaster);
  return !!viewer;
}

// 개인 일정은 본인 일정과 '대시보드에 공개'를 켠 교사의 일정만 내려보냅니다. 비공개 일정은 서버 밖으로 나가지 않습니다.
function visiblePersonalScheduleRows_(spreadsheet, rows, viewer) {
  if (!rows.length) return rows;
  let prefs = [];
  try { prefs = cachedSheetRows_(spreadsheet, PERSONAL_CALENDAR_PREFS_SHEET_NAME); } catch (e) { prefs = []; }
  const shared = {};
  prefs.slice(1).forEach(function(row) {
    if (String(row[1] || '').trim().toUpperCase() === 'Y') shared[String(row[0] || '').trim()] = true;
  });
  const viewerId = viewer ? viewer.loginId : '';
  return [rows[0]].concat(rows.slice(1).filter(function(row) {
    const owner = String(row[1] || '').trim();
    return (viewerId && owner === viewerId) || shared[owner];
  }));
}

function readSheetForViewer_(spreadsheet, name, viewer) {
  if (PRIVATE_RECORD_SHEETS.indexOf(name) >= 0) throw new Error(PRIVATE_RECORD_MESSAGE);
  if (!canReadSheet_(name, viewer)) throw new Error(LOGIN_REQUIRED_MESSAGE);
  if (name === PERSONAL_SCHEDULE_SHEET_NAME) return visiblePersonalScheduleRows_(spreadsheet, cachedSheetRows_(spreadsheet, name), viewer);
  return cachedSheetRows_(spreadsheet, name);
}

function sheetRead_(request) {
  const name = String(request.sheetName || '').trim();
  if (!name) throw new Error('시트 이름이 필요합니다.');
  const viewer = viewerFromRequest_(request);
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  return json_({ success: true, sheetName: name, rows: readSheetForViewer_(spreadsheet, name, viewer) });
}

// 여러 시트를 한 번의 요청으로 모아서 읽습니다. 권한이 없는 시트는 errors에 담고(loginRequired 목록에도 표시),
// 나머지 시트는 그대로 돌려줍니다. 로그인 전에도 공개 자료는 정상적으로 받을 수 있습니다.
function sheetReadBatch_(request) {
  const names = Array.isArray(request.sheetNames) ? request.sheetNames.map(function(n) { return String(n || '').trim(); }).filter(Boolean) : [];
  if (!names.length) throw new Error('시트 이름 목록이 필요합니다.');
  let viewer = null;
  try { viewer = viewerFromRequest_(request); } catch (error) { viewer = null; }
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const sheets = {};
  const errors = {};
  const loginRequired = [];
  names.forEach(function(name) {
    if (PRIVATE_RECORD_SHEETS.indexOf(name) >= 0) { errors[name] = PRIVATE_RECORD_MESSAGE; return; }
    if (!canReadSheet_(name, viewer)) { errors[name] = LOGIN_REQUIRED_MESSAGE; loginRequired.push(name); return; }
    try { sheets[name] = readSheetForViewer_(spreadsheet, name, viewer); }
    catch (error) { errors[name] = errorMessage_(error); }
  });
  return json_({ success: true, sheets: sheets, errors: errors, loginRequired: loginRequired, viewer: viewer ? viewer.loginId : '' });
}

// 교사 시간표 탭을 처음 열 때 쓰는 가벼운 조회입니다. 시간표 캐시 전체(20주 안팎) 대신 이번 기간과 다음 기간만 돌려줍니다.
function timetableRead_(request) {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const rows = readSheetRowsRaw_(spreadsheet, TIMETABLE_SHEET_NAME);
  if (rows.length < 2) return json_({ success: true, rows: rows, periods: [] });
  const header = rows[0];
  const startCol = header.findIndex(function(h) { return normalizeHeader_(h) === '기간시작일'; });
  if (startCol < 0) return json_({ success: true, rows: rows, periods: [] });
  const keyOf = function(value) { return String(value || '').replace(/[^0-9]/g, '').slice(0, 8); };
  const keys = {};
  rows.slice(1).forEach(function(row) { const k = keyOf(row[startCol]); if (k.length === 8) keys[k] = true; });
  const sorted = Object.keys(keys).sort();
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const past = sorted.filter(function(k) { return k <= today; });
  const future = sorted.filter(function(k) { return k > today; });
  const wanted = {};
  if (past.length) wanted[past[past.length - 1]] = true;
  if (future.length) wanted[future[0]] = true;
  if (!past.length && !future.length && sorted.length) wanted[sorted[sorted.length - 1]] = true;
  const filtered = [header].concat(rows.slice(1).filter(function(row) { return wanted[keyOf(row[startCol])]; }));
  return json_({ success: true, rows: filtered, periods: sorted, partial: sorted.length > Object.keys(wanted).length });
}

function loginCheck_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  return json_({ success: true, account: { id: account.loginId, name: account.realName, role: account.isMaster ? 'admin' : 'teacher' } });
}

function jsonp_(data, callback) {
  const safeCallback = String(callback || '').match(/^[A-Za-z_$][0-9A-Za-z_$\.]*$/) ? String(callback) : '';
  if (!safeCallback) return json_(data);
  return ContentService.createTextOutput(safeCallback + '(' + JSON.stringify(data) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doGet(e) {
  // 카드 뽑기 게임: 배포 주소 뒤에 ?page=draw 를 붙이면 Apps Script 프로젝트의 'draw-game' HTML 파일을 화면으로 보여줍니다.
  const page = String(e && e.parameter && e.parameter.page || '').trim();
  if (page === 'draw') return drawGamePage_();
  if (page === 'setup') return setupPage_();
  const action = String(e && e.parameter && e.parameter.action || '').trim();
  const callback = String(e && e.parameter && e.parameter.callback || '').trim();
  if (action === 'siteConfigGet') {
    const data = { success: true, config: readSiteConfig_() };
    return jsonp_(data, callback);
  }
  return jsonp_({ success: true, service: '기장중학교 교무 도우미', endpoint: 'doPost', permissionSheet: TEACHER_PERMISSION_SHEET_NAME, codeVersion: CODE_VERSION, features: ['sheetRead', 'sheetReadBatch', 'login', 'siteConfigSheet', 'calendarAutoSort', 'personalSchedule', 'quickLinksSave', 'personalCalendarPrefs', 'drawGamePage', 'sheetAccessPolicy', 'sheetCache', 'loginLimit', 'timetableRead', 'memberSave', 'rosterUpload', 'staffRosterUpload', 'standalone', 'adminTool'] }, callback);
}

/** 카드 뽑기 게임 화면 (HtmlService). Apps Script 편집기에서 HTML 파일 'draw-game'을 만들고 draw-game.html 내용을 붙여 넣어야 합니다. */
function drawGamePage_() {
  return HtmlService.createHtmlOutputFromFile('draw-game')
    .setTitle('뽑기 게임')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
   try {
    const request = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(request.action || '');
    if (action === 'activityAppend') return appendActivity_(request);
    if (action === 'progressAppend') return appendProgress_(request);
    if (action === 'personalRecords') return personalRecords_(request);
    if (action === 'personalRecordDelete') return personalRecordDelete_(request);
    if (action === 'dashboardWrite') return dashboardWrite_(request);
    if (action === 'personalScheduleWrite') return personalScheduleWrite_(request);
    if (action === 'personalCalendarPrefsSet') return personalCalendarPrefsSet_(request);
    if (action === 'quickLinksSave') return quickLinksSave_(request);
    if (action === 'dutyRotationSave') return saveDutyRotation_(request);
    if (action === 'permissionUpdate') return updateTeacherPermissions_(request);
    if (action === 'passwordChange') return changeTeacherPassword_(request);
    if (action === 'syncTimetableCache') return syncTimetableCacheAsAdmin_(request);
    if (action === 'siteConfigGet') return siteConfigGet_();
    if (action === 'siteConfigUpdate') return siteConfigUpdate_(request);
    if (action === 'sheetRead') return sheetRead_(request);
    if (action === 'sheetReadBatch') return sheetReadBatch_(request);
    if (action === 'login') return loginCheck_(request);
    if (action === 'timetableRead') return timetableRead_(request);
    if (action === 'memberSave') return memberSave_(request);
    if (action === 'memberDelete') return memberDelete_(request);
    if (action === 'rosterUpload') return rosterUploadWeb_(request);
    if (action === 'staffRosterUpload') return staffRosterUploadWeb_(request);
    if (action === 'adminTool') return adminToolWeb_(request);
    requireSecret_(request.secret);

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20 * 1000)) throw new Error('다른 회원 명부 변경 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
    try {
      if (action === 'healthCheck') return json_({ success: true, operation: 'healthCheck' });
      if (action === 'create') return createAccount_(request);
      if (action === 'update') return updateAccount_(request);
      if (action === 'delete') return deleteAccount_(request);
      throw new Error('지원하지 않는 회원 명부 요청입니다.');
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return json_({ success: false, error: errorMessage_(error) });
  }
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function errorMessage_(error) {
  return String(error && error.message ? error.message : error);
}

function requireSecret_(providedSecret) {
  const configuredSecret = PropertiesService.getScriptProperties().getProperty(ROSTER_SECRET_PROPERTY);
  if (!configuredSecret) throw new Error('SHEET_WRITE_SECRET 스크립트 속성이 설정되지 않았습니다.');
  if (String(providedSecret || '') !== configuredSecret) throw new Error('회원 명부 쓰기 인증에 실패했습니다.');
}

/** 비밀번호 셀은 항상 '일반 텍스트' 서식으로 고정한 뒤 문자열 그대로 저장합니다.
 * 서식을 고정하지 않으면 순수 숫자거나 날짜처럼 보이는 비밀번호(예: 0417, 3/4)를
 * 구글 시트가 자동으로 숫자·날짜로 변환해 버려서, 저장한 그대로 로그인할 수 없게 됩니다. */
function setPasswordCell_(range, password) {
  range.setNumberFormat('@STRING@').setValue(String(password == null ? '' : password));
}

function rosterSheet_() {
  const sheet = openSpreadsheet_(configuredSpreadsheetId_()).getSheetByName(ROSTER_SHEET_NAME);
  if (!sheet) throw new Error('교사 아이디 비번 시트를 찾지 못했습니다. 시트 이름을 확인하세요.');
  if (sheet.getLastRow() < 1) throw new Error('교사 아이디 비번 시트에 제목 행이 필요합니다.');
  return sheet;
}

function normalizeHeader_(value) {
  return String(value || '').replace(/\s+/g, '').trim();
}

function columns_(sheet) {
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  const normalized = headers.map(normalizeHeader_);
  const findColumn = function(labels) {
    return normalized.findIndex(function(header) { return labels.indexOf(header) >= 0; });
  };
  const serial = findColumn(['연번', '번호', 'no']);
  const loginId = findColumn(['아이디', '교사아이디']);
  const password = findColumn(['비밀번호', '비번', '패스워드']);
  const realName = findColumn(['교사실명', '실명', '성명', '교사이름']);

  if (loginId < 0 || password < 0 || realName < 0) {
    throw new Error('첫 행에 아이디, 비밀번호, 교사실명 열이 모두 필요합니다.');
  }
  return { serial: serial, loginId: loginId, password: password, realName: realName, width: headers.length };
}

function accounts_(sheet, columns) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, columns.width).getValues();
  return values.map(function(row, index) {
    return {
      rowNumber: index + 2,
      loginId: String(row[columns.loginId] || '').trim(),
      realName: String(row[columns.realName] || '').trim(),
      password: String(row[columns.password] || ''),
      serial: columns.serial < 0 ? '' : row[columns.serial],
    };
  }).filter(function(account) { return account.loginId; });
}

function validateText_(value, label, required) {
  const text = String(value || '').trim();
  if (required && !text) throw new Error(label + '을(를) 입력하세요.');
  if (text.length > 80) throw new Error(label + '은(는) 80자 이하여야 합니다.');
  return text;
}

function validatePassword_(value, required) {
  const password = String(value || '');
  if (required && !password) throw new Error('비밀번호를 입력하세요.');
  if (password && password.length < 8) throw new Error('비밀번호는 8자 이상이어야 합니다.');
  if (password.length > 128) throw new Error('비밀번호는 128자 이하여야 합니다.');
  return password;
}

function nextSerial_(accounts) {
  const numbers = accounts.map(function(account) { return Number(account.serial); }).filter(function(value) { return Number.isFinite(value); });
  return numbers.length ? Math.max.apply(null, numbers) + 1 : accounts.length + 1;
}

function createAccount_(request) {
  const loginId = validateText_(request.loginId, '교사 아이디', true);
  const realName = validateText_(request.realName, '교사 실명', true);
  const password = validatePassword_(request.password, true);
  const sheet = rosterSheet_();
  const columns = columns_(sheet);
  const accounts = accounts_(sheet, columns);
  if (accounts.some(function(account) { return account.loginId === loginId; })) throw new Error('이미 사용 중인 교사 아이디입니다.');

  const row = Array(columns.width).fill('');
  if (columns.serial >= 0) row[columns.serial] = nextSerial_(accounts);
  row[columns.loginId] = loginId;
  row[columns.realName] = realName;
  sheet.appendRow(row);
  setPasswordCell_(sheet.getRange(sheet.getLastRow(), columns.password + 1), password);
  return json_({ success: true, action: 'create', loginId: loginId });
}

function updateAccount_(request) {
  const originalLoginId = validateText_(request.originalLoginId || request.loginId, '기존 교사 아이디', true);
  const loginId = validateText_(request.loginId, '교사 아이디', true);
  const realName = validateText_(request.realName, '교사 실명', true);
  const password = validatePassword_(request.password, false);
  const sheet = rosterSheet_();
  const columns = columns_(sheet);
  const accounts = accounts_(sheet, columns);
  const existing = accounts.find(function(account) { return account.loginId === originalLoginId; });
  if (!existing) throw new Error('수정할 기존 교사 계정을 찾지 못했습니다. 새 행은 추가하지 않았습니다.');
  if (existing.loginId === '마스터') throw new Error('마스터 계정은 이 화면에서 수정할 수 없습니다.');
  if (loginId !== originalLoginId && accounts.some(function(account) { return account.loginId === loginId; })) throw new Error('이미 사용 중인 교사 아이디입니다.');

  sheet.getRange(existing.rowNumber, columns.loginId + 1).setValue(loginId);
  sheet.getRange(existing.rowNumber, columns.realName + 1).setValue(realName);
  if (password) setPasswordCell_(sheet.getRange(existing.rowNumber, columns.password + 1), password);
  return json_({ success: true, action: 'update', loginId: loginId });
}

function deleteAccount_(request) {
  const loginId = validateText_(request.loginId, '교사 아이디', true);
  const sheet = rosterSheet_();
  const columns = columns_(sheet);
  const account = accounts_(sheet, columns).find(function(item) { return item.loginId === loginId; });
  if (!account) throw new Error('삭제할 기존 교사 계정을 찾지 못했습니다.');
  if (account.loginId === '마스터') throw new Error('마스터 계정은 삭제할 수 없습니다.');

  sheet.deleteRow(account.rowNumber);
  return json_({ success: true, action: 'delete', loginId: loginId });
}
/**
 * 기장중학교 컴시간 시간표 자동 동기화
 *
 * 컴시간 원본 -> 구글 시트 '시간표 캐시'
 * 학교코드: 75378
 *
 * 사용 방법
 * 1. 기존 회원 명부 Apps Script 프로젝트에 이 코드를 추가합니다.
 * 2. syncTimetableCache()를 한 번 실행해 권한을 승인합니다.
 * 3. createTimetableTrigger()를 한 번 실행하면 30분마다 자동 갱신됩니다.
 */

const TIMETABLE_SPREADSHEET_ID = '1_qIRbv44zWd9yv4yNzTQ0frXTvILl2-iejzPqhF8i2w';
const TIMETABLE_SHEET_NAME = '시간표 캐시';
const TIMETABLE_SCHOOL_CODE = '75378';
const TIMETABLE_API_PREFIX = '73629_';
const TIMETABLE_API_PATH = 'http://comci.net:4082/36179_T?';
const TIMETABLE_WEEKDAYS = ['월', '화', '수', '목', '금'];

function syncTimetableCacheAsAdmin_(request) {
  const account = accountWithPermissions_(request.adminId || request.loginId, request.adminPassword || request.password);
  if (!account.isMaster) throw new Error('마스터 계정만 시간표 캐시를 갱신할 수 있습니다.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('다른 시간표 갱신 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    return json_(syncTimetableCache());
  } finally {
    lock.releaseLock();
  }
}

function syncTimetableCache() {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const sheet = spreadsheet.getSheetByName(TIMETABLE_SHEET_NAME) || spreadsheet.insertSheet(TIMETABLE_SHEET_NAME);
  const rows = [['교사명', '학년', '반', '요일', '교시', '과목', '기간시작일', '교시시작', '교시종료']];
  const seenPeriods = {};

  // 컴시간의 일자자료에는 현재 공개된 주차 목록이 들어 있습니다.
  // 최대 20개까지 조회하고, 같은 시작일은 중복 제거합니다.
  // 20개 기간을 한꺼번에 요청합니다(예전에는 하나씩 차례로 요청해서 20배 오래 걸렸습니다).
  const periodData = fetchComciganPeriods_(20);
  for (let period = 1; period <= 20; period += 1) {
    const data = periodData[period - 1];
    if (!data) continue;
    const startDate = String(data['시작일'] || '').trim();
    if (!startDate || seenPeriods[startDate]) continue;
    seenPeriods[startDate] = true;
          appendTeacherRows_(rows, data, startDate);
  }

  // 원본 서버가 일시적으로 실패하면 기존 정상 캐시를 보존합니다.
  if (Object.keys(seenPeriods).length === 0 || rows.length <= 1) {
    throw new Error('컴시간 원본에서 기간별 시간표를 하나도 받지 못했습니다. 기존 캐시는 보존했습니다.');
  }

  // 수집이 성공한 경우에만 시간표 캐시를 최신 스냅샷으로 교체합니다.
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.setFrozenRows(1);
  if (rows.length > 1) sheet.getRange(2, 7, rows.length - 1, 1).setNumberFormat('@');
  const syncedAt = new Date();
  const syncedAtText = Utilities.formatDate(syncedAt, Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  // 데이터 표의 열은 건드리지 않고, 오른쪽 K1:L1에 시트 전체 갱신 시각을 한 번만 표시합니다.
  sheet.getRange('K1:L1').setValues([['시간표 캐시 전체 업데이트 시각', syncedAtText]]);
  sheet.getRange('K1').setFontWeight('bold').setBackground('#e6efe7');
  sheet.getRange('L1').setNumberFormat('@');
  PropertiesService.getScriptProperties().setProperty('TIMETABLE_LAST_SYNC', syncedAt.toISOString());
  invalidateSheetCache_([TIMETABLE_SHEET_NAME]);
  return { success: true, periods: Object.keys(seenPeriods).length, rows: rows.length - 1, syncedAt: syncedAt.toISOString(), syncedAtText: syncedAtText };
}

function fetchComciganPeriods_(count) {
  const requests = [];
  for (let period = 1; period <= count; period += 1) {
    const tokenText = TIMETABLE_API_PREFIX + TIMETABLE_SCHOOL_CODE + '_0_' + period;
    requests.push({ url: TIMETABLE_API_PATH + Utilities.base64Encode(tokenText, Utilities.Charset.UTF_8), method: 'get', muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  }
  return UrlFetchApp.fetchAll(requests).map(function(response) {
    if (response.getResponseCode() !== 200) return null;
    const text = response.getContentText('UTF-8');
    const end = text.lastIndexOf('}');
    if (end < 0) return null;
    try { return JSON.parse(text.substring(0, end + 1)); } catch (error) { return null; }
  });
}

// 자동 동기화(30분 트리거)는 평일 07~17시에만 실제로 수집합니다. 메뉴·관리자 버튼으로 실행하면 시간과 관계없이 수집합니다.
function syncTimetableCacheScheduled() {
  const now = new Date();
  const day = Number(Utilities.formatDate(now, 'Asia/Seoul', 'u'));
  const hour = Number(Utilities.formatDate(now, 'Asia/Seoul', 'H'));
  if (day > 5 || hour < 7 || hour > 17) return { success: true, skipped: true };
  return syncTimetableCache();
}

function fetchComciganPeriod_(period) {
  const tokenText = TIMETABLE_API_PREFIX + TIMETABLE_SCHOOL_CODE + '_0_' + period;
  const token = Utilities.base64Encode(tokenText, Utilities.Charset.UTF_8);
  const response = UrlFetchApp.fetch(TIMETABLE_API_PATH + token, {
    method: 'get',
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0' }
  });
  if (response.getResponseCode() !== 200) return null;
  const text = response.getContentText('UTF-8');
  const end = text.lastIndexOf('}');
  if (end < 0) return null;
  try {
    return JSON.parse(text.substring(0, end + 1));
  } catch (error) {
    return null;
  }
}

function appendTeacherRows_(rows, data, startDate) {
  const teachers = data['자료446'] || [];
  const subjects = data['자료492'] || [];
  const teacherTables = data['자료542'] || [];
  const split = Number(data['분리'] || 1000);
  const classTimes = data['일과시간'] || [];

  // 자료542가 컴시간 교사 화면과 동일한 교사별 배열입니다.
  // 각 교사 배열은 [주간 수업 수, 월 배열, 화 배열, 수 배열, 목 배열, 금 배열]이며,
  // 각 요일 배열의 0번 값은 해당 요일의 교시 수, 1번부터 실제 교시 코드입니다.
  for (let teacherIndex = 1; teacherIndex < teacherTables.length; teacherIndex += 1) {
    const maskedName = String(teachers[teacherIndex] || '').trim();
    const teacherTable = teacherTables[teacherIndex];
    if (!maskedName || !Array.isArray(teacherTable)) continue;
    const teacherName = teacherIndex + '-' + maskedName.replace(/^\d+[-.)]?\s*/, '');

    for (let weekday = 1; weekday <= 5; weekday += 1) {
      const dayTable = teacherTable[weekday];
      if (!Array.isArray(dayTable)) continue;
      for (let period = 1; period <= 7; period += 1) {
        const raw = dayTable[period];
        const code = Number(String(raw == null ? 0 : raw).replace(/^>/, ''));
        if (!code) continue;

        // 자료542 코드: 과목번호 * 1000 + 학급코드(예: 21*1000+301 = 21301).
        const classCode = code % split;
        const subjectIndex = Math.floor(code / split);
        const grade = Math.floor(classCode / 100);
        const classNumber = classCode % 100;
        const subject = String(subjects[subjectIndex] || '').trim();
        if (!grade || !classNumber || !subject) continue;

        const startTime = extractClassTime_(classTimes[period - 1]);
        const endTime = addMinutes_(startTime, 45);
        rows.push([
          teacherName,
          grade + '학년',
          classNumber + '반',
          TIMETABLE_WEEKDAYS[weekday - 1],
          period,
          subject,
          startDate,
          startTime,
          endTime
        ]);
      }
    }
  }
}

function extractClassTime_(value) {
  const match = String(value || '').match(/(\d{1,2}:\d{2})/);
  return match ? match[1] : '';
}

function addMinutes_(time, minutes) {
  if (!time) return '';
  const parts = time.split(':').map(Number);
  const date = new Date(2000, 0, 1, parts[0], parts[1] + minutes);
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'HH:mm');
}

function removeTimetableTriggers_() {
  let count = 0;
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (['syncTimetableCache', 'syncTimetableCacheScheduled'].indexOf(trigger.getHandlerFunction()) >= 0) {
      ScriptApp.deleteTrigger(trigger);
      count += 1;
    }
  });
  return count;
}

function hasTimetableTrigger_() {
  return ScriptApp.getProjectTriggers().some(function(trigger) {
    return ['syncTimetableCache', 'syncTimetableCacheScheduled'].indexOf(trigger.getHandlerFunction()) >= 0;
  });
}

function createTimetableTrigger() {
  removeTimetableTriggers_();
  ScriptApp.newTrigger('syncTimetableCacheScheduled').timeBased().everyMinutes(30).create();
  return syncTimetableCache();
}

function testTimetableSync() {
  const result = syncTimetableCache();
  Logger.log(JSON.stringify(result));
}

function getTimetableSyncStatus() {
  return PropertiesService.getScriptProperties().getProperty('TIMETABLE_LAST_SYNC') || '아직 성공한 동기화 기록이 없습니다.';
}

const ACTIVITY_SPREADSHEET_ID = '1_qIRbv44zWd9yv4yNzTQ0frXTvILl2-iejzPqhF8i2w';
const ACTIVITY_SHEET_NAME = '학생 활동 기록';

function appendActivity_(request) {
  const record = request.record || {};
  if (!String(request.loginId || '').trim() || !String(request.password || '')) throw new Error('교사 로그인 확인 정보가 없습니다.');
  const verified = accountWithPermissions_(request.loginId, request.password);
  const account = { id: verified.loginId, name: verified.realName };
  // 로그인 확인과 같은 스프레드시트(사이트 설정의 시트)에 저장합니다.
  const activitySpreadsheet = openSpreadsheet_(configuredSpreadsheetId_());

  let sheet = activitySpreadsheet.getSheetByName(ACTIVITY_SHEET_NAME);
  const header = ['기록일','교사아이디','교사실명','학년','반','번호','활동내용','비고','기록ID'];
  if (!sheet) {
    sheet = activitySpreadsheet.insertSheet(ACTIVITY_SHEET_NAME);
    sheet.appendRow(header);
  } else if (sheet.getLastRow() < 1) {
    sheet.appendRow(header);
  }

  const recordId = String(record.recordId || (new Date().getTime() + '-' + Math.random()));
  const existingIds = sheet.getLastRow() > 1 ? sheet.getRange(2, 9, sheet.getLastRow() - 1, 1).getDisplayValues().flat() : [];
  if (existingIds.indexOf(recordId) >= 0) return json_({ success: true, duplicate: true, recordId: recordId });

  sheet.appendRow([
    String(record.date || ''), account.id, account.name,
    String(record.grade || ''), String(record.cls || ''), String(record.studentNo || ''),
    String(record.content || ''), String(record.memo || ''), recordId
  ]);
  return json_({ success: true, recordId: recordId, teacherName: account.name });
}


/**
 * 2026-08-26 교사별 원본 배열(자료542) 기준 강제 재생성 함수.
 * Apps Script 함수 목록에서 이 이름을 직접 실행하면 새 파서가 적용됐는지 명확히 확인할 수 있습니다.
 */
function rebuildTimetableCacheFromTeacherTable_20260826() {
  const result = syncTimetableCache();
  PropertiesService.getScriptProperties().setProperty('TIMETABLE_PARSER_VERSION', 'teacherTables_자료542_2026-08-26');
  Logger.log('시간표 캐시 재생성 완료: 자료542 교사별 원본 파서 적용 / ' + JSON.stringify(result));
  return result;
}

function verifyUmDongHyunWednesday_20260826() {
  const data = fetchComciganPeriod_(1);
  if (!data) throw new Error('컴시간 원본을 읽지 못했습니다.');
  const teacherTable = (data['자료542'] || [])[24];
  const wednesday = teacherTable && teacherTable[3];
  Logger.log('엄동현(24) 수요일 원본 배열: ' + JSON.stringify(wednesday));
  return wednesday;
}


/**
 * 시간표 동기화 상태를 스프레드시트 탭에 기록합니다.
 * syncTimetableCache()가 비어 보일 때 이 함수를 실행하면 원본 응답과 생성 행 수를 바로 확인할 수 있습니다.
 */
function diagnoseTimetableCache_20260826() {
  const ss = openSpreadsheet_(TIMETABLE_SPREADSHEET_ID);
  const statusSheet = ss.getSheetByName('시간표 동기화 상태') || ss.insertSheet('시간표 동기화 상태');
  statusSheet.clearContents();
  statusSheet.getRange(1, 1, 1, 2).setValues([['항목', '값']]);
  const values = [
    ['실행시각', new Date()],
    ['대상 스프레드시트 ID', TIMETABLE_SPREADSHEET_ID],
    ['학교 코드', TIMETABLE_SCHOOL_CODE],
    ['파서 버전', '자료542 교사별 원본 / 2026-08-26']
  ];
  try {
    const data = fetchComciganPeriod_(1);
    if (!data) throw new Error('컴시간 원본 기간 1을 읽지 못했습니다.');
    const tables = data['자료542'] || [];
    const names = data['자료446'] || [];
    const tempRows = [['교사명', '학년', '반', '요일', '교시', '과목', '기간시작일', '교시시작', '교시종료']];
    appendTeacherRows_(tempRows, data, String(data['시작일'] || '').trim());
    values.push(['컴시간 기간 시작일', String(data['시작일'] || '')]);
    values.push(['원본 교사 수', String(Math.max(0, names.length - 1))]);
    values.push(['교사별 원본 배열 수', String(Math.max(0, tables.length - 1))]);
    values.push(['생성된 시간표 행 수', String(Math.max(0, tempRows.length - 1))]);
    values.push(['엄동현 수요일 원본', JSON.stringify((tables[24] || [])[3] || [])]);
    values.push(['판정', tempRows.length > 1 ? '정상: syncTimetableCache() 실행 시 시간표 캐시가 채워져야 합니다.' : '오류: 원본은 받았지만 시간표 행을 만들지 못했습니다.']);
  } catch (error) {
    values.push(['오류', String(error && error.message ? error.message : error)]);
  }
  statusSheet.getRange(2, 1, values.length, 2).setValues(values);
  statusSheet.autoResizeColumns(1, 2);
  return values;
}

/** 진단 후 즉시 캐시를 강제 생성하는 함수입니다. */
function diagnoseAndSyncTimetableCache_20260826() {
  diagnoseTimetableCache_20260826();
  return syncTimetableCache();
}


/* ---------------- 수업 진도 구글 시트 동기화 ---------------- */
const PROGRESS_SHEET_NAME = '수업 진도';

function appendProgress_(request) {
  const record = request.record || {};
  if (!String(request.loginId || '').trim() || !String(request.password || '')) throw new Error('교사 로그인 확인 정보가 없습니다.');
  const verified = accountWithPermissions_(request.loginId, request.password);
  const account = { loginId: verified.loginId, realName: verified.realName };
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());

  let sheet = spreadsheet.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PROGRESS_SHEET_NAME);
    sheet.appendRow(['기록일', '교사아이디', '교사실명', '학년', '반', '교과', '진도내용', '비고', '기록ID']);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() < 1) {
    sheet.appendRow(['기록일', '교사아이디', '교사실명', '학년', '반', '교과', '진도내용', '비고', '기록ID']);
    sheet.setFrozenRows(1);
  }

  const recordId = String(record.recordId || (new Date().getTime() + '-' + Math.random()));
  const existingIds = sheet.getLastRow() > 1
    ? sheet.getRange(2, 9, sheet.getLastRow() - 1, 1).getDisplayValues().flat()
    : [];
  if (existingIds.indexOf(recordId) >= 0) {
    return json_({ success: true, duplicate: true, recordId: recordId });
  }

  sheet.appendRow([
    String(record.date || ''),
    account.loginId,
    account.realName,
    String(record.grade || ''),
    String(record.cls || ''),
    String(record.subject || ''),
    String(record.content || ''),
    String(record.memo || ''),
    recordId
  ]);
  return json_({ success: true, recordId: recordId, teacherName: account.realName });
}

function createProgressSheet_() {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  let sheet = spreadsheet.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PROGRESS_SHEET_NAME);
    sheet.appendRow(['기록일', '교사아이디', '교사실명', '학년', '반', '교과', '진도내용', '비고', '기록ID']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Apps Script에서 직접 실행하면 수업 진도 시트만 미리 생성합니다. */
function createProgressSheet() {
  const sheet = createProgressSheet_();
  toast_('수업 진도 시트를 준비했습니다: ' + sheet.getName(), '수업 진도', 5);
}

/** Apps Script에서 직접 실행하면 수업 진도 시트의 현재 상태를 로그로 확인합니다. */
function checkProgressSheet() {
  const sheet = createProgressSheet_();
  const result = { sheet: sheet.getName(), rows: Math.max(0, sheet.getLastRow() - 1) };
  Logger.log(JSON.stringify(result));
  return result;
}

/* ---------------- 수업 진도 구글 시트 동기화 끝 ---------------- */


/* ---------------- 조별 반복 주간 당번표 ---------------- */
const WEEKLY_DUTY_ROTATION_SHEET_NAME = '조별 반복 당번표';
const WEEKLY_DUTY_ROTATION_ROWS = [
  ['1학년', '정미영', '박수진', '최미자', '이혜원', '이경현'],
  ['2학년', '김준우', '이하나', '오수부', '손선미', '허은심'],
  ['3학년', '강인혜', '한천우', '유영미', '김예빈', '이미지'],
  ['방송통제', '오수부', '오수부', '김효진', '최우영', '최우영'],
  ['줄서기 지도', '최우영', '최우영', '최우영', '오수부', '오수부'],
  ['1학년', '이윤서', '손영탁', '채봉선', '하인목', '이남희'],
  ['2학년', '임세니', '김효진', '정선윤', '박현아', '김미정'],
  ['3학년', '이아영', '엄동현', '오수부', '남미선', '채시은'],
  ['방송통제', '오수부', '오수부', '김효진', '최우영', '최우영'],
  ['줄서기 지도', '최우영', '최우영', '최우영', '오수부', '오수부']
];

function mondayOf_(date) {
  const result = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const offset = (result.getDay() + 6) % 7;
  result.setDate(result.getDate() - offset);
  result.setHours(0, 0, 0, 0);
  return result;
}

function formatDateKo_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function getWeeklyDutyRotation_(sheet) {
  const base = sheet.getRange('B2').getValue();
  const baseMonday = base instanceof Date ? mondayOf_(base) : mondayOf_(new Date());
  const currentMonday = mondayOf_(new Date());
  const weekDiff = Math.floor((currentMonday.getTime() - baseMonday.getTime()) / (7 * 24 * 60 * 60 * 1000));
  return Math.abs(weekDiff) % 2 === 0 ? 1 : 2;
}

function createWeeklyDutyRotationSheet() {
  const spreadsheet = homeSpreadsheet_();
  let sheet = spreadsheet.getSheetByName(WEEKLY_DUTY_ROTATION_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(WEEKLY_DUTY_ROTATION_SHEET_NAME);
  if (sheet.getLastRow() > 0) {
    updateWeeklyDutyRotationStatus();
    toast_('기존 조별 반복 당번표를 열었습니다. 담당자 이름과 반복 체크는 시트에서 바로 수정할 수 있습니다.', '조별 당번표 관리', 8);
    try { spreadsheet.setActiveSheet(sheet); } catch (e) {}
    return sheet;
  }

  const todayMonday = mondayOf_(new Date());
  sheet.getRange('A1:G1').merge();
  sheet.getRange('A1').setValue('조별 반복 주간 당번표');
  sheet.getRange('A2').setValue('기준 월요일');
  sheet.getRange('B2').setValue(todayMonday).setNumberFormat('yyyy-mm-dd');
  sheet.getRange('D2').setValue('반복 주기');
  sheet.getRange('E2').setValue('2주');
  sheet.getRange('F2').setValue('이번 주 담당 조');
  sheet.getRange('G2').setFormula('=IF(MOD(INT((TODAY()-B2)/7),2)=0,"1조","2조")');

  writeDutyGroup_(sheet, 4, '1조', WEEKLY_DUTY_ROTATION_ROWS.slice(0, 5));
  writeDutyGroup_(sheet, 12, '2조', WEEKLY_DUTY_ROTATION_ROWS.slice(5, 10));

  sheet.getRange('A1:G1').setFontWeight('bold').setFontSize(15).setBackground('#1F4D3A').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  sheet.getRange('A2:G2').setBackground('#F5E8D0').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setColumnWidths(1, 1, 130);
  sheet.setColumnWidths(2, 5, 125);
  sheet.setColumnWidth(7, 95);
  sheet.setFrozenRows(2);
  sheet.getRange('A1:G18').setVerticalAlignment('middle');
  sheet.getRange('A1:G18').setHorizontalAlignment('center');
  updateWeeklyDutyRotationStatus();
  try { spreadsheet.setActiveSheet(sheet); } catch (e) {}
  toast_('1조·2조 반복 당번표를 만들었습니다. ‘반복 확인’ 체크를 이용해 이번 주 담당을 관리하세요.', '조별 당번표 관리', 10);
  invalidateSheetCache_([WEEKLY_DUTY_ROTATION_SHEET_NAME]);
  return sheet;
}

function writeDutyGroup_(sheet, startRow, groupName, rows) {
  sheet.getRange(startRow, 1, 1, 7).merge();
  sheet.getRange(startRow, 1).setValue('[' + groupName + ']');
  sheet.getRange(startRow + 1, 1, 1, 7).setValues([['업무', '월', '화', '수', '목', '금', '반복 확인']]);
  const values = rows.map(function(row) { return row.concat([false]); });
  sheet.getRange(startRow + 2, 1, values.length, 7).setValues(values);
  sheet.getRange(startRow, 1, 1, 7).setBackground(groupName === '1조' ? '#E6F0E9' : '#FDE8DC').setFontWeight('bold').setHorizontalAlignment('left');
  sheet.getRange(startRow + 1, 1, 1, 7).setBackground('#FFF8EB').setFontWeight('bold');
  sheet.getRange(startRow + 2, 7, values.length, 1).insertCheckboxes();
  sheet.getRange(startRow + 1, 1, values.length + 1, 7).setBorder(true, true, true, true, true, true);
}

function updateWeeklyDutyRotationStatus() {
  const spreadsheet = homeSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(WEEKLY_DUTY_ROTATION_SHEET_NAME) || createWeeklyDutyRotationSheet();
  const group = getWeeklyDutyRotation_(sheet);
  const activeGroupRow = group === 1 ? 4 : 12;
  const inactiveGroupRow = group === 1 ? 12 : 4;
  sheet.getRange('G2').setValue(group + '조');
  sheet.getRange(activeGroupRow, 1, 1, 7).setBackground('#C9E66D');
  sheet.getRange(inactiveGroupRow, 1, 1, 7).setBackground(group === 1 ? '#FDE8DC' : '#E6F0E9');
  toast_('이번 주는 ' + group + '조 담당입니다. 해당 조의 ‘반복 확인’ 체크를 관리하세요.', '조별 당번표 관리', 8);
  invalidateSheetCache_([WEEKLY_DUTY_ROTATION_SHEET_NAME]);
  return { group: group, monday: formatDateKo_(mondayOf_(new Date())) };
}

function showWeeklyDutyRotationStatus() {
  const spreadsheet = homeSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(WEEKLY_DUTY_ROTATION_SHEET_NAME) || createWeeklyDutyRotationSheet();
  const result = updateWeeklyDutyRotationStatus();
  SpreadsheetApp.getUi().alert('이번 주 조별 당번', result.monday + ' 주간은 ' + result.group + '조 담당입니다.\n\n당번표 시트에서 담당 교사 이름을 수정하고, 확인한 업무는 마지막 열의 체크박스를 선택하세요.', SpreadsheetApp.getUi().ButtonSet.OK);
  try { spreadsheet.setActiveSheet(sheet); } catch (e) {}
}

/* ---------------- 조별 반복 주간 당번표 끝 ---------------- */


/* ---------------- 교사별 웹 수정 권한·개인 설정 ---------------- */
const PERMISSION_HEADERS = {
  calendar: '학사일정수정',
  notice: '전달사항수정',
  duty: '급식당번수정'
};

function setupTeacherPermissionColumns() {
  const sheet = rosterSheet_();
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0].map(String);
  const permissionSheet = ensureTeacherPermissionSheet_(sheet);
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  toast_('교사 권한 관리 시트를 만들고 계정을 동기화했습니다: ' + permissionSheet.getName(), '교사 권한 관리', 8);
  try { spreadsheet.setActiveSheet(permissionSheet); } catch (e) {}
  return { rosterHeaders: headers, permissionSheet: permissionSheet.getName(), spreadsheetId: configuredSpreadsheetId_() };
}

function ensureTeacherPermissionSheet_(rosterSheet) {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const wantedName = String(TEACHER_PERMISSION_SHEET_NAME).trim();
  let sheet = spreadsheet.getSheetByName(wantedName);
  if (!sheet) sheet = spreadsheet.getSheets().find(function(candidate) { return String(candidate.getName()).trim() === wantedName; });
  if (!sheet) sheet = spreadsheet.insertSheet(wantedName);
  const headers = ['아이디', '교사실명', '학사일정수정', '전달사항수정', '급식당번수정'];
  if (sheet.getLastRow() < 1 || sheet.getLastColumn() < headers.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1F4D3A').setFontColor('#FFFFFF');
  const rosterHeaders = rosterSheet.getRange(1, 1, 1, Math.max(1, rosterSheet.getLastColumn())).getDisplayValues()[0].map(String);
  const normalized = rosterHeaders.map(normalizeHeader_);
  const idCol = normalized.findIndex(function(h) { return h === '아이디' || h === '교사아이디'; });
  const nameCol = normalized.findIndex(function(h) { return h === '교사실명' || h === '실명' || h === '성명' || h === '교사이름'; });
  if (idCol < 0) throw new Error('회원 명부에 아이디 열이 없습니다.');
  const rosterValues = rosterSheet.getDataRange().getDisplayValues();
  const existing = sheet.getLastRow() >= 2 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getDisplayValues() : [];
  const oldById = {};
  existing.forEach(function(row) { if (row[0]) oldById[String(row[0]).trim()] = row; });
  const output = rosterValues.slice(1).filter(function(row) { return String(row[idCol] || '').trim(); }).map(function(row) {
    const id = String(row[idCol] || '').trim();
    const old = oldById[id] || ['', '', '', '', ''];
    return [id, nameCol >= 0 ? String(row[nameCol] || '').trim() : id, old[2] || '', old[3] || '', old[4] || ''];
  });
  if (sheet.getMaxRows() < Math.max(2, output.length + 1)) sheet.insertRowsAfter(sheet.getMaxRows(), output.length + 1 - sheet.getMaxRows());
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).clearContent();
  if (output.length) sheet.getRange(2, 1, output.length, headers.length).setValues(output);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
  invalidateSheetCache_([TEACHER_PERMISSION_SHEET_NAME]);
  return sheet;
}

function normalizePermission_(value) {
  return ['1', 'true', '허용', 'yes', 'y', 'on'].indexOf(String(value || '').trim().toLowerCase()) >= 0;
}

function ensurePermissionColumns_(sheet) {
  if (!sheet) throw new Error('회원 명부 시트를 찾지 못했습니다.');
  if (sheet.getLastRow() < 1) sheet.getRange(1, 1).setValue('연번');
  const lastColumn = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0].map(function(value) { return String(value || '').trim(); });
  const additions = Object.keys(PERMISSION_HEADERS).map(function(key) { return PERMISSION_HEADERS[key]; }).filter(function(label) {
    return headers.map(normalizeHeader_).indexOf(normalizeHeader_(label)) < 0;
  });
  if (additions.length) {
    const startColumn = Math.max(1, sheet.getLastColumn()) + 1;
    sheet.getRange(1, startColumn, 1, additions.length).setValues([additions]);
    sheet.getRange(1, startColumn, 1, additions.length).setFontWeight('bold').setBackground('#E6F0E9');
    sheet.autoResizeColumns(startColumn, additions.length);
  }
  return sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0].map(String);
}

function accountWithPermissions_(loginId, password) {
  assertLoginNotLocked_(loginId);
  const sheet = rosterSheet_();
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0].map(String);
  const normalized = headers.map(normalizeHeader_);
  const idIndex = normalized.findIndex(function(header) { return ['아이디','교사아이디'].indexOf(header) >= 0; });
  const passwordIndex = normalized.findIndex(function(header) { return ['비밀번호','비번','패스워드'].indexOf(header) >= 0; });
  const nameIndex = normalized.findIndex(function(header) { return ['교사실명','실명','성명','교사이름'].indexOf(header) >= 0; });
  const roleIndex = normalized.findIndex(function(header) { return ['권한','역할','role'].indexOf(header) >= 0; });
  const values = sheet.getDataRange().getDisplayValues();
  const rowIndex = values.slice(1).findIndex(function(row) {
    return String(row[idIndex] == null ? '' : row[idIndex]).trim() === String(loginId == null ? '' : loginId).trim() && String(row[passwordIndex] == null ? '' : row[passwordIndex]).trim() === String(password == null ? '' : password).trim();
  });
  // 아이디·비밀번호가 틀리면 여기서 바로 끝냅니다. (예전 코드는 이 확인보다 먼저
  // ensureTeacherPermissionSheet_()를 호출해서 '교사 권한 관리' 시트를 매번 통째로
  // 다시 쓰고 있었습니다. 로그인이 맞든 틀리든, 심지어 로그인 전 화면을 채우는
  // 자동 요청에서도 매번 시트 쓰기가 일어나 로그인이 느려지고, 여러 명이 동시에
  // 접속하면 같은 시트를 동시에 덮어써서 충돌·오류가 나던 원인이었습니다.)
  if (rowIndex < 0) {
    recordLoginFail_(loginId);
    throw new Error('교사 로그인 확인에 실패했습니다.');
  }
  clearLoginFails_(loginId);
  const row = values[rowIndex + 1];
  const role = roleIndex >= 0 ? String(row[roleIndex] || '').trim().toLowerCase() : '';
  const loginName = String(row[idIndex] || '').trim();
  const realName = nameIndex >= 0 ? String(row[nameIndex] || '').trim() : loginName;
  const isMaster = /^(마스터|master|admin|관리자)$/i.test(loginName) || /^(마스터|master|admin|관리자)$/i.test(realName) || ['admin','master','관리자','마스터'].indexOf(role) >= 0;
  const permissions = {};
  const permissionRow = readTeacherPermissionRow_(loginName);
  Object.keys(PERMISSION_HEADERS).forEach(function(key) {
    const col = ['학사일정수정', '전달사항수정', '급식당번수정'].indexOf(PERMISSION_HEADERS[key]) + 2;
    permissions[key] = isMaster || !!(permissionRow && normalizePermission_(permissionRow[col]));
  });
  return { sheet: sheet, headers: headers, rowNumber: rowIndex + 2, loginId: loginName, realName: realName, isMaster: isMaster, permissions: permissions, passwordIndex: passwordIndex };
}

// 읽기 전용 조회입니다. ensureTeacherPermissionSheet_()와 달리 시트를 새로 만들거나
// 내용을 다시 쓰지 않습니다 — 권한 시트 동기화(행 추가·서식)는 관리자가 메뉴에서
// '교사 권한 관리 시트 만들기·동기화'를 직접 실행할 때만 일어나야 합니다.
function readTeacherPermissionRow_(loginName) {
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    const sheet = spreadsheet.getSheetByName(String(TEACHER_PERMISSION_SHEET_NAME).trim());
    if (!sheet || sheet.getLastRow() < 2) return null;
    const width = Math.max(5, sheet.getLastColumn());
    const values = sheet.getRange(1, 1, sheet.getLastRow(), width).getDisplayValues();
    return values.slice(1).find(function(row) { return String(row[0] || '').trim() === loginName; }) || null;
  } catch (e) {
    return null;
  }
}

function requirePermission_(request, permission) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.permissions[permission]) throw new Error('이 기능의 수정 권한이 없습니다. 마스터 관리자에게 권한을 요청하세요.');
  return account;
}

function personalRecords_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  function rowsFor(name, teacherColumn) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 1) return [];
    const values = sheet.getDataRange().getDisplayValues();
    if (!values.length) return [];
    return [values[0]].concat(values.slice(1).filter(function(row) { return String(row[teacherColumn] || '').trim() === account.loginId; }));
  }
  return json_({success:true, progress:rowsFor(PROGRESS_SHEET_NAME,1), activity:rowsFor(ACTIVITY_SHEET_NAME,1), teacherId:account.loginId});
}

function personalRecordDelete_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  const kind = String(request.kind || '');
  const sheetName = kind === 'progress' ? PROGRESS_SHEET_NAME : kind === 'activity' ? ACTIVITY_SHEET_NAME : '';
  if (!sheetName) throw new Error('삭제할 개인 기록 종류가 올바르지 않습니다.');
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) throw new Error('삭제할 기록 시트를 찾지 못했습니다.');
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values[0].map(function(value) { return normalizeHeader_(value); });
  const teacherCol = headers.indexOf('교사아이디');
  const recordCol = headers.indexOf('기록ID');
  if (teacherCol < 0 || recordCol < 0) throw new Error(sheetName + ' 시트의 교사아이디·기록ID 열을 찾지 못했습니다.');
  const recordId = String(request.recordId || '').trim();
  const targetIndex = values.slice(1).findIndex(function(row) { return String(row[teacherCol] || '').trim() === account.loginId && String(row[recordCol] || '').trim() === recordId; });
  if (targetIndex < 0) throw new Error('본인의 삭제할 기록을 찾지 못했습니다.');
  sheet.deleteRow(targetIndex + 2);
  return json_({success:true, kind:kind, recordId:recordId});
}

const CALENDAR_SHEET_NAME = '학사일정';
const PERSONAL_SCHEDULE_SHEET_NAME = '개인 일정';
const QUICK_LINKS_SHEET_NAME = '교사 바로가기 링크';

/**
 * '학사일정' 시트의 2행부터 마지막 행까지를 A열(날짜) 기준 오름차순으로 정렬합니다.
 * Range.sort()는 셀에 실제 날짜값이 들어 있든 'YYYY-MM-DD' 형식의 텍스트든 모두
 * 달력 순서와 같은 순서로 정렬해 줍니다. 빈 날짜 행은 항상 맨 뒤로 밀려납니다.
 */
function sortCalendarSheetByDate_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return; // 제목 행 + 데이터 0~1행이면 정렬할 필요가 없습니다.
  const lastCol = Math.max(4, sheet.getLastColumn());
  sheet.getRange(2, 1, lastRow - 1, lastCol).sort({ column: 1, ascending: true });
}

function dashboardSheet_(spreadsheet, resource) {
  const aliases = resource === 'notice' ? ['담임교사 전달사항', '담임교사 안내사항', '안내사항'] : [CALENDAR_SHEET_NAME];
  const normalizedAliases = aliases.map(function(name) { return normalizeHeader_(name); });
  const sheets = spreadsheet.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (normalizedAliases.indexOf(normalizeHeader_(sheets[i].getName())) >= 0) return sheets[i];
  }
  const canonical = aliases[0];
  const sheet = spreadsheet.insertSheet(canonical);
  const headers = resource === 'notice' ? ['안내시작일', '안내종료일', '개시 학년', '안내사항'] : ['날짜', '요일', '제목', '내용'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  return sheet;
}

function dashboardWrite_(request) {
  const rawResource = String(request.resource || request.sheetName || '').trim().toLowerCase();
  const resource = ['notice', '담임교사 전달사항', '담임교사 안내사항', '안내사항'].indexOf(rawResource) >= 0 ? 'notice' : ['calendar', '학사일정'].indexOf(rawResource) >= 0 ? 'calendar' : rawResource;
  const config = { calendar: { permission: 'calendar' }, notice: { permission: 'notice' } }[resource];
  if (!config) throw new Error('지원하지 않는 수정 항목입니다.');
  requirePermission_(request, config.permission);
  const isCalendar = resource === 'calendar';
  // 전달사항도 학사일정과 마찬가지로 잠금을 걸어서, 여러 교사가 동시에 저장할 때
  // 서로 덮어쓰는 것을 막습니다. (예전에는 학사일정만 잠갔습니다.)
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15 * 1000)) throw new Error('다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    const sheet = dashboardSheet_(spreadsheet, resource);
    const mode = String(request.mode || 'append');
    const row = Array.isArray(request.row) ? request.row.map(function(value) { return String(value == null ? '' : value); }) : [];
    if (mode !== 'delete' && !row.length) throw new Error('저장할 내용이 없습니다.');
    if (mode === 'update') {
      const rowNumber = Number(request.rowNumber);
      if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > sheet.getLastRow()) throw new Error('수정할 기존 행을 찾지 못했습니다.');
      sheet.getRange(rowNumber, 1, 1, Math.max(sheet.getLastColumn(), row.length)).clearContent();
      // 학사일정 A열(날짜)은 항상 '일반 텍스트'로 고정한 뒤 저장합니다. 서식을 고정하지 않으면
      // 구글 시트가 'YYYY-MM-DD' 문자열을 자동으로 진짜 날짜값으로 바꿔버릴 수 있고, 예전에
      // 수기로 입력한 문자열 날짜와 섞이면 자동 정렬(Range.sort)이 날짜순이 아니라 타입별로
      // 먼저 묶여서 정렬될 수 있습니다.
      if (isCalendar) sheet.getRange(rowNumber, 1).setNumberFormat('@STRING@');
      sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    } else if (mode === 'delete') {
      const rowNumber = Number(request.rowNumber);
      if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > sheet.getLastRow()) throw new Error('삭제할 기존 행을 찾지 못했습니다.');
      sheet.deleteRow(rowNumber);
    } else {
      const rowNumber = sheet.getLastRow() + 1;
      if (isCalendar) sheet.getRange(rowNumber, 1).setNumberFormat('@STRING@');
      sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    }
    // 학사일정은 추가·수정·삭제할 때마다 항상 날짜순으로 자동 정렬해서, 시트를 직접 열어봐도
    // 항상 날짜순으로 보이게 합니다. 정렬하면 행 번호가 바뀔 수 있으므로, 화면(브라우저)이
    // 옛 행 번호로 다음 수정을 잘못 보내지 않도록 정렬 직후의 전체 데이터를 함께 돌려줍니다.
    invalidateSheetCache_([sheet.getName()]);
    if (isCalendar) {
      sortCalendarSheetByDate_(sheet);
      return json_({ success: true, resource: resource, mode: mode, rows: readSheetRowsRaw_(spreadsheet, CALENDAR_SHEET_NAME) });
    }
    return json_({ success: true, resource: resource, mode: mode });
  } finally {
    if (lock) lock.releaseLock();
  }
}

/* ---------------- 개인 일정(교사 누구나 추가 가능한 개인 메모형 일정) ---------------- */
function personalScheduleSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(PERSONAL_SCHEDULE_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PERSONAL_SCHEDULE_SHEET_NAME);
    sheet.getRange(1, 1, 1, 6).setValues([['날짜', '작성자아이디', '작성자이름', '제목', '내용', '기록ID']]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function sortPersonalScheduleSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const lastCol = Math.max(6, sheet.getLastColumn());
  sheet.getRange(2, 1, lastRow - 1, lastCol).sort({ column: 1, ascending: true });
}

function personalScheduleWrite_(request) {
  // 개인 일정은 학사일정과 달리 '학사일정수정' 권한이 없어도 로그인한 교사라면 누구나 추가할 수 있습니다.
  const account = accountWithPermissions_(request.loginId, request.password);
  const mode = String(request.mode || 'append');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15 * 1000)) throw new Error('다른 개인 일정 저장 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    const sheet = personalScheduleSheet_(spreadsheet);
    if (mode === 'delete') {
      const rowNumber = Number(request.rowNumber);
      if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > sheet.getLastRow()) throw new Error('삭제할 개인 일정을 찾지 못했습니다.');
      const owner = String(sheet.getRange(rowNumber, 2).getValue() || '').trim();
      if (owner !== account.loginId && !account.isMaster) throw new Error('본인이 등록한 개인 일정만 삭제할 수 있습니다.');
      sheet.deleteRow(rowNumber);
    } else if (mode === 'update') {
      const rowNumber = Number(request.rowNumber);
      if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > sheet.getLastRow()) throw new Error('수정할 개인 일정을 찾지 못했습니다.');
      const owner = String(sheet.getRange(rowNumber, 2).getValue() || '').trim();
      if (owner !== account.loginId && !account.isMaster) throw new Error('본인이 등록한 개인 일정만 수정할 수 있습니다.');
      const input = request.row || {};
      if (!String(input.date || '').trim()) throw new Error('날짜를 입력하세요.');
      if (!String(input.title || '').trim() && !String(input.detail || '').trim()) throw new Error('제목이나 내용을 입력하세요.');
      const recordId = String(sheet.getRange(rowNumber, 6).getValue() || '') || String(new Date().getTime() + '-' + Math.random());
      const ownerName = String(sheet.getRange(rowNumber, 3).getValue() || account.realName);
      sheet.getRange(rowNumber, 1).setNumberFormat('@STRING@'); // 학사일정과 같은 이유로 날짜 칸을 텍스트로 고정합니다.
      sheet.getRange(rowNumber, 1, 1, 6).setValues([[String(input.date || ''), owner, ownerName, String(input.title || ''), String(input.detail || ''), recordId]]);
    } else {
      const input = request.row || {};
      if (!String(input.date || '').trim()) throw new Error('날짜를 입력하세요.');
      if (!String(input.title || '').trim() && !String(input.detail || '').trim()) throw new Error('제목이나 내용을 입력하세요.');
      const recordId = String(new Date().getTime() + '-' + Math.random());
      const rowNumber = sheet.getLastRow() + 1;
      sheet.getRange(rowNumber, 1).setNumberFormat('@STRING@');
      sheet.getRange(rowNumber, 1, 1, 6).setValues([[String(input.date || ''), account.loginId, account.realName, String(input.title || ''), String(input.detail || ''), recordId]]);
    }
    sortPersonalScheduleSheet_(sheet);
    invalidateSheetCache_([PERSONAL_SCHEDULE_SHEET_NAME]);
    return json_({ success: true, mode: mode, rows: visiblePersonalScheduleRows_(spreadsheet, readSheetRowsRaw_(spreadsheet, PERSONAL_SCHEDULE_SHEET_NAME), account) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- 개인 달력 설정(대시보드 달력 공개 여부, 교사별 1행) ---------------- */
const PERSONAL_CALENDAR_PREFS_SHEET_NAME = '개인 달력 설정';

function personalCalendarPrefsSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(PERSONAL_CALENDAR_PREFS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PERSONAL_CALENDAR_PREFS_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([['아이디', '대시보드공개']]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// 이 값은 누구나 읽을 수 있어야(sheetRead/sheetReadBatch) 대시보드 달력이 "공개로 설정한
// 교사가 누구인지"를 로그인 전에도 판단할 수 있습니다. 비밀번호 등 민감한 값이 아니라
// 단순히 "이 아이디는 대시보드에 자기 개인 일정을 보여주기로 했다"는 켜짐/꺼짐 표시라서
// SENSITIVE_READ_SHEETS에 넣지 않았습니다.
function personalCalendarPrefsSet_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  const showOnDashboard = !!request.showOnDashboard;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15 * 1000)) throw new Error('다른 설정 저장 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    const sheet = personalCalendarPrefsSheet_(spreadsheet);
    const lastRow = sheet.getLastRow();
    const values = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues() : [];
    const existingIndex = values.findIndex(function(row) { return String(row[0] || '').trim() === account.loginId; });
    const rowNumber = existingIndex >= 0 ? existingIndex + 2 : sheet.getLastRow() + 1;
    sheet.getRange(rowNumber, 1, 1, 2).setValues([[account.loginId, showOnDashboard ? 'Y' : '']]);
    invalidateSheetCache_([PERSONAL_CALENDAR_PREFS_SHEET_NAME]);
    return json_({ success: true, showOnDashboard: showOnDashboard });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- 교사 바로가기 링크(사이트 바로가기 배너) ---------------- */
function quickLinksSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(QUICK_LINKS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(QUICK_LINKS_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([['이름', '주소']]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function quickLinksSave_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.isMaster) throw new Error('바로가기 사이트는 마스터 관리자만 추가·삭제할 수 있습니다.');
  const links = Array.isArray(request.links) ? request.links : [];
  const cleaned = links.map(function(link) {
    const name = String((link && link.name) || '').trim();
    const url = String((link && link.url) || '').trim();
    return [name, url];
  }).filter(function(row) { return row[0] && /^https?:\/\//i.test(row[1]); });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15 * 1000)) throw new Error('다른 바로가기 저장 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    const sheet = quickLinksSheet_(spreadsheet);
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(2, sheet.getLastColumn())).clearContent();
    if (cleaned.length) sheet.getRange(2, 1, cleaned.length, 2).setValues(cleaned);
    invalidateSheetCache_([QUICK_LINKS_SHEET_NAME]);
    return json_({ success: true, links: cleaned.map(function(row) { return { name: row[0], url: row[1] }; }) });
  } finally {
    lock.releaseLock();
  }
}

function saveDutyRotation_(request) {
  const account = requirePermission_(request, 'duty');
  const group = Number(request.group);
  const rows = Array.isArray(request.rows) ? request.rows : [];
  if ([1, 2].indexOf(group) < 0 || !rows.length) throw new Error('저장할 조별 당번표 내용이 없습니다.');
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  const sheet = spreadsheet.getSheetByName(WEEKLY_DUTY_ROTATION_SHEET_NAME);
  if (!sheet) throw new Error('조별 반복 당번표 시트를 먼저 만들어야 합니다. 시트 상단 ‘조별 당번표 관리’ 메뉴를 사용하세요.');
  const firstColumn = sheet.getRange(1, 1, Math.max(1, sheet.getLastRow()), 1).getDisplayValues().flat();
  const groupIndex = firstColumn.findIndex(function(value) { return String(value).replace(/[\[\]\s]/g, '') === String(group) + '조'; });
  if (groupIndex < 0) throw new Error(group + '조 표를 찾지 못했습니다.');
  const startRow = groupIndex + 3;
  const output = rows.slice(0, 5).map(function(row) {
    const task = String(row.task || '').trim();
    const days = Array.isArray(row.days) ? row.days.slice(0, 5).map(function(value) { return String(value || '').trim(); }) : [];
    if (!task) throw new Error('업무 이름을 입력하세요.');
    while (days.length < 5) days.push('');
    return [task].concat(days);
  });
  sheet.getRange(startRow, 1, output.length, 6).setValues(output);
  invalidateSheetCache_([WEEKLY_DUTY_ROTATION_SHEET_NAME]);
  return json_({ success: true, group: group, editor: account.realName });
}

function updateTeacherPermissions_(request) {
  const master = accountWithPermissions_(request.loginId, request.password);
  if (!master.isMaster) throw new Error('마스터 관리자만 교사별 수정 권한을 설정할 수 있습니다.');
  const targetId = String(request.targetId || '').trim();
  if (!targetId) throw new Error('권한을 설정할 교사를 선택하세요.');
  const permissionSheet = ensureTeacherPermissionSheet_(rosterSheet_());
  let values = permissionSheet.getDataRange().getDisplayValues();
  let targetIndex = values.slice(1).findIndex(function(row) { return String(row[0] || '').trim() === targetId; });
  if (targetIndex < 0) {
    ensureTeacherPermissionSheet_(rosterSheet_());
    values = permissionSheet.getDataRange().getDisplayValues();
    targetIndex = values.slice(1).findIndex(function(row) { return String(row[0] || '').trim() === targetId; });
  }
  if (targetIndex < 0) throw new Error('선택한 교사 계정을 교사 권한 관리 시트에서 찾지 못했습니다.');
  const permissions = request.permissions || {};
  Object.keys(PERMISSION_HEADERS).forEach(function(key) {
    const permissionColumn = ['학사일정수정', '전달사항수정', '급식당번수정'].indexOf(PERMISSION_HEADERS[key]) + 3;
    permissionSheet.getRange(targetIndex + 2, permissionColumn).setValue(permissions[key] ? '허용' : '');
  });
  invalidateSheetCache_([TEACHER_PERMISSION_SHEET_NAME]);
  return json_({ success: true, targetId: targetId, sheet: TEACHER_PERMISSION_SHEET_NAME });
}

function changeTeacherPassword_(request) {
  const account = accountWithPermissions_(request.loginId, request.currentPassword);
  const nextPassword = String(request.newPassword || '');
  if (nextPassword.length < 8) throw new Error('새 비밀번호는 8자 이상으로 입력하세요.');
  setPasswordCell_(account.sheet.getRange(account.rowNumber, account.passwordIndex + 1), nextPassword);
  invalidateSheetCache_([ROSTER_SHEET_NAME]);
  return json_({ success: true });
}

/* ---------------- 회원 명부 관리(마스터 전용, 웹 화면의 '회원 명부 관리' 탭) ---------------- */
// 요청 형식: { action:'memberSave', loginId, password(마스터 본인), originalId(수정 시 기존 아이디, 추가 시 빈 값), id, name, newPassword }
function memberSave_(request) {
  const master = accountWithPermissions_(request.loginId, request.password);
  if (!master.isMaster) throw new Error('회원 명부는 마스터 관리자만 변경할 수 있습니다.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('다른 회원 명부 변경 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const originalId = String(request.originalId || '').trim();
    const payload = { loginId: request.id, realName: request.name, password: request.newPassword };
    if (originalId) {
      payload.originalLoginId = originalId;
      return updateAccount_(payload);
    }
    return createAccount_(payload);
  } finally {
    invalidateSheetCache_([ROSTER_SHEET_NAME, TEACHER_PERMISSION_SHEET_NAME]);
    lock.releaseLock();
  }
}

function memberDelete_(request) {
  const master = accountWithPermissions_(request.loginId, request.password);
  if (!master.isMaster) throw new Error('회원 명부는 마스터 관리자만 변경할 수 있습니다.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('다른 회원 명부 변경 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    return deleteAccount_({ loginId: request.id });
  } finally {
    invalidateSheetCache_([ROSTER_SHEET_NAME, TEACHER_PERMISSION_SHEET_NAME]);
    lock.releaseLock();
  }
}

/* ---------------- 교사별 웹 수정 권한·개인 설정 끝 ---------------- */


/* ---------------- 엑셀 명렬표 업로드·학년별/전체 명렬표 갱신 ---------------- */
const ROSTER_GRADE_SHEET_PREFIX = '학년 명렬표';
const ROSTER_ALL_SHEET_NAME = '전체 명렬표';

function normalizeRosterText_(value) {
  return String(value == null ? '' : value).replace(/\u00a0/g, ' ').trim();
}

function rosterGradeSheetName_(grade) {
  return String(grade) + '학년 명렬표';
}

function menuUploadRosterExcel_() {
  const html = HtmlService.createHtmlOutput(
    '<!doctype html><html><head><meta charset="UTF-8"><style>' +
    'body{font-family:Arial,sans-serif;padding:18px;color:#26352d}h3{margin:0 0 10px}p{font-size:13px;line-height:1.5}.row{margin:14px 0}.drop-zone{border:2px dashed #6d9b7d;border-radius:10px;background:#f3f8f1;padding:24px 12px;text-align:center;color:#386047;cursor:pointer}.drop-zone.over{background:#e1f1e1;border-color:#285b43}.drop-zone input{display:block;margin:12px auto 0}button{background:#285b43;color:#fff;border:0;border-radius:6px;padding:9px 14px;cursor:pointer}button:disabled{opacity:.55;cursor:wait}#status{margin-top:12px;font-size:13px;white-space:pre-wrap}' +
    '</style></head><body><h3>📋 학년별 명렬표 엑셀 업로드</h3>' +
    '<p>엑셀의 <b>학년·반·번호·성명</b> 열을 읽어 학년별로 자동 적용합니다.<br>파일 이름은 상관없습니다.</p>' +
    '<div class="row"><div id="dropZone" class="drop-zone">엑셀 파일을 여기에 끌어다 놓거나<br><input id="file" type="file" accept=".xlsx" /></div></div>' +
    '<button id="btn" onclick="upload()">업로드하고 명렬표 갱신</button><div id="status"></div>' +
    '<script>var selectedFile=null;function showFile(f){if(!f)return;selectedFile=f;document.getElementById("dropZone").firstChild.textContent="선택됨: "+f.name;document.getElementById("status").textContent="업로드할 파일이 선택되었습니다.";}function upload(){var f=selectedFile||document.getElementById("file").files[0],b=document.getElementById("btn"),s=document.getElementById("status");if(!f){s.textContent="엑셀 파일을 선택하거나 끌어다 놓으세요.";return;}b.disabled=true;s.textContent="업로드·변환 중입니다...";var r=new FileReader();r.onload=function(){var base64=String(r.result).split(",")[1]||"";google.script.run.withSuccessHandler(function(x){s.textContent=(x&&x.message)||"완료되었습니다.";b.disabled=false;selectedFile=null;document.getElementById("file").value="";document.getElementById("dropZone").firstChild.textContent="엑셀 파일을 여기에 끌어다 놓거나";alert("업로드 완료되었습니다.\\n\\n"+((x&&x.message)||"명렬표와 전체 명렬표가 갱신되었습니다.")+"\\n\\n다른 파일을 선택해 계속 업로드할 수 있습니다.");}).withFailureHandler(function(e){s.textContent="실패: "+(e&&e.message||e);b.disabled=false;}).uploadRosterExcelBase64(f.name,base64);};r.onerror=function(){s.textContent="파일을 읽지 못했습니다.";b.disabled=false;};r.readAsDataURL(f);}var dz=document.getElementById("dropZone"),fi=document.getElementById("file");fi.addEventListener("change",function(){showFile(this.files[0]);});["dragenter","dragover"].forEach(function(ev){dz.addEventListener(ev,function(e){e.preventDefault();dz.classList.add("over");});});["dragleave","drop"].forEach(function(ev){dz.addEventListener(ev,function(e){e.preventDefault();dz.classList.remove("over");});});dz.addEventListener("drop",function(e){showFile(e.dataTransfer.files[0]);});</script></body></html>'
  ).setWidth(430).setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, '📋 명렬표 엑셀 업로드');
}

function uploadRosterExcelBase64(fileName, base64) {
  // 스프레드시트 메뉴에서 올릴 때도 파일 이름과 관계없이 엑셀 내용의 학년·반·번호 열을 읽어 학년별로 나눕니다.
  if (!base64) throw new Error('엑셀 파일 데이터가 비어 있습니다.');
  const rows = parseRosterXlsxRows_(Utilities.base64Decode(base64));
  const parsed = extractRosterStudents_(rows, fileName);
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  Object.keys(parsed.byGrade).forEach(function(grade) {
    const list = parsed.byGrade[grade];
    writeRosterRows_(ensureRosterGradeSheet_(spreadsheet, Number(grade)), [['학년', '반', '번호', '성명', '비고']].concat(list.map(function(r) { return [r[0], r[1], r[2], r[3], '']; })), Number(grade));
  });
  const allResult = rebuildAllRosterSheet_();
  const detail = parsed.summary.grades.map(function(g) { return g.grade + '학년 ' + g.classes.length + '개 반 ' + g.count + '명'; }).join(', ');
  return { success: true, totalRows: allResult.rows, message: detail + ' 명렬을 적용하고 전체 명렬표까지 갱신했습니다.' + (parsed.summary.skipped ? ' (빈 칸이 있는 ' + parsed.summary.skipped + '줄 제외)' : '') };
}

function ensureRosterGradeSheet_(spreadsheet, grade) {
  const name = rosterGradeSheetName_(grade);
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  return sheet;
}

function writeRosterRows_(sheet, rawRows, grade) {
  const rows = rawRows.map(function(row, rowIndex) {
    let values = row.slice(0, 5).map(normalizeRosterText_);
    if (rowIndex === 0 && /학년/.test(values.join('|'))) return values;
    while (values.length < 5) values.push('');
    if (!values[0]) values[0] = String(grade);
    return values;
  });
  if (!rows.length || !/학년/.test(rows[0].join('|'))) rows.unshift(['학년', '반', '번호', '성명', '비고']);
  const width = Math.max(5, rows.reduce(function(max, row) { return Math.max(max, row.length); }, 0));
  const normalized = rows.map(function(row) { const copy = row.slice(); while (copy.length < width) copy.push(''); return copy; });
  sheet.clearContents();
  sheet.getRange(1, 1, normalized.length, width).setValues(normalized);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#e6efe7');
  sheet.autoResizeColumns(1, width);
}

function rebuildAllRosterSheet_() {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  let allSheet = spreadsheet.getSheetByName(ROSTER_ALL_SHEET_NAME);
  if (!allSheet) allSheet = spreadsheet.insertSheet(ROSTER_ALL_SHEET_NAME);
  const output = [['학년', '반', '번호', '성명', '비고']];
  [1, 2, 3].forEach(function(grade) {
    const sheet = spreadsheet.getSheetByName(rosterGradeSheetName_(grade));
    if (!sheet || sheet.getLastRow() < 2) return;
    const values = sheet.getRange(1, 1, sheet.getLastRow(), Math.max(5, sheet.getLastColumn())).getDisplayValues();
    values.slice(1).forEach(function(row) {
      const item = row.slice(0, 5);
      while (item.length < 5) item.push('');
      if (!item.some(function(v) { return normalizeRosterText_(v); })) return;
      item[0] = normalizeRosterText_(item[0]) || String(grade);
      output.push(item);
    });
  });
  allSheet.clearContents();
  allSheet.getRange(1, 1, output.length, 5).setValues(output);
  allSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#e6efe7');
  allSheet.autoResizeColumns(1, 5);
  invalidateSheetCache_([ROSTER_ALL_SHEET_NAME, rosterGradeSheetName_(1), rosterGradeSheetName_(2), rosterGradeSheetName_(3)]);
  return { rows: Math.max(0, output.length - 1), sheet: ROSTER_ALL_SHEET_NAME };
}

function parseRosterXlsxRows_(bytes) {
  const blobs = Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'roster.xlsx'));
  const files = {};
  blobs.forEach(function(blob) { files[blob.getName()] = blob; });
  const sheetName = Object.keys(files).find(function(name) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(name); });
  if (!sheetName) throw new Error('엑셀 첫 번째 시트를 찾지 못했습니다. .xlsx 파일인지 확인하세요.');
  const shared = files['xl/sharedStrings.xml'] ? parseSharedStrings_(files['xl/sharedStrings.xml'].getDataAsString()) : [];
  const document = XmlService.parse(files[sheetName].getDataAsString());
  const root = document.getRootElement();
  const ns = root.getNamespace();
  const sheetData = root.getChild('sheetData', ns);
  if (!sheetData) return [];
  const output = [];
  sheetData.getChildren('row', ns).forEach(function(rowElement) {
    const row = [];
    rowElement.getChildren('c', ns).forEach(function(cell) {
      const ref = cell.getAttribute('r');
      const col = ref ? excelColumnIndex_(ref.getValue()) : row.length;
      let value = '';
      const type = cell.getAttribute('t');
      if (type && type.getValue() === 'inlineStr') {
        const is = cell.getChild('is', ns);
        value = is ? inlineStringValue_(is, ns) : '';
      } else {
        const v = cell.getChild('v', ns);
        value = v ? v.getText() : '';
        if (type && type.getValue() === 's' && value !== '') value = shared[Number(value)] || '';
      }
      row[col] = value;
    });
    while (row.length && row[row.length - 1] == null) row.pop();
    output.push(row.map(function(v) { return v == null ? '' : v; }));
  });
  return output;
}

function parseSharedStrings_(xmlText) {
  const document = XmlService.parse(xmlText);
  const root = document.getRootElement();
  const ns = root.getNamespace();
  return root.getChildren('si', ns).map(function(si) { return inlineStringValue_(si, ns); });
}

function inlineStringValue_(element, ns) {
  return element.getDescendants().filter(function(node) { return node.getType && node.getType() === XmlService.ContentTypes.ELEMENT && node.asElement().getName() === 't'; }).map(function(node) { return node.asElement().getText(); }).join('');
}

function excelColumnIndex_(cellRef) {
  const letters = String(cellRef).match(/^[A-Z]+/i);
  if (!letters) return 0;
  return letters[0].toUpperCase().split('').reduce(function(total, ch) { return total * 26 + ch.charCodeAt(0) - 64; }, 0) - 1;
}

/* ---------------- 명렬표 메뉴 아이콘 ---------------- */
(function addRosterMenuToOnOpenSource_() {})();

/**
 * [한 번만 실행] 수업 진도·학생 활동 기록 시트를 숨기고, 스크립트 소유자 외에는 편집하지 못하게 보호합니다.
 * 앱스크립트 편집기에서 함수 목록의 'hidePrivateRecordSheets'를 선택하고 ▶실행을 누르세요.
 * (스프레드시트 파일 자체를 다른 선생님과 공유하지 않는 것이 가장 중요합니다.)
 */
function hidePrivateRecordSheets() {
  const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
  PRIVATE_RECORD_SHEETS.forEach(function(name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const protection = sheet.protect().setDescription(name + ' - 교사 개인 기록(앱에서 본인 기록만 조회)');
    // 소유자는 항상 편집자로 남으므로, 나머지 편집자만 제거합니다. (Session 사용 안 함 → 추가 권한 승인 불필요)
    protection.removeEditors(protection.getEditors());
    if (protection.canDomainEdit()) protection.setDomainEdit(false);
    sheet.hideSheet();
  });
}

/* ---------------- 웹 화면에서 명렬표 엑셀 올리기 (마스터 전용) ---------------- */
// 요청 형식: { action:'rosterUpload', loginId, password, fileName, base64, dryRun }
//  - dryRun:true 이면 시트는 바꾸지 않고 읽은 결과(학년·반별 인원)만 돌려줍니다.
//  - 엑셀 첫 시트에서 '학년·반·번호·성명(이름)' 열을 찾아 읽습니다. 그 밖의 열(비고 등)은 저장하지 않습니다.
//  - 파일에 들어 있는 학년만 통째로 바꾸고, 다른 학년 명렬은 그대로 둡니다.
function rosterUploadWeb_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.isMaster) throw new Error('명렬표 업로드는 마스터 계정만 할 수 있습니다.');
  const base64 = String(request.base64 || '');
  if (!base64) throw new Error('엑셀 파일 데이터가 비어 있습니다.');
  if (base64.length > 10 * 1024 * 1024) throw new Error('파일이 너무 큽니다. (7MB 이하)');
  let rows;
  try { rows = parseRosterXlsxRows_(Utilities.base64Decode(base64)); }
  catch (e) { throw new Error('엑셀(.xlsx) 파일을 읽지 못했습니다. 다른 이름으로 저장 → Excel 통합 문서(.xlsx)로 저장한 뒤 다시 올려 주세요.'); }
  const parsed = extractRosterStudents_(rows, request.fileName);
  if (request.dryRun) return json_({ success: true, dryRun: true, summary: parsed.summary });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('다른 명렬표 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const spreadsheet = openSpreadsheet_(configuredSpreadsheetId_());
    Object.keys(parsed.byGrade).forEach(function(grade) {
      const list = parsed.byGrade[grade];
      const sheet = ensureRosterGradeSheet_(spreadsheet, Number(grade));
      writeRosterRows_(sheet, [['학년', '반', '번호', '성명', '비고']].concat(list.map(function(r) { return [r[0], r[1], r[2], r[3], '']; })), Number(grade));
    });
    const all = rebuildAllRosterSheet_();
    return json_({ success: true, summary: parsed.summary, totalRows: all.rows, message: '명렬표를 적용했습니다. (' + parsed.summary.total + '명)' });
  } finally {
    lock.releaseLock();
  }
}

function extractRosterStudents_(rows, fileName) {
  const norm = function(v) { return normalizeRosterText_(v).replace(/\s+/g, ''); };
  const digits = function(v) { const m = normalizeRosterText_(v).match(/\d+/); return m ? String(Number(m[0])) : ''; };
  let headerRow = -1, col = {};
  for (let i = 0; i < Math.min(rows.length, 15) && headerRow < 0; i++) {
    const h = (rows[i] || []).map(norm);
    const find = function(names) { return h.findIndex(function(x) { return names.indexOf(x) >= 0; }); };
    const c = { grade: find(['학년']), cls: find(['반', '학반']), no: find(['번호', '번']), name: find(['성명', '이름', '학생명', '학생이름']), id: find(['학번']) };
    if (c.name >= 0 && ((c.cls >= 0 && c.no >= 0) || c.id >= 0)) { headerRow = i; col = c; }
  }
  if (headerRow < 0) throw new Error("엑셀 첫 줄에서 '학년·반·번호·성명' 제목을 찾지 못했습니다.");
  const fileGrade = (normalizeRosterText_(fileName).match(/([123])\s*학년/) || [])[1] || '';
  const byGrade = {}, seen = {};
  let skipped = 0, duplicated = 0;
  rows.slice(headerRow + 1).forEach(function(row) {
    let g = col.grade >= 0 ? digits(row[col.grade]) : '';
    let c = col.cls >= 0 ? digits(row[col.cls]) : '';
    let n = col.no >= 0 ? digits(row[col.no]) : '';
    const name = normalizeRosterText_(row[col.name]);
    if ((!c || !n) && col.id >= 0) {
      const id = normalizeRosterText_(row[col.id]).replace(/\D/g, '');
      if (id.length === 5) { g = g || id[0]; c = String(Number(id.slice(1, 3))); n = String(Number(id.slice(3))); }
    }
    if (!g) g = fileGrade;
    if (!name && !c && !n) return;
    if (!/^[123]$/.test(g) || !c || !n || !name) { skipped++; return; }
    const key = g + '-' + c + '-' + n;
    if (seen[key]) duplicated++;
    seen[key] = true;
    (byGrade[g] = byGrade[g] || []).push([g, c, n, name]);
  });
  const grades = Object.keys(byGrade).sort();
  if (!grades.length) throw new Error('엑셀에서 학생을 찾지 못했습니다. 학년 열이 없으면 파일 이름에 "3학년"처럼 학년을 넣어 주세요.');
  const summary = { total: 0, skipped: skipped, duplicated: duplicated, grades: [] };
  grades.forEach(function(g) {
    const list = byGrade[g];
    list.sort(function(a, b) { return Number(a[1]) - Number(b[1]) || Number(a[2]) - Number(b[2]); });
    const classes = {};
    let boys = 0, girls = 0;
    list.forEach(function(r) { classes[r[1]] = (classes[r[1]] || 0) + 1; if (Number(r[2]) < 20) boys++; else girls++; });
    summary.total += list.length;
    summary.grades.push({ grade: g, count: list.length, boys: boys, girls: girls, classes: Object.keys(classes).sort(function(a, b) { return Number(a) - Number(b); }).map(function(k) { return { cls: k, count: classes[k] }; }) });
  });
  return { byGrade: byGrade, summary: summary };
}


/* ---------------- 교직원 명렬 한글(.hwp/.hwpx) 업로드 ---------------- */
// 한글 파일은 서버(Apps Script)에서 압축을 풀 수 없어서, 브라우저에서 표를 읽고 [성명, 담당, 비고]만 서버로 보냅니다.
// 표 첫 줄의 '성명(이름)'·'담당(업무·교과·직위 등)'·'비고' 제목으로 열을 찾으므로 파일 이름과 관계없이 인식합니다.
// 표가 좌우 두 단(예: 교원 | 직원)으로 나뉘어 있어도 단마다 읽어 왼쪽 단 → 오른쪽 단 순서로 정리합니다.
const STAFF_ROSTER_SHEET_NAME = '교직원 명렬';
const STAFF_ROSTER_HEADER = ['순번', '성명', '담당', '비고'];

function staffRosterSheet_(spreadsheet) {
  const ss = spreadsheet || openSpreadsheet_(configuredSpreadsheetId_());
  let sheet = ss.getSheetByName(STAFF_ROSTER_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STAFF_ROSTER_SHEET_NAME);
    sheet.getRange(1, 1, 1, STAFF_ROSTER_HEADER.length).setValues([STAFF_ROSTER_HEADER]).setFontWeight('bold').setBackground('#e6efe7');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function normalizeStaffRows_(rows) {
  if (!Array.isArray(rows)) throw new Error('교직원 명렬 자료 형식이 올바르지 않습니다.');
  if (rows.length > 500) throw new Error('교직원은 500명까지 올릴 수 있습니다.');
  const clean = function(v, max) { return normalizeRosterText_(v).replace(/\s+/g, ' ').slice(0, max); };
  const out = [];
  rows.forEach(function(row) {
    if (!Array.isArray(row)) return;
    let name = clean(row[0], 40);
    if (/^[가-힣 ]+$/.test(name)) name = name.replace(/ /g, '');
    const role = clean(row[1], 100), note = clean(row[2], 100);
    if (!name) return;
    out.push([out.length + 1, name, role, note]);
  });
  if (!out.length) throw new Error('적용할 교직원이 없습니다.');
  return out;
}

function writeStaffRoster_(rows) {
  const list = normalizeStaffRows_(rows);
  const sheet = staffRosterSheet_();
  sheet.clearContents();
  const values = [STAFF_ROSTER_HEADER].concat(list);
  sheet.getRange(1, 1, values.length, STAFF_ROSTER_HEADER.length).setNumberFormat('@STRING@').setValues(values.map(function(r) { return r.map(String); }));
  sheet.getRange(1, 1, 1, STAFF_ROSTER_HEADER.length).setFontWeight('bold').setBackground('#e6efe7');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, STAFF_ROSTER_HEADER.length);
  invalidateSheetCache_([STAFF_ROSTER_SHEET_NAME]);
  return { count: list.length, sheet: STAFF_ROSTER_SHEET_NAME };
}

/** 스프레드시트 메뉴 대화상자에서 호출합니다. */
function uploadStaffRosterRows(rows) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('다른 명렬표 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    const r = writeStaffRoster_(rows);
    return { success: true, count: r.count, message: "'" + r.sheet + "' 시트에 " + r.count + '명을 정리했습니다.' };
  } finally {
    lock.releaseLock();
  }
}

/** 웹 화면(마스터 전용): { action:'staffRosterUpload', loginId, password, rows:[[성명,담당,비고],...] } */
function staffRosterUploadWeb_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.isMaster) throw new Error('교직원 명렬 업로드는 마스터 계정만 할 수 있습니다.');
  const result = uploadStaffRosterRows(request.rows);
  return json_(result);
}

function menuUploadStaffRosterHwp_() {
  const html = HtmlService.createHtmlOutput(
    '<!doctype html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,"Malgun Gothic",sans-serif;font-size:13px;margin:14px;color:#1f2937}h3{margin:0 0 6px;font-size:16px}.hint{color:#6b7280;font-size:12px;line-height:1.5;margin:0 0 10px}' +
    '.drop{border:2px dashed #94a3b8;border-radius:10px;padding:16px;text-align:center;background:#f8fafc}.drop.over{border-color:#2563eb;background:#eff6ff}' +
    'details{margin-top:10px}summary{cursor:pointer;color:#2563eb}textarea{width:100%;height:90px;margin-top:6px;box-sizing:border-box;font-size:12px}' +
    'button{padding:8px 14px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-weight:700;cursor:pointer}button.sub{background:#e5e7eb;color:#111827}button:disabled{opacity:.5}' +
    '#status{margin-top:10px;font-weight:700}#status.err{color:#b91c1c}.wrap{max-height:250px;overflow:auto;border:1px solid #e5e7eb;border-radius:8px;margin-top:8px;display:none}' +
    'table{width:100%;border-collapse:collapse;font-size:12.5px}th,td{border-bottom:1px solid #f1f5f9;padding:5px 6px;text-align:left}th{background:#f1f5f9;position:sticky;top:0}tr.off td{color:#cbd5e1;text-decoration:line-through}.act{margin-top:10px;display:none;gap:8px;justify-content:flex-end}' +
    '</style></head><body><h3>👥 교직원 명렬 한글 업로드</h3>' +
    '<p class="hint">한글(.hwp/.hwpx) 파일의 표에서 <b>성명</b>과 <b>담당</b>을 찾아 \'' + STAFF_ROSTER_SHEET_NAME + '\' 시트에 정리합니다. 미리보기를 확인한 뒤 적용하세요. 적용하면 시트 내용이 이 파일로 <b>모두 바뀝니다</b>.</p>' +
    '<div id="drop" class="drop">한글 파일을 끌어다 놓거나<br><input id="file" type="file" accept=".hwp,.hwpx"></div>' +
    '<details><summary>파일이 안 읽히면: 한글에서 표를 복사해 붙여넣기</summary><textarea id="paste" placeholder="한글에서 표 전체를 선택(F5 세 번)하고 복사(Ctrl+C)한 뒤 여기에 붙여넣으세요."></textarea><button class="sub" onclick="readPaste()">붙여넣은 내용 읽기</button></details>' +
    '<div id="status"></div><div class="wrap" id="wrap"><table><thead><tr><th></th><th>순번</th><th>성명</th><th>담당</th><th>비고</th></tr></thead><tbody id="tb"></tbody></table></div>' +
    '<div class="act" id="act"><button class="sub" onclick="reset()">다시 선택</button><button id="apply" onclick="apply()">시트에 적용</button></div>' +
    '<script>(' + staffRosterClientParser_.toString() + ')();</script>' +
    '<script>var rows=[];function $(i){return document.getElementById(i);}function esc(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;"}[c];});}' +
    'function msg(t,e){var s=$("status");s.textContent=t;s.className=e?"err":"";}' +
    'function show(r){rows=r.map(function(x){return{v:x,on:true};});var h="";rows.forEach(function(x,i){h+="<tr data-i=\\""+i+"\\"><td><input type=checkbox checked onchange=\\"tg("+i+",this.checked)\\"></td><td>"+(i+1)+"</td><td>"+esc(x.v[0])+"</td><td>"+esc(x.v[1])+"</td><td>"+esc(x.v[2])+"</td></tr>";});$("tb").innerHTML=h;$("wrap").style.display="block";$("act").style.display="flex";cnt();}' +
    'function cnt(){var n=rows.filter(function(x){return x.on;}).length;msg("인식한 교직원 "+n+"명 (체크를 해제하면 빼고 적용합니다)");}' +
    'function tg(i,on){rows[i].on=on;document.querySelector("tr[data-i=\\""+i+"\\"]").className=on?"":"off";cnt();}' +
    'function readFile(f){if(!f)return;msg("파일을 읽는 중입니다...");StaffRosterParser.parseFile(f).then(show).catch(function(e){msg((e&&e.message)||e,true);});}' +
    'function readPaste(){try{show(StaffRosterParser.parseText($("paste").value));}catch(e){msg(e.message,true);}}' +
    'function reset(){rows=[];$("tb").innerHTML="";$("wrap").style.display="none";$("act").style.display="none";$("file").value="";msg("");}' +
    'function apply(){var list=rows.filter(function(x){return x.on;}).map(function(x){return x.v;});if(!list.length){msg("적용할 교직원이 없습니다.",true);return;}var b=$("apply");b.disabled=true;msg("적용 중입니다...");' +
    'google.script.run.withSuccessHandler(function(x){b.disabled=false;msg("✅ "+((x&&x.message)||"적용했습니다."));$("act").style.display="none";}).withFailureHandler(function(e){b.disabled=false;msg("실패: "+((e&&e.message)||e),true);}).uploadStaffRosterRows(list);}' +
    '$("file").addEventListener("change",function(){readFile(this.files[0]);});var dz=$("drop");["dragenter","dragover"].forEach(function(ev){dz.addEventListener(ev,function(e){e.preventDefault();dz.classList.add("over");});});["dragleave","drop"].forEach(function(ev){dz.addEventListener(ev,function(e){e.preventDefault();dz.classList.remove("over");});});dz.addEventListener("drop",function(e){readFile(e.dataTransfer.files[0]);});' +
    '</script></body></html>'
  ).setWidth(560).setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(html, '👥 교직원 명렬 한글 업로드');
}

function staffRosterClientParser_() {
  // 브라우저에서 실행되는 코드입니다. (서버에서는 실행되지 않고, 대화상자·웹 화면에 그대로 넣어 씁니다)
  // 한글(.hwp 5.x / .hwpx) 파일의 표를 읽어 [성명, 담당, 비고] 목록을 만듭니다.
  var NAME_HEAD = ['성명', '이름', '교사명', '교직원명', '성함', '직원명', '교원명'];
  var ROLE_HEAD = /담당|업무|교과|과목|직위|직책|직급|직종|직명|부서|보직|담임|분장/;
  var NOTE_HEAD = /비고|참고|메모/;

  // 압축 풀기(raw deflate). 한글 파일은 압축 데이터 뒤에 여분 바이트가 붙어 있어 브라우저 기본 기능 대신 직접 풉니다.
  function inflateRaw(src) {
    try { return Promise.resolve(inflateSync(src)); } catch (e) { return Promise.reject(new Error('한글 파일 압축을 풀지 못했습니다. 표를 복사해 붙여넣어 주세요.')); }
  }
  function inflateSync(src) {
    var pos = 0, bit = 0, out = new Uint8Array(Math.max(1024, src.length * 4)), op = 0;
    function need(n) { if (op + n > out.length) { var nb = new Uint8Array(Math.max(out.length * 2, op + n)); nb.set(out); out = nb; } }
    function bits(n) { var v = 0; for (var i = 0; i < n; i++) { if (pos >= src.length) throw new Error('eof'); v |= ((src[pos] >> bit) & 1) << i; if (++bit === 8) { bit = 0; pos++; } } return v; }
    function build(lens) {
      var max = 0, i; for (i = 0; i < lens.length; i++) if (lens[i] > max) max = lens[i];
      var count = new Array(max + 1).fill(0), next = new Array(max + 2).fill(0), map = {};
      for (i = 0; i < lens.length; i++) if (lens[i]) count[lens[i]]++;
      var code = 0; for (i = 1; i <= max; i++) { code = (code + count[i - 1]) << 1; next[i] = code; }
      for (i = 0; i < lens.length; i++) if (lens[i]) { map[lens[i] + ':' + next[lens[i]]] = i; next[lens[i]]++; }
      return { map: map, max: max };
    }
    function sym(t) { var code = 0; for (var len = 1; len <= t.max; len++) { code = (code << 1) | bits(1); var s = t.map[len + ':' + code]; if (s !== undefined) return s; } throw new Error('bad code'); }
    var LB = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258], LE = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
    var DB = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577], DE = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
    var fixedL = null, fixedD = null, last = 0;
    while (!last) {
      last = bits(1); var type = bits(2);
      if (type === 0) {
        if (bit) { bit = 0; pos++; }
        var len = src[pos] | (src[pos + 1] << 8); pos += 4;
        need(len); out.set(src.subarray(pos, pos + len), op); op += len; pos += len; continue;
      }
      var lt, dt;
      if (type === 1) {
        if (!fixedL) { var l = []; for (var a = 0; a < 288; a++) l[a] = a < 144 ? 8 : a < 256 ? 9 : a < 280 ? 7 : 8; fixedL = build(l); var dd = []; for (a = 0; a < 30; a++) dd[a] = 5; fixedD = build(dd); }
        lt = fixedL; dt = fixedD;
      } else if (type === 2) {
        var hl = bits(5) + 257, hd = bits(5) + 1, hc = bits(4) + 4, ord = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15], cl = new Array(19).fill(0);
        for (var c = 0; c < hc; c++) cl[ord[c]] = bits(3);
        var ct = build(cl), lens = [];
        while (lens.length < hl + hd) {
          var s = sym(ct);
          if (s < 16) lens.push(s);
          else if (s === 16) { var prev = lens[lens.length - 1], r = 3 + bits(2); while (r--) lens.push(prev); }
          else if (s === 17) { r = 3 + bits(3); while (r--) lens.push(0); }
          else { r = 11 + bits(7); while (r--) lens.push(0); }
        }
        lt = build(lens.slice(0, hl)); dt = build(lens.slice(hl));
      } else throw new Error('bad block');
      for (;;) {
        var v = sym(lt);
        if (v < 256) { need(1); out[op++] = v; continue; }
        if (v === 256) break;
        v -= 257; var n = LB[v] + bits(LE[v]); var dsym = sym(dt); var dist = DB[dsym] + bits(DE[dsym]);
        need(n); for (var k = 0; k < n; k++) { out[op] = out[op - dist]; op++; }
      }
    }
    return out.subarray(0, op);
  }

  /* ---- OLE(CFB) 컨테이너 읽기: .hwp ---- */
  function readCfb(u8) {
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var u32 = function(o) { return dv.getUint32(o, true); };
    var secSize = 1 << dv.getUint16(0x1E, true), miniSize = 1 << dv.getUint16(0x20, true);
    var nFat = u32(0x2C), dirStart = u32(0x30), cutoff = u32(0x38), miniFatStart = u32(0x3C), difatStart = u32(0x44);
    var secOff = function(s) { return (s + 1) * secSize; };
    var fatSecs = [];
    for (var i = 0; i < 109 && fatSecs.length < nFat; i++) fatSecs.push(u32(0x4C + i * 4));
    var d = difatStart, guard = 0;
    while (fatSecs.length < nFat && d < 0xFFFFFFFA && guard++ < 10000) {
      for (var j = 0; j < secSize / 4 - 1 && fatSecs.length < nFat; j++) fatSecs.push(u32(secOff(d) + j * 4));
      d = u32(secOff(d) + secSize - 4);
    }
    var fat = [];
    fatSecs.forEach(function(s) { for (var k = 0; k < secSize / 4; k++) fat.push(u32(secOff(s) + k * 4)); });
    function chain(start, table) { var out = [], s = start, g = 0; while (s < 0xFFFFFFFA && g++ < 1000000) { out.push(s); s = table[s]; } return out; }
    function readBig(start, size) {
      var secs = chain(start, fat), out = new Uint8Array(secs.length * secSize);
      secs.forEach(function(s, n) { out.set(u8.subarray(secOff(s), secOff(s) + secSize), n * secSize); });
      return size == null ? out : out.subarray(0, size);
    }
    var dir = readBig(dirStart), ddv = new DataView(dir.buffer), entries = [];
    for (var o = 0; o + 128 <= dir.length; o += 128) {
      var nl = ddv.getUint16(o + 64, true), name = '';
      for (var c = 0; c < nl / 2 - 1; c++) name += String.fromCharCode(ddv.getUint16(o + c * 2, true));
      entries.push({ name: name, type: dir[o + 66], left: ddv.getUint32(o + 68, true), right: ddv.getUint32(o + 72, true), child: ddv.getUint32(o + 76, true), start: ddv.getUint32(o + 116, true), size: ddv.getUint32(o + 120, true) });
    }
    var root = entries[0];
    var miniStream = readBig(root.start, root.size);
    var miniFat = [];
    if (miniFatStart < 0xFFFFFFFA) { var mf = readBig(miniFatStart), mdv = new DataView(mf.buffer); for (var m = 0; m + 4 <= mf.length; m += 4) miniFat.push(mdv.getUint32(m, true)); }
    function children(idx) {
      var out = [], stack = [entries[idx].child], g = 0;
      while (stack.length && g++ < 100000) { var x = stack.pop(); if (x >= entries.length) continue; out.push(entries[x]); stack.push(entries[x].left, entries[x].right); }
      return out;
    }
    function find(path) {
      var idx = 0, parts = path.split('/');
      for (var p = 0; p < parts.length; p++) {
        var list = children(idx), hit = -1;
        for (var q = 0; q < list.length; q++) if (list[q].name === parts[p]) hit = entries.indexOf(list[q]);
        if (hit < 0) return null;
        idx = hit;
      }
      return entries[idx];
    }
    function read(e) {
      if (e.size < cutoff) {
        var secs = chain(e.start, miniFat), out = new Uint8Array(secs.length * miniSize);
        secs.forEach(function(s, n) { out.set(miniStream.subarray(s * miniSize, (s + 1) * miniSize), n * miniSize); });
        return out.subarray(0, e.size);
      }
      return readBig(e.start, e.size);
    }
    return { find: find, read: read, children: function(path) { var e = find(path); return e ? children(entries.indexOf(e)) : []; } };
  }

  function paraText(b) {
    var dv = new DataView(b.buffer, b.byteOffset, b.byteLength), s = '', i = 0;
    while (i + 1 < b.length) {
      var ch = dv.getUint16(i, true);
      if (ch < 32) {
        if ([0, 10, 13, 24, 25, 26, 27, 28, 29, 30, 31].indexOf(ch) >= 0) { if (ch === 10 || ch === 13) s += '\n'; i += 2; continue; }
        if (ch === 9) s += ' ';
        i += 16; continue;
      }
      s += String.fromCharCode(ch); i += 2;
    }
    return s;
  }

  // HWP 본문 레코드에서 표만 골라 2차원 배열로 만듭니다.
  function hwpTables(d, tables, lines) {
    var dv = new DataView(d.buffer, d.byteOffset, d.byteLength), i = 0, stack = [];
    while (i + 4 <= d.length) {
      var h = dv.getUint32(i, true); i += 4;
      var tag = h & 0x3FF, lvl = (h >> 10) & 0x3FF, size = h >>> 20;
      if (size === 0xFFF) { size = dv.getUint32(i, true); i += 4; }
      var b = d.subarray(i, i + size); i += size;
      while (stack.length && lvl <= stack[stack.length - 1].lvl) stack.pop();
      var top = stack[stack.length - 1];
      if (tag === 71 && size >= 4 && String.fromCharCode(b[3], b[2], b[1], b[0]) === 'tbl ') {
        var t = { lvl: lvl, cells: [], cur: null, ready: false };
        tables.push(t); stack.push(t); continue;
      }
      if (top && tag === 77 && lvl === top.lvl + 1) { top.ready = true; continue; }
      if (top && top.ready && tag === 72 && lvl === top.lvl + 1 && size >= 16) {
        var cdv = new DataView(b.buffer, b.byteOffset, b.byteLength);
        top.cur = { col: cdv.getUint16(8, true), row: cdv.getUint16(10, true), text: '' };
        top.cells.push(top.cur); continue;
      }
      if (tag === 67) {
        var tx = paraText(b);
        if (top && top.cur && lvl > top.lvl + 1) top.cur.text += tx;
        else if (!top) lines.push(tx);
      }
    }
  }

  function cellsToGrid(cells) {
    var grid = [];
    cells.forEach(function(c) { (grid[c.row] = grid[c.row] || [])[c.col] = String(c.text || '').replace(/\s+/g, ' ').trim(); });
    for (var r = 0; r < grid.length; r++) { grid[r] = grid[r] || []; for (var k = 0; k < grid[r].length; k++) if (grid[r][k] == null) grid[r][k] = ''; }
    return grid;
  }

  function parseHwp(u8) {
    var cfb = readCfb(u8);
    var fh = cfb.find('FileHeader');
    if (!fh) throw new Error('한글(.hwp) 파일이 아닙니다.');
    var head = cfb.read(fh), flags = new DataView(head.buffer, head.byteOffset).getUint32(36, true);
    if (flags & 2) throw new Error('암호가 걸린 한글 파일입니다. 암호를 푼 뒤 다시 올려 주세요.');
    if (flags & 4) throw new Error('배포용 문서는 읽을 수 없습니다. 한글에서 다른 이름으로 저장(일반 문서)한 뒤 올려 주세요.');
    var secs = cfb.children('BodyText').filter(function(e) { return /^Section\d+$/.test(e.name); })
      .sort(function(a, b) { return Number(a.name.slice(7)) - Number(b.name.slice(7)); });
    if (!secs.length) throw new Error('한글 파일 본문을 찾지 못했습니다.');
    var tables = [], lines = [];
    return secs.reduce(function(p, e) {
      return p.then(function() {
        var raw = cfb.read(e);
        return (flags & 1 ? inflateRaw(raw) : Promise.resolve(raw)).then(function(d) { hwpTables(d, tables, lines); });
      });
    }, Promise.resolve()).then(function() {
      return { grids: tables.map(function(t) { return cellsToGrid(t.cells); }), lines: lines.join('\n').split('\n') };
    });
  }

  /* ---- ZIP 읽기: .hwpx ---- */
  function readZip(u8) {
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength), eocd = -1;
    for (var i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('한글(.hwpx) 파일을 읽지 못했습니다.');
    var n = dv.getUint16(eocd + 10, true), p = dv.getUint32(eocd + 16, true), files = {};
    for (var k = 0; k < n; k++) {
      var method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
      var name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
      var ds = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      files[name] = { method: method, data: u8.subarray(ds, ds + csize) };
      p += 46 + nl + el + cl;
    }
    return files;
  }

  function parseHwpx(u8) {
    var files = readZip(u8);
    var names = Object.keys(files).filter(function(n) { return /^Contents\/section\d+\.xml$/i.test(n); })
      .sort(function(a, b) { return Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0]); });
    if (!names.length) throw new Error('한글(.hwpx) 본문을 찾지 못했습니다.');
    var grids = [], lines = [];
    return names.reduce(function(p, n) {
      return p.then(function() {
        var f = files[n];
        return (f.method === 8 ? inflateRaw(f.data) : Promise.resolve(f.data)).then(function(d) {
          var doc = new DOMParser().parseFromString(new TextDecoder().decode(d), 'application/xml');
          var all = doc.getElementsByTagName('*');
          for (var i = 0; i < all.length; i++) {
            if (all[i].localName !== 'tbl') continue;
            var cells = [];
            var tcs = all[i].getElementsByTagName('*');
            for (var j = 0; j < tcs.length; j++) {
              var tc = tcs[j];
              if (tc.localName !== 'tc') continue;
              var owner = tc.parentNode; while (owner && owner.localName !== 'tbl') owner = owner.parentNode;
              if (owner !== all[i]) continue;
              var addr = null, kids = tc.getElementsByTagName('*'), text = '';
              for (var m = 0; m < kids.length; m++) {
                if (kids[m].localName === 'cellAddr' && !addr) addr = kids[m];
                if (kids[m].localName === 't') text += kids[m].textContent + ' ';
              }
              if (addr) cells.push({ col: Number(addr.getAttribute('colAddr')), row: Number(addr.getAttribute('rowAddr')), text: text });
            }
            grids.push(cellsToGrid(cells));
          }
        });
      });
    }, Promise.resolve()).then(function() { return { grids: grids, lines: lines }; });
  }

  /* ---- 표에서 성명·담당 찾기 ---- */
  function norm(v) { return String(v == null ? '' : v).replace(/\s+/g, ''); }
  function cleanName(v) {
    var s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
    if (/^[가-힣 ]+$/.test(s)) s = s.replace(/ /g, '');
    return s;
  }
  function looksName(v) { var s = cleanName(v); return /^[가-힣]{2,5}$/.test(s) || /^[A-Za-z][A-Za-z .'-]{1,30}$/.test(s); }
  function isHeaderWord(v) { var s = norm(v); return NAME_HEAD.indexOf(s) >= 0 || ROLE_HEAD.test(s) || NOTE_HEAD.test(s) || /^(순번|연번|번호)$/.test(s); }

  function fromGrid(grid) {
    var out = [];
    var headerRow = -1;
    for (var r = 0; r < Math.min(grid.length, 10) && headerRow < 0; r++) {
      if ((grid[r] || []).some(function(c) { return NAME_HEAD.indexOf(norm(c)) >= 0; })) headerRow = r;
    }
    var blocks = [];
    if (headerRow >= 0) {
      var h = grid[headerRow].map(norm);
      var nameCols = [];
      h.forEach(function(c, i) { if (NAME_HEAD.indexOf(c) >= 0) nameCols.push(i); });
      nameCols.forEach(function(nc, bi) {
        var end = bi + 1 < nameCols.length ? nameCols[bi + 1] : h.length;
        var start = bi > 0 ? nameCols[bi - 1] + 1 : 0;
        var roleCols = [], noteCol = -1;
        for (var c = start; c < end; c++) {
          if (c === nc) continue;
          if (NOTE_HEAD.test(h[c])) { if (c > nc && noteCol < 0) noteCol = c; }
          else if (ROLE_HEAD.test(h[c]) && (c > nc || !blocks.some(function(b) { return b.roleCols.indexOf(c) >= 0 || b.noteCol === c; }))) roleCols.push(c);
        }
        if (!roleCols.length && nc + 1 < end && !NOTE_HEAD.test(h[nc + 1])) roleCols.push(nc + 1);
        blocks.push({ name: nc, roleCols: roleCols, noteCol: noteCol });
      });
    } else {
      // 제목 줄이 없으면 이름처럼 보이는 칸이 많은 열을 성명으로, 그 오른쪽 열을 담당으로 봅니다.
      var width = grid.reduce(function(m, row) { return Math.max(m, (row || []).length); }, 0);
      for (var c2 = 0; c2 < width; c2++) {
        var hits = grid.filter(function(row) { return looksName((row || [])[c2]); }).length;
        if (hits >= Math.max(2, grid.length * 0.5) && c2 + 1 < width) blocks.push({ name: c2, roleCols: [c2 + 1], noteCol: -1 });
      }
      headerRow = -1;
    }
    blocks.forEach(function(b) {
      for (var r2 = headerRow + 1; r2 < grid.length; r2++) {
        var row = grid[r2] || [];
        var name = cleanName(row[b.name]);
        if (!name || isHeaderWord(name) || !/[가-힣A-Za-z]/.test(name)) continue;
        var role = b.roleCols.map(function(c) { return String(row[c] || '').replace(/\s+/g, ' ').trim(); }).filter(Boolean).join(' · ');
        var note = b.noteCol >= 0 ? String(row[b.noteCol] || '').replace(/\s+/g, ' ').trim() : '';
        out.push([name, role, note]);
      }
    });
    return out;
  }

  // 표가 없는 글(줄마다 "1 홍길동 국어" 꼴)에서 이름·담당을 찾습니다.
  function fromLines(lines) {
    var out = [];
    lines.forEach(function(line) {
      var s = String(line || '').replace(/\s+/g, ' ').trim();
      var m = s.match(/^(?:\d+[.)]?\s+)?([가-힣]{2,5})\s+(.+)$/);
      if (m && !isHeaderWord(m[1])) out.push([m[1], m[2].trim(), '']);
    });
    return out;
  }

  function pick(parsed) {
    var best = [];
    parsed.grids.forEach(function(g) { var rows = fromGrid(g); if (rows.length > best.length) best = rows; });
    if (!best.length) best = fromLines(parsed.lines || []);
    if (!best.length) throw new Error('파일에서 성명·담당 표를 찾지 못했습니다. 표 첫 줄에 "성명"과 "담당" 제목이 있는지 확인해 주세요.');
    return best;
  }

  function parseFile(file) {
    return file.arrayBuffer().then(function(buf) {
      var u8 = new Uint8Array(buf);
      if (u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0) return parseHwp(u8).then(pick);
      if (u8[0] === 0x50 && u8[1] === 0x4B) return parseHwpx(u8).then(pick);
      throw new Error('한글(.hwp, .hwpx) 파일만 읽을 수 있습니다. 표를 복사해 붙여넣는 방법도 있습니다.');
    });
  }

  // 한글 표를 복사해 붙여넣은 글(칸은 탭으로 나뉨)을 읽습니다.
  function parseText(text) {
    var lines = String(text || '').replace(/\r/g, '').split('\n').filter(function(l) { return l.trim(); });
    var grid = lines.map(function(l) { return l.split('\t').map(function(c) { return c.trim(); }); });
    var rows = grid.some(function(r) { return r.length > 1; }) ? fromGrid(grid) : [];
    if (!rows.length) rows = fromLines(lines);
    if (!rows.length) throw new Error('붙여넣은 내용에서 성명·담당을 찾지 못했습니다.');
    return rows;
  }

  window.StaffRosterParser = { parseFile: parseFile, parseText: parseText };
}


/* ---------------- 독립형 웹앱: 연결할 스프레드시트를 설정으로 바꿉니다 ---------------- */
// 이 앱스크립트는 스프레드시트에 묶이지 않은 '독립형' 프로젝트로 씁니다.
// 연결된 스프레드시트 ID는 스크립트 속성 HOME_SPREADSHEET_ID에 저장되고, 아래 방법으로 바꿉니다.
//  1) 웹앱 주소 뒤에 ?page=setup 을 붙여 연 '관리자 설정' 화면 (스크립트 소유자 또는 마스터)
//  2) 웹 화면 [⚙️ 사이트 설정 → 스프레드시트] 주소 저장 (마스터)
//  3) 앱스크립트 편집기에서 setupNewSpreadsheet 실행 (새 스프레드시트를 만들어 연결)
// 연결을 바꿔도 /exec 주소는 그대로이므로 재배포·주소 교체가 필요 없습니다.
const SHEET_EDIT_TRIGGER_HANDLER = 'handleSheetEdit';

function homeSpreadsheet_() {
  return openSpreadsheet_(homeSpreadsheetId_());
}

function hasHomeSpreadsheet_() {
  try { return !!homeSpreadsheetId_(); } catch (e) { return false; }
}

function toast_(message, title, seconds) {
  try { const active = SpreadsheetApp.getActiveSpreadsheet(); if (active) active.toast(message, title, seconds); } catch (e) {}
}

function uiAlert_(title, message) {
  try { const ui = SpreadsheetApp.getUi(); ui.alert(title, message, ui.ButtonSet.OK); } catch (e) { Logger.log(title + '\n' + message); }
}

function webAppUrl_() {
  try { return String(ScriptApp.getService().getUrl() || '').replace(/\/dev$/, '/exec'); } catch (e) { return ''; }
}

function isScriptOwner_() {
  try {
    const active = String(Session.getActiveUser().getEmail() || '').toLowerCase();
    const owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    return !!active && active === owner;
  } catch (e) { return false; }
}

// 시트를 직접 고쳤을 때 캐시 비우기·학사일정 정렬을 하려면, 독립형에서는 설치형 '수정 시' 트리거가 필요합니다.
function installSheetEditTrigger_(spreadsheetId) {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === SHEET_EDIT_TRIGGER_HANDLER) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger(SHEET_EDIT_TRIGGER_HANDLER).forSpreadsheet(spreadsheetId).onEdit().create();
}

/**
 * 스프레드시트를 연결합니다. 필요한 시트가 없으면 만들고(setupAll), 새 스프레드시트에 교사 계정이 없으면
 * 이전 스프레드시트의 '교사 아이디 비번'·'교사 권한 관리' 시트를 복사해 와서 지금 쓰던 계정으로 계속 로그인할 수 있게 합니다.
 */
function connectSpreadsheet_(idOrUrl) {
  const id = extractSheetId_(idOrUrl);
  if (!id) throw new Error('스프레드시트 주소(링크) 또는 ID가 올바르지 않습니다.');
  let target;
  try { target = SpreadsheetApp.openById(id); }
  catch (e) { throw new Error('스프레드시트를 열 수 없습니다. 앱스크립트 소유자 계정이 편집할 수 있는 스프레드시트인지 확인하세요.'); }
  const props = PropertiesService.getScriptProperties();
  const oldId = props.getProperty(HOME_SPREADSHEET_PROPERTY) || '';
  let oldConfig = null, copied = [];
  if (oldId && oldId !== id) {
    try {
      oldConfig = readSiteConfig_();
      const old = SpreadsheetApp.openById(oldId);
      [ROSTER_SHEET_NAME, TEACHER_PERMISSION_SHEET_NAME].forEach(function(name) {
        const src = old.getSheetByName(name);
        if (!src || target.getSheetByName(name)) return;
        src.copyTo(target).setName(name);
        copied.push(name);
      });
    } catch (e) {}
  }
  props.setProperty(HOME_SPREADSHEET_PROPERTY, id);
  HOME_SPREADSHEET_MEMO_ = id;
  SPREADSHEET_MEMO_ = {};
  invalidateSiteConfigCache_();
  try { installSheetEditTrigger_(id); } catch (e) {}
  const msg = setupAll({ silent: true });
  // 이전 사이트 설정(학교 코드·주소 등)을 새 스프레드시트에도 이어서 씁니다.
  const config = Object.assign({}, oldConfig || readSiteConfig_());
  config.sheetId = id;
  const exec = webAppUrl_();
  if (exec && /\/exec$/.test(exec)) config.writeApiUrl = exec;
  writeSiteConfigToSheet_(config);
  invalidateSiteConfigCache_();
  return {
    success: true,
    spreadsheetId: id,
    name: target.getName(),
    url: target.getUrl(),
    copied: copied,
    message: "'" + target.getName() + "' 스프레드시트를 연결했습니다." + (copied.length ? '\n이전 스프레드시트에서 복사: ' + copied.join(', ') : '') + '\n\n' + msg
  };
}

function createAndConnectSpreadsheet_(name) {
  const title = String(name || '').trim() || ('교무 도우미 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy'));
  const ss = SpreadsheetApp.create(title);
  return connectSpreadsheet_(ss.getId());
}

/** [편집기에서 실행] 새 스프레드시트를 만들어 연결하고 필요한 시트를 모두 만듭니다. 결과는 실행 로그에 나옵니다. */
function setupNewSpreadsheet() {
  const r = createAndConnectSpreadsheet_('');
  Logger.log(r.message + '\n\n스프레드시트 주소: ' + r.url);
  return r;
}

/** [편집기에서 실행] 지금 연결된 스프레드시트를 로그로 확인합니다. */
function showConnectedSpreadsheet() {
  const s = adminStatus_();
  Logger.log(JSON.stringify(s, null, 2));
  return s;
}

function adminStatus_() {
  const status = { connected: false, webAppUrl: webAppUrl_(), codeVersion: CODE_VERSION };
  try {
    const ss = homeSpreadsheet_();
    status.connected = true;
    status.spreadsheetId = ss.getId();
    status.name = ss.getName();
    status.url = ss.getUrl();
  } catch (e) { status.error = errorMessage_(e); }
  try {
    status.timetableTrigger = hasTimetableTrigger_();
    status.lastSync = PropertiesService.getScriptProperties().getProperty('TIMETABLE_LAST_SYNC') || '';
    status.editTrigger = ScriptApp.getProjectTriggers().some(function(t) { return t.getHandlerFunction() === SHEET_EDIT_TRIGGER_HANDLER; });
  } catch (e) {}
  return status;
}

// 예전 스프레드시트 메뉴(onOpen)에 있던 기능을 웹에서 실행합니다.
function runAdminTool_(tool, args) {
  args = args || {};
  const needsSheet = ['status', 'create', 'connect'].indexOf(tool) < 0;
  if (needsSheet && !hasHomeSpreadsheet_()) throw new Error('먼저 스프레드시트를 연결하세요.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) throw new Error('다른 관리 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try {
    switch (tool) {
      case 'status': return Object.assign({ success: true }, adminStatus_());
      case 'create': return createAndConnectSpreadsheet_(args.name);
      case 'connect': return connectSpreadsheet_(args.url);
      case 'setup': return { success: true, message: setupAll({ silent: true }) };
      case 'editTrigger': installSheetEditTrigger_(homeSpreadsheetId_()); return { success: true, message: '시트 수정 감지(캐시 비우기·학사일정 자동 정렬)를 켰습니다.' };
      case 'ttSync': { const r = syncTimetableCache(); return { success: true, message: '시간표 캐시를 갱신했습니다. (' + (r.rows || 0) + '줄)' }; }
      case 'ttOn': { const r = createTimetableTrigger(); return { success: true, message: '30분 자동 업데이트를 켰고 시간표를 갱신했습니다. (' + (r.rows || 0) + '줄)' }; }
      case 'ttOff': return { success: true, message: removeTimetableTriggers_() + '개의 자동 업데이트를 껐습니다.' };
      case 'dutyCreate': createWeeklyDutyRotationSheet(); return { success: true, message: "'" + WEEKLY_DUTY_ROTATION_SHEET_NAME + "' 시트를 준비했습니다." };
      case 'dutyUpdate': { const r = updateWeeklyDutyRotationStatus(); return { success: true, message: r.monday + ' 주간은 ' + r.group + '조 담당입니다.' }; }
      case 'permSync': setupTeacherPermissionColumns(); return { success: true, message: '교사 권한 관리 시트를 계정과 동기화했습니다.' };
      case 'rosterRebuild': { const r = rebuildAllRosterSheet_(); return { success: true, message: '전체 명렬표를 다시 만들었습니다. (' + r.rows + '명)' }; }
      case 'hidePrivate': hidePrivateRecordSheets(); return { success: true, message: '수업 진도·학생 활동 기록 시트를 숨기고 보호했습니다.' };
      default: throw new Error('지원하지 않는 관리 작업입니다.');
    }
  } finally {
    lock.releaseLock();
  }
}

// 관리자 설정 화면(google.script.run)에서 호출합니다. 스크립트 소유자는 로그인 없이, 그 밖에는 마스터 계정이 필요합니다.
function setupPageCall(tool, args, cred) {
  if (!isScriptOwner_()) {
    if (!hasHomeSpreadsheet_()) throw new Error('처음 연결은 앱스크립트 소유자 계정으로 이 화면을 열어야 합니다.');
    const account = accountWithPermissions_(cred && cred.loginId, cred && cred.password);
    if (!account.isMaster) throw new Error('마스터 계정만 사용할 수 있습니다.');
  }
  return runAdminTool_(tool, args);
}

function setupPageInfo() {
  return { owner: isScriptOwner_(), status: adminStatus_() };
}

// 웹 화면(마스터): { action:'adminTool', loginId, password, tool, args }
function adminToolWeb_(request) {
  const account = accountWithPermissions_(request.loginId, request.password);
  if (!account.isMaster) throw new Error('마스터 계정만 사용할 수 있습니다.');
  return json_(runAdminTool_(String(request.tool || ''), request.args || {}));
}

function setupPage_() {
  const html =
    '<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>관리자 설정</title><style>' +
    'body{margin:0;background:#f5f7f6;font-family:"Malgun Gothic","Apple SD Gothic Neo",sans-serif;color:#1f2937}main{max-width:760px;margin:0 auto;padding:28px 18px 60px}h1{font-size:22px;margin:0 0 4px}.sub{color:#6b7280;font-size:13px;margin:0 0 18px}' +
    '.card{background:#fff;border:1px solid #e5e7eb;border-radius:14px;padding:18px 20px;margin-bottom:14px}.card h2{font-size:15px;margin:0 0 10px}.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center}' +
    'input{flex:1;min-width:220px;border:1px solid #d1d5db;border-radius:8px;padding:9px 10px;font-size:13px}button{border:0;border-radius:8px;padding:9px 14px;font-weight:700;font-size:13px;cursor:pointer;background:#e5e7eb;color:#111827}button.p{background:#2563eb;color:#fff}button:disabled{opacity:.5}' +
    '.kv{font-size:13px;line-height:1.8}.kv b{display:inline-block;width:120px;color:#374151}.kv a{color:#2563eb;word-break:break-all}.hint{font-size:12px;color:#6b7280;line-height:1.6;margin:8px 0 0}#out{white-space:pre-wrap;font-size:13px;line-height:1.6;display:none}#out.err{color:#b91c1c}#login{display:none}' +
    '</style></head><body><main><h1>⚙️ 관리자 설정</h1><p class="sub">스프레드시트 연결과 예전 스프레드시트 메뉴 기능을 여기서 실행합니다.</p>' +
    '<div class="card" id="login"><h2>마스터 로그인</h2><div class="row"><input id="lid" placeholder="아이디"><input id="lpw" type="password" placeholder="비밀번호"></div><p class="hint">앱스크립트 소유자 계정으로 열면 로그인이 필요 없습니다.</p></div>' +
    '<div class="card"><h2>현재 연결</h2><div class="kv" id="st">불러오는 중...</div></div>' +
    '<div class="card"><h2>스프레드시트 연결</h2>' +
    '<div class="row"><input id="nm" placeholder="새 스프레드시트 이름 (예: 교무 도우미 2027)"><button class="p" data-t="create">새로 만들어 연결</button></div>' +
    '<div class="row" style="margin-top:8px"><input id="url" placeholder="기존 스프레드시트 주소 붙여넣기"><button data-t="connect">이 시트 연결</button></div>' +
    '<p class="hint">연결하면 필요한 시트를 자동으로 만들고, 새 시트에 교사 계정이 없으면 지금 시트의 계정(교사 아이디 비번·권한)을 복사합니다. 웹 주소(/exec)는 바뀌지 않습니다.</p></div>' +
    '<div class="card"><h2>관리 도구</h2><div class="row">' +
    '<button data-t="setup">🧰 필요한 시트 모두 만들기</button><button data-t="ttSync">🔄 시간표 캐시 지금 업데이트</button><button data-t="ttOn">⏱️ 30분 자동 업데이트 켜기</button><button data-t="ttOff">⏹️ 자동 업데이트 끄기</button>' +
    '<button data-t="dutyCreate">▦ 조별 당번표 만들기</button><button data-t="dutyUpdate">↻ 이번 주 조 업데이트</button><button data-t="permSync">🔑 교사 권한 시트 동기화</button><button data-t="rosterRebuild">📋 전체 명렬표 다시 만들기</button><button data-t="editTrigger">✏️ 시트 수정 감지 다시 켜기</button><button data-t="hidePrivate">🔒 개인 기록 시트 숨기기</button>' +
    '</div><p class="hint">학생 명렬 엑셀·교직원 명렬 한글 업로드는 웹 화면 [명렬 보기]의 마스터 버튼을 쓰세요.</p></div>' +
    '<div class="card" id="out"></div></main><script>' +
    'var owner=false;function $(i){return document.getElementById(i);}function esc(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;"}[c];});}' +
    'function out(t,e){var o=$("out");o.style.display="block";o.textContent=t;o.className="card"+(e?" err":"");o.scrollIntoView({behavior:"smooth"});}' +
    'function showStatus(s){$("st").innerHTML=s.connected?"<b>스프레드시트</b><a target=_blank href=\\""+esc(s.url)+"\\">"+esc(s.name)+"</a><br><b>웹앱 주소</b>"+esc(s.webAppUrl||"-")+"<br><b>시간표 자동 갱신</b>"+(s.timetableTrigger?"켜짐":"꺼짐")+(s.lastSync?" (마지막 "+esc(s.lastSync)+")":"")+"<br><b>시트 수정 감지</b>"+(s.editTrigger?"켜짐":"꺼짐")+"<br><b>코드 버전</b>"+esc(s.codeVersion):"<b>스프레드시트</b>아직 연결되지 않았습니다. 아래에서 새로 만들거나 연결하세요.";}' +
    'function cred(){return{loginId:$("lid").value.trim(),password:$("lpw").value};}' +
    'function run(t){var args={};if(t==="create")args.name=$("nm").value;if(t==="connect"){args.url=$("url").value.trim();if(!args.url){out("스프레드시트 주소를 넣어 주세요.",true);return;}}' +
    'if((t==="create"||t==="connect")&&!confirm("연결할 스프레드시트를 바꿉니다. 웹 화면의 모든 자료가 새 스프레드시트 기준으로 바뀝니다. 계속할까요?"))return;' +
    'var bs=document.querySelectorAll("button");bs.forEach(function(b){b.disabled=true;});out("실행 중입니다... (시간표를 받아 오면 1분 가까이 걸릴 수 있어요)");' +
    'google.script.run.withSuccessHandler(function(r){bs.forEach(function(b){b.disabled=false;});out((r&&r.message)||"완료했습니다."+(r&&r.url?"\\n"+r.url:""));refresh();}).withFailureHandler(function(e){bs.forEach(function(b){b.disabled=false;});out("실패: "+((e&&e.message)||e),true);}).setupPageCall(t,args,owner?null:cred());}' +
    'function refresh(){google.script.run.withSuccessHandler(function(i){owner=i.owner;$("login").style.display=owner?"none":"block";showStatus(i.status);}).withFailureHandler(function(e){$("st").textContent="상태를 불러오지 못했습니다: "+((e&&e.message)||e);}).setupPageInfo();}' +
    'document.querySelectorAll("button[data-t]").forEach(function(b){b.addEventListener("click",function(){run(b.getAttribute("data-t"));});});refresh();' +
    '</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('관리자 설정').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 설치형 '수정 시' 트리거(독립형)와 단순 onEdit(스프레드시트에 묶인 경우)가 함께 씁니다. */
function handleSheetEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    invalidateSheetCache_([sheet.getName()]);
    if (normalizeHeader_(sheet.getName()) === normalizeHeader_(SITE_CONFIG_SHEET_NAME)) invalidateSiteConfigCache_();
    if (normalizeHeader_(sheet.getName()) !== normalizeHeader_(CALENDAR_SHEET_NAME)) return;
    if (e.range.getRow() < 2) return;
    sortCalendarSheetByDate_(sheet);
  } catch (error) {}
}

/* ---------------- 처음 설정: 새 스프레드시트에 필요한 시트를 한 번에 만듭니다 ---------------- */
// 앱스크립트 편집기에서 'setupAll'을 선택하고 ▶ 실행하거나, 스프레드시트 메뉴 [⚙️ 처음 설정 → 필요한 시트 모두 만들기]를 누르세요.
// 이미 있는 시트와 내용은 건드리지 않고, 없는 시트만 제목 줄과 함께 새로 만듭니다. 여러 번 실행해도 안전합니다.
function setupAll(opts) {
  opts = opts || {};
  const ss = homeSpreadsheet_();
  invalidateSiteConfigCache_();
  const made = [];
  function ensure(name, header) {
    let sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
    sheet = ss.insertSheet(name);
    if (header) {
      sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#e6efe7');
      sheet.setFrozenRows(1);
    }
    made.push(name);
    return sheet;
  }
  // 1) 교사 계정 (처음이면 마스터 계정을 임시 비밀번호로 만듭니다)
  let masterPw = '';
  const roster = ensure(ROSTER_SHEET_NAME, ['연번', '아이디', '비밀번호', '교사실명', '권한']);
  if (roster.getLastRow() < 2) {
    masterPw = String(Math.floor(100000 + Math.random() * 900000));
    roster.getRange(2, 3).setNumberFormat('@STRING@');
    roster.getRange(2, 1, 1, 5).setValues([[1, '마스터', masterPw, '마스터', 'admin']]);
  }
  // 2) 사이트 설정·교사 권한
  const hadConfig = !!ss.getSheetByName(SITE_CONFIG_SHEET_NAME);
  siteConfigSheet_();
  if (!hadConfig) made.push(SITE_CONFIG_SHEET_NAME);
  const hadPerm = !!ss.getSheetByName(TEACHER_PERMISSION_SHEET_NAME);
  ensureTeacherPermissionSheet_(roster);
  if (!hadPerm) made.push(TEACHER_PERMISSION_SHEET_NAME);
  // 3) 대시보드 자료
  [['calendar', CALENDAR_SHEET_NAME], ['notice', '담임교사 전달사항']].forEach(function(x) {
    const had = !!ss.getSheetByName(x[1]);
    dashboardSheet_(ss, x[0]);
    if (!had) made.push(x[1]);
  });
  ensure('급식당번', ['시작일', '학년', '월', '화', '수', '목', '금']);
  if (!ss.getSheetByName(WEEKLY_DUTY_ROTATION_SHEET_NAME)) { createWeeklyDutyRotationSheet(); made.push(WEEKLY_DUTY_ROTATION_SHEET_NAME); }
  [[QUICK_LINKS_SHEET_NAME, quickLinksSheet_], [PERSONAL_SCHEDULE_SHEET_NAME, personalScheduleSheet_], [PERSONAL_CALENDAR_PREFS_SHEET_NAME, personalCalendarPrefsSheet_]].forEach(function(x) {
    const had = !!ss.getSheetByName(x[0]);
    x[1](ss);
    if (!had) made.push(x[0]);
  });
  ensure(TIMETABLE_SHEET_NAME, ['교사명', '학년', '반', '요일', '교시', '과목', '기간시작일', '교시시작', '교시종료']);
  // 4) 명렬표
  [1, 2, 3].forEach(function(g) { ensure(rosterGradeSheetName_(g), ['학년', '반', '번호', '성명', '비고']); });
  ensure(ROSTER_ALL_SHEET_NAME, ['학년', '반', '번호', '성명', '비고']);
  ensure(STAFF_ROSTER_SHEET_NAME, STAFF_ROSTER_HEADER);
  // 5) 교사 개인 기록(본인만 열람)
  ensure(PROGRESS_SHEET_NAME, ['기록일', '교사아이디', '교사실명', '학년', '반', '교과', '진도내용', '비고', '기록ID']);
  ensure(ACTIVITY_SHEET_NAME, ['기록일', '교사아이디', '교사실명', '학년', '반', '번호', '활동내용', '비고', '기록ID']);
  try { hidePrivateRecordSheets(); } catch (e) {}
  // 6) 시간표: 컴시간에서 바로 한 번 받아 오고, 30분 자동 업데이트를 켭니다. (대시보드 '오늘 내 시간표'에 필요)
  let ttNote = '';
  try {
    const tt = createTimetableTrigger();
    ttNote = '\n\n시간표 캐시를 받아 왔고 30분 자동 업데이트를 켰습니다.' + (tt && tt.rows ? ' (' + tt.rows + '줄)' : '');
  } catch (e) {
    ttNote = '\n\n시간표를 받아 오지 못했습니다: ' + errorMessage_(e) + "\n나중에 관리자 설정(웹앱 주소?page=setup)의 [시간표 캐시 지금 업데이트]를 누르세요.";
  }
  // 기본으로 있던 빈 '시트1'은 정리합니다.
  ['시트1', 'Sheet1'].forEach(function(n) { const sh = ss.getSheetByName(n); if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh); });
  invalidateSheetCache_(ss.getSheets().map(function(sh) { return sh.getName(); }));
  invalidateSiteConfigCache_();
  const msg = (made.length ? '새로 만든 시트: ' + made.join(', ') : '필요한 시트가 이미 모두 있습니다.') + ttNote +
    (masterPw ? '\n\n마스터 계정을 만들었습니다.\n아이디: 마스터\n임시 비밀번호: ' + masterPw + "\n'교사 아이디 비번' 시트에서 비밀번호를 꼭 바꿔 주세요." : '') +
    '';
  Logger.log(msg);
  if (!opts.silent) uiAlert_('처음 설정 완료', msg);
  return msg;
}
