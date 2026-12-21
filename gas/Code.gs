/**
 * ============================================================================
 *  법당 연등 찾기 및 접수 — Google Apps Script 단독 웹 앱 (백엔드)
 * ----------------------------------------------------------------------------
 *  · 화면(index.html)과 서버(Code.gs)가 Apps Script 프로젝트 하나에 함께 있다.
 *  · 연결 스프레드시트: 법당연등_관리대장 (아래 SPREADSHEET_ID_ 한 곳에서 지정)
 *      - 연등대장 : U자형 400등 원장 (A~T × 1~22, G1:N5 비움)
 *      - 접수기록 : 신규접수 · 입금확인 · 접수취소 처리 이력
 *  · doGet(e)   : index.html 서빙
 *                 (?action=status 이면 400등 요약 JSON 반환 — 모니터링·검증용)
 *  · apiBootstrap()                  : 400등 전체 + 요약 + 최근 처리 기록
 *  · apiRegister({coord,name,...})   : 공석 접수 (LockService + 공석 재확인)
 *  · apiUpdateStatus({coord,status}) : 입금대기 → 접수완료 등 상태 변경
 *  · apiCancelRegistration({coord})  : 접수 취소 → 공석 복귀
 *  · verifyAdminPin(pin)             : 관리자 PIN 확인 (스크립트 속성 ADMIN_PIN · 기본값 1234)
 *  · setAdminPin(pin)                : 관리자 PIN 변경 (편집기에서 실행)
 *  · setupAll()                      : 시트·서식·결정적 시드 400등 생성 (처음 1회)
 *  · resetSeed()                     : 연등대장을 시드 상태(400등 · 공석 100)로 되돌림
 *
 *  [시드 규칙] 결정적 난수(SEED_=20261219)
 *   - 전체 400등 : 좌측 앞 30 · 우측 앞 30 · 중앙 160 · 뒤쪽 180
 *   - 공석 100개 : 좌측 앞 8 · 우측 앞 8 · 중앙 41 · 뒤쪽 43 (G6 고정 공석 포함)
 *   - 접수완료 258 · 입금대기 42
 *   - 동명이인 '김민준' 3건 : A2 · O3 · J15
 *   - 연락처는 모두 가상의 자리표시자(010-****-0101 꼴)이다.
 * ============================================================================
 */

var TZ_ = 'Asia/Seoul';
var SPREADSHEET_ID_ = '17dc_8rlr9qYOHrPD2yZ9jfijXmF-_mZQTUEvmddyxs0';

var SHEET_LEDGER_ = '연등대장';
var SHEET_LOG_ = '접수기록';

var LEDGER_HEADERS_ = ['연등번호', '좌표', '구역', '위치안내', '상태', '신청자명', '연락처', '연등종류', '소원', '신청ID', '접수일', '수정일시'];
var LOG_HEADERS_ = ['처리일시', '처리구분', '신청ID', '좌표', '신청자명', '연락처', '연등종류', '소원', '비고'];

var COLS_ = 'ABCDEFGHIJKLMNOPQRST'.split(''); // A~T (20열)
var ROWS_ = 22;
var DEMO_VACANT_ = 'G6';
var SEED_ = 20261219;
var STATUS_DONE_ = '접수완료';
var STATUS_WAIT_ = '입금대기';
var STATUS_VACANT_ = '공석';
var TYPES_ = ['가족등', '개인등', '수험생등', '조상등'];

// ---------------------------------------------------------------------------
// 스프레드시트 연결 (ID 참조는 이 한 곳뿐)
// ---------------------------------------------------------------------------

var SS_CACHE_ = null;
function getSS_() {
  if (!SS_CACHE_) SS_CACHE_ = SpreadsheetApp.openById(SPREADSHEET_ID_);
  return SS_CACHE_;
}

function nowStr_() {
  return Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm:ss');
}
function todayStr_() {
  return Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd');
}

// ---------------------------------------------------------------------------
// 배치 구조 (U자형 400등)
// ---------------------------------------------------------------------------

function getZone_(colIdx, rowNum) {
  if (rowNum <= 5) {
    if (colIdx <= 5) return '좌측 앞';
    if (colIdx >= 14) return '우측 앞';
    return null; // G1:N5 — 불단 앞 중앙 40칸 비움
  }
  if (rowNum <= 13) return '중앙';
  return '뒤쪽';
}

function buildHint_(colIdx, rowNum, zone) {
  if (zone === '좌측 앞') return '불단 좌측 ' + (colIdx + 1) + '열 · 앞 ' + rowNum + '줄';
  if (zone === '우측 앞') return '불단 우측 ' + (20 - colIdx) + '열 · 앞 ' + rowNum + '줄';
  if (zone === '중앙') return '불단 중앙 · ' + (rowNum - 5) + '번째 열 (' + COLS_[colIdx] + '열)';
  return '출입문 뒤쪽 · ' + (rowNum - 13) + '번째 열 (' + COLS_[colIdx] + '열)';
}

// ---------------------------------------------------------------------------
// 결정적 시드 400등 생성 (화면의 로컬 미리보기와 같은 알고리즘)
// ---------------------------------------------------------------------------

function buildSeed_() {
  var seed = SEED_;
  function rand() {
    seed = (seed * 1664525 + 1013904223) % 4294967296;
    return seed / 4294967296;
  }

  var vacantQuotas = { '좌측 앞': 8, '우측 앞': 8, '중앙': 40, '뒤쪽': 44 };
  var allCoords = [];
  var coordsByZone = { '좌측 앞': [], '우측 앞': [], '중앙': [], '뒤쪽': [] };

  for (var r = 1; r <= ROWS_; r++) {
    for (var c = 0; c < COLS_.length; c++) {
      var zone = getZone_(c, r);
      if (!zone) continue;
      var entry = { coord: COLS_[c] + r, colIdx: c, rowNum: r, zone: zone };
      allCoords.push(entry);
      coordsByZone[zone].push(entry);
    }
  }

  var vacantSet = {};
  Object.keys(vacantQuotas).forEach(function (z) {
    var list = coordsByZone[z].slice();
    for (var i = list.length - 1; i > 0; i--) {
      var j = Math.floor(rand() * (i + 1));
      var tmp = list[i]; list[i] = list[j]; list[j] = tmp;
    }
    for (var k = 0; k < vacantQuotas[z]; k++) vacantSet[list[k].coord] = true;
  });

  // 시연용 고정 공석(G6) 보장. 새로 1칸이 늘면 뒤쪽 공석 중 하나를 점유로 되돌려
  // 공석 총합을 정확히 100개로 맞춘다.
  vacantSet[DEMO_VACANT_] = true;
  var vacantCount = Object.keys(vacantSet).length;
  if (vacantCount > 100) {
    var backList = coordsByZone['뒤쪽'];
    for (var b = backList.length - 1; b >= 0 && vacantCount > 100; b--) {
      var bc = backList[b].coord;
      if (vacantSet[bc] && bc !== DEMO_VACANT_) {
        delete vacantSet[bc];
        vacantCount--;
      }
    }
  }

  var homonyms = {
    'A2': { name: '김민준', type: '가족등', wish: '온 가족 건강과 화목' },
    'O3': { name: '김민준', type: '수험생등', wish: '합격 기원' },
    'J15': { name: '김민준', type: '조상등', wish: '선대 영가 천도' }
  };
  var lastNames = ['이', '박', '최', '정', '강', '조', '윤', '장', '임', '한'];
  var firstNames = ['서연', '지훈', '수빈', '도윤', '하은', '지우', '서준', '하윤', '주원', '지아'];

  var rows = [];
  var occSeq = 1;

  allCoords.forEach(function (entry, idx) {
    var number = 'L-' + String(idx + 1).padStart(3, '0');
    var hint = buildHint_(entry.colIdx, entry.rowNum, entry.zone);

    if (vacantSet[entry.coord]) {
      rows.push([number, entry.coord, entry.zone, hint, STATUS_VACANT_, '', '', '', '', '', '', '']);
      return;
    }

    var preset = homonyms[entry.coord] || null;
    var isWait = !preset && (occSeq % 7 === 0);

    // 원본과 같은 난수 호출 순서 유지 (결정적 재현)
    var mid = String(1000 + Math.floor(rand() * 9000));
    var end = String(1000 + Math.floor(rand() * 9000));
    var name;
    var type;
    if (preset) {
      name = preset.name;
      type = preset.type;
    } else {
      name = lastNames[Math.floor(rand() * lastNames.length)] + firstNames[Math.floor(rand() * firstNames.length)];
      type = TYPES_[Math.floor(rand() * TYPES_.length)];
    }
    // 가상의 자리표시자 연락처 (010-****-0101 꼴)
    var phone = '010-****-' + String(100 + occSeq).padStart(4, '0');
    var appId = 'LTG-' + String(occSeq).padStart(3, '0');
    var status = preset ? STATUS_DONE_ : (isWait ? STATUS_WAIT_ : STATUS_DONE_);
    var wish = preset ? preset.wish : '가정 평안과 무탈 기원';

    rows.push([number, entry.coord, entry.zone, hint, status, name, phone, type, wish, appId, '2026-12-10', '']);
    occSeq++;
  });

  return rows;
}

// ---------------------------------------------------------------------------
// 시트 읽기·쓰기 도우미
// ---------------------------------------------------------------------------

function rowToItem_(row) {
  return {
    number: String(row[0] || ''),
    coord: String(row[1] || ''),
    zone: String(row[2] || ''),
    hint: String(row[3] || ''),
    status: String(row[4] || ''),
    name: String(row[5] || ''),
    phone: String(row[6] || ''),
    type: String(row[7] || ''),
    wish: String(row[8] || ''),
    appId: String(row[9] || ''),
    date: String(row[10] || ''),
    updatedAt: String(row[11] || '')
  };
}

function readLedgerItems_(ledger) {
  var lastRow = ledger.getLastRow();
  if (lastRow < 2) return [];
  var values = ledger.getRange(2, 1, lastRow - 1, LEDGER_HEADERS_.length).getDisplayValues();
  var items = [];
  for (var i = 0; i < values.length; i++) {
    if (!values[i][1]) continue;
    items.push(rowToItem_(values[i]));
  }
  return items;
}

function countStats_(items) {
  var done = 0, wait = 0, vacant = 0;
  for (var i = 0; i < items.length; i++) {
    var s = items[i].status;
    if (s === STATUS_DONE_) done++;
    else if (s === STATUS_WAIT_) wait++;
    else vacant++;
  }
  return { total: items.length, done: done, wait: wait, vacant: vacant };
}

function readStats_() {
  var ledger = getSS_().getSheetByName(SHEET_LEDGER_);
  return countStats_(readLedgerItems_(ledger));
}

function findCoordRow_(ledger, coord) {
  var last = ledger.getLastRow();
  if (last < 2) return -1;
  var col = ledger.getRange(2, 2, last - 1, 1).getDisplayValues();
  for (var i = 0; i < col.length; i++) {
    if (String(col[i][0]).trim().toUpperCase() === coord) return i + 2;
  }
  return -1;
}

function nextAppId_(ledger) {
  var last = ledger.getLastRow();
  var max = 0;
  if (last >= 2) {
    var ids = ledger.getRange(2, 10, last - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      var m = String(ids[i][0]).match(/^LTG-(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (n > max) max = n;
      }
    }
  }
  return 'LTG-' + String(max + 1).padStart(3, '0');
}

function appendLog_(action, appId, coord, name, phone, type, wish, note) {
  var ss = getSS_();
  var logSheet = ss.getSheetByName(SHEET_LOG_);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOG_);
    logSheet.getRange(1, 1, 1, LOG_HEADERS_.length).setValues([LOG_HEADERS_]);
    logSheet.setFrozenRows(1);
  }
  logSheet.appendRow([nowStr_(), action, appId || '', coord || '', name || '', phone || '', type || '', wish || '', note || '']);
}

function readRecentLog_(limit) {
  var ss = getSS_();
  var logSheet = ss.getSheetByName(SHEET_LOG_);
  if (!logSheet) return [];
  var last = logSheet.getLastRow();
  if (last < 2) return [];
  var start = Math.max(2, last - limit + 1);
  var values = logSheet.getRange(start, 1, last - start + 1, LOG_HEADERS_.length).getDisplayValues();
  var out = [];
  for (var i = values.length - 1; i >= 0; i--) {
    out.push({
      at: String(values[i][0] || ''),
      action: String(values[i][1] || ''),
      appId: String(values[i][2] || ''),
      coord: String(values[i][3] || ''),
      name: String(values[i][4] || ''),
      note: String(values[i][8] || '')
    });
  }
  return out;
}

function normalizePhone_(raw) {
  var d = String(raw || '').replace(/[^0-9]/g, '');
  if (d.length === 11 && /^01[016789]/.test(d)) return d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7);
  if (d.length === 10 && /^01[016789]/.test(d)) return d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6);
  return '';
}

function ensureSetup_() {
  var ss = getSS_();
  var ledger = ss.getSheetByName(SHEET_LEDGER_);
  if (!ledger || ledger.getLastRow() <= 1) {
    setupAll();
  }
}

// ---------------------------------------------------------------------------
// 시트 준비 · 서식 · 시드
// ---------------------------------------------------------------------------

function formatSheets_(ledger, logSheet) {
  var pink = '#F2D6DC';
  var ink = '#1F1A1B';

  ledger.setFrozenRows(1);
  ledger.setFrozenColumns(2);
  ledger.getRange(1, 1, 1, LEDGER_HEADERS_.length)
    .setBackground(pink).setFontColor(ink).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  ledger.setRowHeight(1, 34);

  var widths = [76, 60, 80, 200, 80, 96, 124, 88, 190, 88, 100, 150];
  for (var i = 0; i < widths.length; i++) ledger.setColumnWidth(i + 1, widths[i]);

  var maxRows = ledger.getMaxRows();
  if (maxRows >= 2) {
    ledger.getRange(2, 7, maxRows - 1, 1).setNumberFormat('@');   // 연락처
    ledger.getRange(2, 11, maxRows - 1, 2).setNumberFormat('@');  // 접수일 · 수정일시
    ledger.getRange(2, 2, maxRows - 1, 1).setHorizontalAlignment('center');
    ledger.getRange(2, 5, maxRows - 1, 1).setHorizontalAlignment('center');
    try {
      var rule = SpreadsheetApp.newDataValidation()
        .requireValueInList([STATUS_DONE_, STATUS_WAIT_, STATUS_VACANT_], true)
        .setAllowInvalid(false)
        .build();
      ledger.getRange(2, 5, maxRows - 1, 1).setDataValidation(rule);
    } catch (err) {}
  }
  try {
    if (!ledger.getFilter()) {
      ledger.getRange(1, 1, Math.max(ledger.getLastRow(), 1), LEDGER_HEADERS_.length).createFilter();
    }
  } catch (err2) {}
  try { ledger.setTabColor('#8F4A54'); } catch (err3) {}

  logSheet.setFrozenRows(1);
  logSheet.getRange(1, 1, 1, LOG_HEADERS_.length)
    .setBackground(pink).setFontColor(ink).setFontWeight('bold').setHorizontalAlignment('center');
  logSheet.setRowHeight(1, 34);
  var logWidths = [150, 90, 90, 64, 96, 124, 88, 190, 220];
  for (var j = 0; j < logWidths.length; j++) logSheet.setColumnWidth(j + 1, logWidths[j]);
  try { logSheet.setTabColor('#7C6F72'); } catch (err4) {}
}

function setupAll() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = getSS_();
    var ledger = ss.getSheetByName(SHEET_LEDGER_);
    if (!ledger) ledger = ss.insertSheet(SHEET_LEDGER_);
    var logSheet = ss.getSheetByName(SHEET_LOG_);
    if (!logSheet) logSheet = ss.insertSheet(SHEET_LOG_);

    var seeded = false;
    if (ledger.getLastRow() <= 1) {
      var seedRows = buildSeed_();
      if (ledger.getMaxRows() < seedRows.length + 1) {
        ledger.insertRowsAfter(ledger.getMaxRows(), seedRows.length + 1 - ledger.getMaxRows());
      }
      ledger.getRange(1, 1, 1, LEDGER_HEADERS_.length).setValues([LEDGER_HEADERS_]);
      ledger.getRange(2, 1, seedRows.length, LEDGER_HEADERS_.length).setValues(seedRows);
      seeded = true;
    }
    logSheet.getRange(1, 1, 1, LOG_HEADERS_.length).setValues([LOG_HEADERS_]);
    formatSheets_(ledger, logSheet);

    // 기본으로 생기는 빈 시트 정리
    ['시트1', 'Sheet1', 'Sheet 1'].forEach(function (nm) {
      var sh = ss.getSheetByName(nm);
      if (sh && sh.getLastRow() === 0 && sh.getSheetId() !== ledger.getSheetId() && sh.getSheetId() !== logSheet.getSheetId()) {
        try { ss.deleteSheet(sh); } catch (e) {}
      }
    });

    var items = readLedgerItems_(ledger);
    var homonyms = items.filter(function (it) { return it.name === '김민준'; }).map(function (it) { return it.coord; });
    return {
      ok: true,
      seeded: seeded,
      stats: countStats_(items),
      homonyms: homonyms,
      sheetId: SPREADSHEET_ID_,
      spreadsheetUrl: ss.getUrl()
    };
  } finally {
    lock.releaseLock();
  }
}

function resetSeed() {
  var ss = getSS_();
  var ledger = ss.getSheetByName(SHEET_LEDGER_);
  if (!ledger) return setupAll();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var seedRows = buildSeed_();
    if (ledger.getMaxRows() < seedRows.length + 1) {
      ledger.insertRowsAfter(ledger.getMaxRows(), seedRows.length + 1 - ledger.getMaxRows());
    }
    if (ledger.getLastRow() > 1) {
      ledger.getRange(2, 1, ledger.getLastRow() - 1, LEDGER_HEADERS_.length).clearContent();
    }
    ledger.getRange(1, 1, 1, LEDGER_HEADERS_.length).setValues([LEDGER_HEADERS_]);
    ledger.getRange(2, 1, seedRows.length, LEDGER_HEADERS_.length).setValues(seedRows);

    var logSheet = ss.getSheetByName(SHEET_LOG_);
    if (!logSheet) logSheet = ss.insertSheet(SHEET_LOG_);
    if (logSheet.getLastRow() > 1) {
      logSheet.getRange(2, 1, logSheet.getLastRow() - 1, LOG_HEADERS_.length).clearContent();
    }
    logSheet.getRange(1, 1, 1, LOG_HEADERS_.length).setValues([LOG_HEADERS_]);
    formatSheets_(ledger, logSheet);

    var items = readLedgerItems_(ledger);
    var homonyms = items.filter(function (it) { return it.name === '김민준'; }).map(function (it) { return it.coord; });
    return { ok: true, reset: true, stats: countStats_(items), homonyms: homonyms };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// 관리자 PIN (스크립트 속성 ADMIN_PIN · 없으면 기본값 1234)
// ---------------------------------------------------------------------------

var ADMIN_PIN_PROP_ = 'ADMIN_PIN';
var ADMIN_PIN_DEFAULT_ = '1234';
var ADMIN_PIN_FAIL_MAX_ = 5;
var ADMIN_PIN_FAIL_WINDOW_SEC_ = 600;

function getAdminPin_() {
  var stored = PropertiesService.getScriptProperties().getProperty(ADMIN_PIN_PROP_);
  var pin = String(stored == null ? '' : stored).replace(/[^0-9]/g, '');
  return pin || ADMIN_PIN_DEFAULT_;
}

function setAdminPin(pin) {
  var raw = String(pin == null ? '' : pin).replace(/[^0-9]/g, '');
  if (!/^\d{4,8}$/.test(raw)) return { ok: false, error: 'PIN은 숫자 4~8자리로 정해 주세요.' };
  PropertiesService.getScriptProperties().setProperty(ADMIN_PIN_PROP_, raw);
  return { ok: true, message: '관리자 PIN을 바꿨습니다.' };
}

function verifyAdminPin(pin) {
  var raw = String(pin == null ? '' : pin).replace(/[^0-9]/g, '');
  if (!/^\d{4,8}$/.test(raw)) return { ok: false, error: 'PIN은 숫자 4~8자리로 입력해 주세요.' };

  var cache = CacheService.getScriptCache();
  var failKey = 'adminPinFail';
  var fails = parseInt(cache.get(failKey) || '0', 10) || 0;
  if (fails >= ADMIN_PIN_FAIL_MAX_) {
    return { ok: false, error: 'PIN을 여러 번 잘못 입력했습니다. 10분 뒤 다시 시도해 주세요.' };
  }
  if (raw === getAdminPin_()) {
    cache.remove(failKey);
    return { ok: true };
  }
  cache.put(failKey, String(fails + 1), ADMIN_PIN_FAIL_WINDOW_SEC_);
  return { ok: false, error: 'PIN이 맞지 않습니다. 다시 입력해 주세요.' };
}

// ---------------------------------------------------------------------------
// 웹 앱 진입점
// ---------------------------------------------------------------------------

function doGet(e) {
  var action = e && e.parameter ? String(e.parameter.action || '') : '';
  if (action === 'status') {
    try {
      var boot = apiBootstrap();
      var homonyms = boot.items.filter(function (it) { return it.name === '김민준'; }).map(function (it) { return it.coord; });
      var zoneCount = {};
      var vacantZone = {};
      boot.items.forEach(function (it) {
        zoneCount[it.zone] = (zoneCount[it.zone] || 0) + 1;
        if (it.status === STATUS_VACANT_) vacantZone[it.zone] = (vacantZone[it.zone] || 0) + 1;
      });
      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        total: boot.stats.total,
        done: boot.stats.done,
        wait: boot.stats.wait,
        vacant: boot.stats.vacant,
        zones: zoneCount,
        vacantZones: vacantZone,
        homonyms: homonyms,
        demoVacant: boot.meta.demoVacant,
        serverTime: boot.meta.serverTime
      })).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({
        ok: false,
        error: String(err && err.message ? err.message : err)
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('법당 연등 찾기 · 접수')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------------------
// 화면이 google.script.run 으로 부르는 서버 함수
// ---------------------------------------------------------------------------

function apiBootstrap() {
  ensureSetup_();
  var ledger = getSS_().getSheetByName(SHEET_LEDGER_);
  var items = readLedgerItems_(ledger);
  var stats = countStats_(items);
  var map = {};
  items.forEach(function (it) { map[it.coord] = it; });
  var demoVacant = '';
  if (map[DEMO_VACANT_] && map[DEMO_VACANT_].status === STATUS_VACANT_) {
    demoVacant = DEMO_VACANT_;
  } else {
    for (var i = 0; i < items.length; i++) {
      if (items[i].status === STATUS_VACANT_) { demoVacant = items[i].coord; break; }
    }
  }
  return {
    ok: true,
    items: items,
    stats: stats,
    recentLog: readRecentLog_(6),
    meta: {
      sheetName: SHEET_LEDGER_,
      sheetId: SPREADSHEET_ID_,
      demoVacant: demoVacant,
      serverTime: nowStr_()
    }
  };
}

function apiRegister(payload) {
  ensureSetup_();
  payload = payload || {};
  var coord = String(payload.coord || '').trim().toUpperCase();
  var name = String(payload.name || '').trim();
  var phone = normalizePhone_(payload.phone);
  var type = String(payload.type || '').trim();
  var wish = String(payload.wish || '').trim();

  if (!/^[A-T](?:[1-9]|1[0-9]|2[0-2])$/.test(coord)) return { ok: false, error: '좌표를 확인해 주세요.' };
  if (!name) return { ok: false, error: '신청자명을 입력해 주세요.' };
  if (name.length > 30) return { ok: false, error: '신청자명은 30자 이내로 적어 주세요.' };
  if (!phone) return { ok: false, error: '연락처를 010-****-1234 형식으로 확인해 주세요.' };
  if (TYPES_.indexOf(type) === -1) type = '가족등';
  if (wish.length > 80) wish = wish.slice(0, 80);
  if (!wish) wish = '소원 성취 기원';

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, error: '지금 접수가 몰리고 있습니다. 잠시 뒤 다시 시도해 주세요.' };
  }
  try {
    var ledger = getSS_().getSheetByName(SHEET_LEDGER_);
    var rowNum = findCoordRow_(ledger, coord);
    if (rowNum < 0) return { ok: false, error: '배치도에 없는 좌표입니다.' };

    var rowRange = ledger.getRange(rowNum, 1, 1, LEDGER_HEADERS_.length);
    var row = rowRange.getValues()[0];
    if (String(row[4]).trim() !== STATUS_VACANT_) {
      return {
        ok: false,
        code: 'NOT_VACANT',
        error: '[' + coord + '] 칸은 이미 접수되었습니다. 새로고침 후 다시 확인해 주세요.'
      };
    }

    var appId = nextAppId_(ledger);
    var now = nowStr_();
    var today = todayStr_();
    row[4] = STATUS_WAIT_;
    row[5] = name;
    row[6] = phone;
    row[7] = type;
    row[8] = wish;
    row[9] = appId;
    row[10] = today;
    row[11] = now;
    rowRange.setValues([row]);

    appendLog_('신규접수', appId, coord, name, phone, type, wish, '공석 · 입금대기');

    var items = readLedgerItems_(ledger);
    return {
      ok: true,
      item: rowToItem_(row),
      stats: countStats_(items),
      recentLog: readRecentLog_(6),
      appId: appId,
      message: '[' + coord + '] 연등 접수가 저장되었습니다. 신청ID ' + appId
    };
  } finally {
    lock.releaseLock();
  }
}

function apiUpdateStatus(payload) {
  ensureSetup_();
  payload = payload || {};
  var coord = String(payload.coord || '').trim().toUpperCase();
  var status = String(payload.status || '').trim();
  if (status !== STATUS_DONE_ && status !== STATUS_WAIT_) {
    return { ok: false, error: '바꿀 수 있는 상태가 아닙니다.' };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, error: '지금 처리가 몰리고 있습니다. 잠시 뒤 다시 시도해 주세요.' };
  }
  try {
    var ledger = getSS_().getSheetByName(SHEET_LEDGER_);
    var rowNum = findCoordRow_(ledger, coord);
    if (rowNum < 0) return { ok: false, error: '배치도에 없는 좌표입니다.' };

    var rowRange = ledger.getRange(rowNum, 1, 1, LEDGER_HEADERS_.length);
    var row = rowRange.getValues()[0];
    var before = String(row[4]).trim();
    if (before === STATUS_VACANT_) return { ok: false, error: '공석은 상태를 바꿀 수 없습니다.' };
    if (before === status) {
      var itemsSame = readLedgerItems_(ledger);
      return { ok: true, item: rowToItem_(row), stats: countStats_(itemsSame), recentLog: readRecentLog_(6), message: '[' + coord + '] 이미 ' + status + ' 상태입니다.' };
    }

    row[4] = status;
    row[11] = nowStr_();
    rowRange.setValues([row]);

    appendLog_(status === STATUS_DONE_ ? '입금확인' : '상태변경', String(row[9] || ''), coord, String(row[5] || ''), String(row[6] || ''), String(row[7] || ''), String(row[8] || ''), before + ' 에서 ' + status + ' 로');

    var items = readLedgerItems_(ledger);
    return {
      ok: true,
      item: rowToItem_(row),
      stats: countStats_(items),
      recentLog: readRecentLog_(6),
      message: '[' + coord + '] ' + before + ' 에서 ' + status + ' 로 바꿨습니다.'
    };
  } finally {
    lock.releaseLock();
  }
}

function apiCancelRegistration(payload) {
  ensureSetup_();
  payload = payload || {};
  var coord = String(payload.coord || '').trim().toUpperCase();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, error: '지금 처리가 몰리고 있습니다. 잠시 뒤 다시 시도해 주세요.' };
  }
  try {
    var ledger = getSS_().getSheetByName(SHEET_LEDGER_);
    var rowNum = findCoordRow_(ledger, coord);
    if (rowNum < 0) return { ok: false, error: '배치도에 없는 좌표입니다.' };

    var rowRange = ledger.getRange(rowNum, 1, 1, LEDGER_HEADERS_.length);
    var row = rowRange.getValues()[0];
    var before = String(row[4]).trim();
    if (before === STATUS_VACANT_) return { ok: false, error: '[' + coord + '] 는 이미 공석입니다.' };

    var prevAppId = String(row[9] || '');
    var prevName = String(row[5] || '');
    var prevPhone = String(row[6] || '');
    var prevType = String(row[7] || '');
    var prevWish = String(row[8] || '');

    row[4] = STATUS_VACANT_;
    row[5] = '';
    row[6] = '';
    row[7] = '';
    row[8] = '';
    row[9] = '';
    row[10] = '';
    row[11] = nowStr_();
    rowRange.setValues([row]);

    appendLog_('접수취소', prevAppId, coord, prevName, prevPhone, prevType, prevWish, before + ' 에서 공석으로');

    var items = readLedgerItems_(ledger);
    return {
      ok: true,
      item: rowToItem_(row),
      stats: countStats_(items),
      recentLog: readRecentLog_(6),
      message: '[' + coord + '] 접수를 취소하고 공석으로 되돌렸습니다.'
    };
  } finally {
    lock.releaseLock();
  }
}
