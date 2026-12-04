/**
 * 샘플 입고 시험기록 — 구글 스프레드시트 저장 서버 (Apps Script)
 * (이 파일은 Apps Script 편집기의 Code.gs 사본. 고치면 편집기에도 붙여넣고 새 버전으로 배포)
 *
 * 시트 "기록" 한 줄 = 샘플 하나
 * ID | 입고시간 | 형번 | 로트 | 시리얼 | 1차 | 2차 | 3차 | 판정 | 수정시간 | QR원문 | 비고 | 리워크
 * 시트 "보관_YYYYMMDD_HHMM" = 하루 마감 때 "기록"을 통째로 복사한 것
 * 시트 "전체이력" = 모든 보관 기록을 한 곳에 모은 것 (+ 마감 열). 지난 기록 보기·리워크 회차 계산에 씀
 *
 * 비밀번호: 프로젝트 설정 → 스크립트 속성에 APP_PASSWORD 를 넣는다. 없으면 모든 요청을 거절한다.
 *
 * 코드 예: <600-50040-04$01$K87264501193$DEV-008691$$$>
 *   형번 = 첫 항목에서 첫 '-' 앞부분 제거   → 50040-04
 *   로트 = 세 번째 항목 전체               → K87264501193
 *   시리얼 = 네 번째 항목                    → DEV-008691
 */

const SHEET_NAME = '기록';
const HISTORY_NAME = '전체이력';
const ARCHIVE_PREFIX = '보관_';
const PW_PROP = 'APP_PASSWORD';
const LIVE_URL = 'https://pottkj155-creator.github.io/jin/';
const HEAD = ['ID', '입고시간', '형번', '로트', '시리얼', '1차', '2차', '3차', '판정', '수정시간', 'QR원문', '비고', '리워크'];
const NOTE_COL = 12;
const REWORK_COL = 13;
const MAX_TRIES = 3;
// 글자 그대로 저장할 열 (로트 093 같은 앞자리 0 보존, 형번이 날짜로 바뀌는 것 방지)
const TEXT_FORMATS = ['@', 'yyyy-mm-dd hh:mm', '@', '@', '@', '@', '@', '@', '@', 'yyyy-mm-dd hh:mm', '@', '@', '0'];

/* ---------- 웹 앱 진입점 ---------- */

// 이 주소를 직접 열면 비밀번호로 잠긴 스캔판으로 안내만 한다 (기록은 보여주지 않음)
function doGet() {
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<p style="font:16px sans-serif;padding:24px">샘플 입고 시험기록은 아래 주소에서 비밀번호를 넣고 엽니다.<br><br>' +
    '<a href="' + LIVE_URL + '" target="_top">' + LIVE_URL + '</a></p>')
    .setTitle('샘플 입고 시험기록');
}

// 스캔판(GitHub Pages)이 호출하는 입구
function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents); } catch (err) {}
  return ContentService.createTextOutput(JSON.stringify(api(req)))
    .setMimeType(ContentService.MimeType.JSON);
}

// 비밀번호 확인: '' = 통과, 'nopw' = 서버에 비밀번호 없음, 'bad' = 틀림
function checkPw_(pw) {
  const real = PropertiesService.getScriptProperties().getProperty(PW_PROP);
  if (!real) return 'nopw';
  return String(pw || '') === real ? '' : 'bad';
}

function api(req) {
  req = req || {};
  const auth = checkPw_(req.pw);
  if (auth) {
    if (auth === 'bad') Utilities.sleep(1500);   // 비밀번호 마구 넣어보기를 느리게
    return { ok: false, auth: false,
             msg: auth === 'nopw' ? '서버에 비밀번호가 아직 설정되지 않았습니다.' : '비밀번호가 맞지 않습니다.' };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return { ok: false, msg: '다른 사람이 저장 중입니다. 잠시 후 다시 시도해주세요.' };
  }
  try {
    switch (req.action) {
      case 'login':   return { ok: true };
      case 'list':    return { ok: true, items: readAll_() };
      case 'history': return { ok: true, history: readHistory_() };
      case 'xlsx':    return xlsx_();
      case 'info': {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        return { ok: true, sheetUrl: ss.getUrl(),
                 xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx' };
      }
      case 'add':     return add_(req.raw, req.rework);
      case 'addMany': return addMany_(req.raws);
      case 'mark':    return mark_(req.id, req.value);
      case 'undo':    return undo_(req.id);
      case 'note':    return note_(req.id, req.text);
      case 'del':     return del_(req.id);
      case 'closeDay': return closeDay_();
      default:        return { ok: false, msg: '알 수 없는 요청입니다.' };
    }
  } catch (err) {
    return { ok: false, msg: '서버 오류: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 구글 시트 전체를 엑셀(xlsx)로: 시트 주인이 받는 파일과 같은 것 ---------- */

// "종합" 시트: 입고일 · 형번별 입고 수량 / 합격 / 불합격 / 리워크 (전체이력 + 지금 기록)
const SUMMARY_NAME = '종합';
function buildSummary_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const map = {}, seen = {};
  readHistory_().concat(readAll_())
    .filter(function (it) { return it.scannedAt; })
    .sort(function (a, b) { return a.scannedAt - b.scannedAt; })
    .forEach(function (it) {
    const day = Utilities.formatDate(new Date(it.scannedAt), tz, 'yyyy-MM-dd');
    const key = day + '|' + it.model;
    const m = map[key] || (map[key] = [day, it.model, 0, 0, 0, 0]);
    // 같은 코드는 처음 입고한 날에만 입고로 셈 (측정 없이 다음 날 다시 등록된 것은 빼기)
    if (it.rework) m[5]++;
    else if (!seen[it.raw]) { m[2]++; seen[it.raw] = true; }
    const st = status_(it.results);
    if (st === 'PASS') m[3]++;
    else if (st === 'FAIL') m[4]++;
  });
  const rows = Object.keys(map).map(function (k) { return map[k]; })
    .sort(function (a, b) { return a[0] !== b[0] ? (a[0] < b[0] ? 1 : -1) : (a[1] < b[1] ? -1 : 1); });
  let sh = ss.getSheetByName(SUMMARY_NAME);
  if (!sh) sh = ss.insertSheet(SUMMARY_NAME, 0); else sh.clear();
  sh.getRange(1, 1, 1, 6).setValues([['날짜', '형번', '입고 수량', '합격', '불합격', '리워크']])
    .setFontWeight('bold').setBackground('#dcefe9');
  sh.setFrozenRows(1);
  if (rows.length) {
    const r = sh.getRange(2, 1, rows.length, 6);
    r.setNumberFormats(rows.map(function () { return ['@', '@', '0', '0', '0', '0']; }));
    r.setValues(rows);
  }
  sh.getRange(rows.length + 3, 1).setValue('기준: 입고일별 · 입고 수량 = 처음 입고한 날에만 셈(리워크 재등록·측정 없이 다시 등록한 것 제외) · 리워크 = 재측정으로 다시 등록한 건 · 합격/불합격 = 그날 등록된 건의 판정(측정 중은 빼고 셈)');
  sh.autoResizeColumns(1, 6);
}

function xlsx_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  buildSummary_();
  SpreadsheetApp.flush();
  const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return { ok: false, msg: '엑셀을 만들지 못했습니다 (' + res.getResponseCode() + ')' };
  const today = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return { ok: true, name: today + ' 시험이력.xlsx', b64: Utilities.base64Encode(res.getBlob().getBytes()) };
}

// 편집기에서 한 번 실행: 새 권한(외부 주소 읽기) 승인 + 엑셀 만들기 확인
function checkXlsx() {
  const r = xlsx_();
  Logger.log(r.ok ? '엑셀 OK: ' + r.name + ' ' + r.b64.length + '자' : r.msg);
}

// 편집기에서 한 번 실행: 2026-12-04 한글 자판으로 들어간 로트(ㅏ → K) 바로잡기
function fixKoreanLot1204() {
  const n = SpreadsheetApp.getActiveSpreadsheet().createTextFinder('ㅏ87264700').replaceAllWith('K87264700');
  Logger.log('바꾼 칸: ' + n);
}

/* ---------- 한글 자판 상태로 들어온 코드 바로잡기 (예: K → ㅏ, RK → 가) ---------- */
const KO_KEYS = {'ㄱ':'r','ㄲ':'R','ㄳ':'rt','ㄴ':'s','ㄵ':'sw','ㄶ':'sg','ㄷ':'e','ㄸ':'E','ㄹ':'f','ㄺ':'fr','ㄻ':'fa','ㄼ':'fq','ㄽ':'ft','ㄾ':'fx','ㄿ':'fv','ㅀ':'fg','ㅁ':'a','ㅂ':'q','ㅃ':'Q','ㅄ':'qt','ㅅ':'t','ㅆ':'T','ㅇ':'d','ㅈ':'w','ㅉ':'W','ㅊ':'c','ㅋ':'z','ㅌ':'x','ㅍ':'v','ㅎ':'g','ㅏ':'k','ㅐ':'o','ㅑ':'i','ㅒ':'O','ㅓ':'j','ㅔ':'p','ㅕ':'u','ㅖ':'P','ㅗ':'h','ㅘ':'hk','ㅙ':'ho','ㅚ':'hl','ㅛ':'y','ㅜ':'n','ㅝ':'nj','ㅞ':'np','ㅟ':'nl','ㅠ':'b','ㅡ':'m','ㅢ':'ml','ㅣ':'l'};
const KO_CHO = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ';
const KO_JUNG = 'ㅏㅐㅑㅒㅓㅔㅕㅖㅗㅘㅙㅚㅛㅜㅝㅞㅟㅠㅡㅢㅣ';
const KO_JONG = ['', 'ㄱ','ㄲ','ㄳ','ㄴ','ㄵ','ㄶ','ㄷ','ㄹ','ㄺ','ㄻ','ㄼ','ㄽ','ㄾ','ㄿ','ㅀ','ㅁ','ㅂ','ㅄ','ㅅ','ㅆ','ㅇ','ㅈ','ㅊ','ㅋ','ㅌ','ㅍ','ㅎ'];
function koToEn_(s) {
  s = String(s || '');
  if (!/[ㄱ-ㅣ가-힣]/.test(s)) return s;
  let out = '';
  for (const ch of s) {
    const c = ch.charCodeAt(0);
    if (c >= 0xAC00 && c <= 0xD7A3) {
      const i = c - 0xAC00;
      out += (KO_KEYS[KO_CHO[Math.floor(i / 588)]] + KO_KEYS[KO_JUNG[Math.floor((i % 588) / 28)]] + (i % 28 ? KO_KEYS[KO_JONG[i % 28]] : '')).toUpperCase();
    } else if (KO_KEYS[ch]) out += KO_KEYS[ch].toUpperCase();
    else out += ch;
  }
  return out;
}

/* ---------- 코드 해석 · 판정 ---------- */

function parseQR_(text) {
  const s = koToEn_(text).trim().replace(/^</, '').replace(/>$/, '').trim();
  const f = s.split('$').map(function (x) { return x.trim(); });
  if (f.length < 3) return null;
  const p0 = f[0];
  const model = p0.indexOf('-') >= 0 ? p0.slice(p0.indexOf('-') + 1) : p0;
  const lot = f[2];
  if (!model || !lot) return null;
  return { raw: s, model: model, lot: lot, serial: f[3] || '' };
}

function status_(r) {
  if (r.indexOf('O') >= 0) return 'PASS';
  if (r.length >= MAX_TRIES) return 'FAIL';
  return r.length ? '재측정' : '측정대기';
}

/* ---------- 시트 읽기/쓰기 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.setFrozenRows(1);
  }
  // 머리글이 없거나 예전 버전(비고·리워크 열 없음)이면 채워 넣기
  const head = sh.getRange(1, 1, 1, HEAD.length);
  if (String(sh.getRange(1, REWORK_COL).getValue()) !== '리워크') {
    head.setValues([HEAD]).setFontWeight('bold').setBackground('#dcefe9');
    sh.getRange(2, NOTE_COL, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  }
  return sh;
}

function rowToItem_(v) {
  const results = [v[5], v[6], v[7]].map(String).filter(function (x) { return x === 'O' || x === 'X'; });
  const t = v[1] instanceof Date ? v[1].getTime() : Number(v[1]) || 0;
  return { id: String(v[0]), scannedAt: t, model: String(v[2]), lot: String(v[3]), serial: String(v[4]),
           results: results, raw: String(v[10]), note: String(v[11] || ''), rework: Number(v[12]) || 0 };
}

// 같은 코드(QR원문)로 등록된 것 중 가장 최근 회차
function latestOf_(sh, raw) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  let best = null;
  sh.getRange(2, 1, n, HEAD.length).getValues().forEach(function (v) {
    if (String(v[10]) !== raw) return;
    const it = rowToItem_(v);
    if (!best || it.rework > best.rework) best = it;
  });
  return best;
}

function readAll_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const values = sh.getRange(2, 1, n, HEAD.length).getValues();
  // 예전에 로트를 3자리로 저장한 기록은 코드 원문에서 전체 로트 번호로 고쳐 저장
  let changed = false;
  values.forEach(function (v) {
    const p = v[10] ? parseQR_(v[10]) : null;
    if (p && String(v[3]) !== p.lot) { v[3] = p.lot; changed = true; }
  });
  if (changed) {
    const lotRange = sh.getRange(2, 4, n, 1);
    lotRange.setNumberFormat('@');
    lotRange.setValues(values.map(function (v) { return [v[3]]; }));
  }
  return values
    .filter(function (v) { return v[0] !== ''; })
    .map(rowToItem_)
    .sort(function (a, b) { return b.scannedAt - a.scannedAt; });
}

/* ---------- 전체이력 (마감된 기록 모음) ---------- */

// 보관 시트 한 장의 줄들 (+ 마감 시트 이름)
function archiveRows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const w = Math.min(HEAD.length, sh.getLastColumn());
  return sh.getRange(2, 1, n, w).getValues()
    .filter(function (v) { return v[0] !== ''; })
    .map(function (v) { while (v.length < HEAD.length) v.push(''); return v.concat([sh.getName()]); });
}

function appendHistory_(hs, rows) {
  if (!rows.length) return;
  const range = hs.getRange(hs.getLastRow() + 1, 1, rows.length, HEAD.length + 1);
  range.setNumberFormats(rows.map(function () { return TEXT_FORMATS.concat(['@']); }));
  range.setValues(rows);
}

// "전체이력" 시트. 없으면 지금까지의 보관 시트를 모두 모아 처음 한 번 만든다
function historySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hs = ss.getSheetByName(HISTORY_NAME);
  if (hs) return hs;
  hs = ss.insertSheet(HISTORY_NAME, ss.getSheets().length);
  hs.setFrozenRows(1);
  hs.getRange(1, 1, 1, HEAD.length + 1).setValues([HEAD.concat(['마감'])]).setFontWeight('bold').setBackground('#dcefe9');
  const rows = [];
  ss.getSheets()
    .filter(function (s) { return s.getName().indexOf(ARCHIVE_PREFIX) === 0; })
    .sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; })
    .forEach(function (s) { archiveRows_(s).forEach(function (r) { rows.push(r); }); });
  appendHistory_(hs, rows);
  return hs;
}

function readHistory_() {
  const hs = historySheet_();
  const n = hs.getLastRow() - 1;
  if (n < 1) return [];
  return hs.getRange(2, 1, n, HEAD.length + 1).getValues()
    .filter(function (v) { return v[0] !== ''; })
    .map(function (v) { const it = rowToItem_(v); it.closed = String(v[HEAD.length] || ''); return it; })
    .sort(function (a, b) { return b.scannedAt - a.scannedAt; });
}

// 코드(QR원문)별 지난 기록 중 가장 최근 회차
function historyMap_() {
  const m = {};
  readHistory_().forEach(function (it) {
    const b = m[it.raw];
    if (!b || it.rework > b.rework || (it.rework === b.rework && it.scannedAt > b.scannedAt)) m[it.raw] = it;
  });
  return m;
}

function findRow_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function writeResults_(sh, row, results) {
  sh.getRange(row, 6, 1, 5).setValues([[results[0] || '', results[1] || '', results[2] || '', status_(results), new Date()]]);
}

// 한 건 등록 (목록은 돌려주지 않음)
// rework=true 이면 상태와 관계없이 새 회차로 다시 등록 (이전 기록은 그대로 남음)
// 지금 목록에 없어도 지난 기록(마감된 것)에 측정 기록이 있으면 회차를 하나 올려 등록
function addOne_(sh, raw, rework, hist) {
  const p = parseQR_(raw);
  if (!p) return { ok: false, msg: '코드 형식을 읽지 못했습니다: ' + String(raw || '').slice(0, 40) };
  const last = latestOf_(sh, p.raw);
  let round = 0, fromHistory = false;
  if (last) {
    if (!rework) return { ok: false, dup: true, id: last.id, canRework: true, msg: '이미 등록된 샘플입니다 (' + p.model + ' / ' + p.lot + ')' };
    round = last.rework + 1;
  } else {
    const h = hist[p.raw];
    if (h) {
      round = (h.results.length || rework) ? h.rework + 1 : h.rework;
      fromHistory = true;
    } else if (rework) {
      return { ok: false, msg: '리워크할 기존 기록이 없습니다.' };
    }
  }
  const id = round ? p.raw + '#R' + round : p.raw;
  const row = Math.max(sh.getLastRow(), 1) + 1;
  const now = new Date();
  const range = sh.getRange(row, 1, 1, HEAD.length);
  range.setNumberFormats([TEXT_FORMATS]);
  range.setValues([[id, now, p.model, p.lot, p.serial, '', '', '', status_([]), now, p.raw, '', round]]);
  const head = round ? (fromHistory ? '지난 기록 있음 → 리워크 ' + round + '회 등록: ' : '리워크 ' + round + '회 등록: ') : '등록됨: ';
  return { ok: true, id: id, rework: round, msg: head + p.model + ' / 로트 ' + p.lot };
}

function add_(raw, rework) {
  const r = addOne_(sheet_(), raw, !!rework, historyMap_());
  r.items = readAll_();
  return r;
}

// 여러 건 한 번에 등록 (사진 여러 장 선택)
function addMany_(raws) {
  const sh = sheet_();
  const hist = historyMap_();
  const results = (raws || []).map(function (raw) { return addOne_(sh, raw, false, hist); });
  const ok = results.filter(function (r) { return r.ok; }).length;
  const dup = results.filter(function (r) { return r.dup; }).length;
  return { ok: true, added: ok, dup: dup, results: results, items: readAll_() };
}

function mark_(id, value) {
  if (value !== 'O' && value !== 'X') return { ok: false, msg: 'O 또는 X만 기록할 수 있습니다.', items: readAll_() };
  const sh = sheet_();
  const row = findRow_(sh, id);
  if (row < 0) return { ok: false, msg: '샘플을 찾지 못했습니다. 다른 사람이 삭제했을 수 있습니다.', items: readAll_() };
  const item = rowToItem_(sh.getRange(row, 1, 1, HEAD.length).getValues()[0]);
  const st = status_(item.results);
  if (st === 'PASS' || st === 'FAIL') return { ok: false, msg: '이미 ' + st + ' 판정이 끝난 샘플입니다.', items: readAll_() };
  item.results.push(value);
  writeResults_(sh, row, item.results);
  return { ok: true, id: id, status: status_(item.results), tries: item.results.length, items: readAll_() };
}

function undo_(id) {
  const sh = sheet_();
  const row = findRow_(sh, id);
  if (row < 0) return { ok: false, msg: '샘플을 찾지 못했습니다.', items: readAll_() };
  const item = rowToItem_(sh.getRange(row, 1, 1, HEAD.length).getValues()[0]);
  item.results.pop();
  writeResults_(sh, row, item.results);
  return { ok: true, id: id, items: readAll_() };
}

function note_(id, text) {
  const sh = sheet_();
  const row = findRow_(sh, id);
  if (row < 0) return { ok: false, msg: '샘플을 찾지 못했습니다.', items: readAll_() };
  sh.getRange(row, NOTE_COL).setNumberFormat('@').setValue(String(text || '').slice(0, 1000));
  sh.getRange(row, 10).setValue(new Date());
  return { ok: true, id: id, items: readAll_() };
}

// 하루 마감: 지금 기록 전체를 "보관_날짜" 시트로 복사하고, "전체이력"에도 덧붙인 뒤 기록 시트를 비움
function closeDay_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return { ok: true, archived: 0, items: [] };
  const hs = historySheet_();                  // 이번 보관본을 만들기 전에 (중복 방지)
  let name = ARCHIVE_PREFIX + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd_HHmm');
  if (ss.getSheetByName(name)) name += '_' + new Date().getSeconds();
  const copy = sh.copyTo(ss).setName(name);   // 시트 맨 뒤에 보관본 추가
  appendHistory_(hs, archiveRows_(copy));
  sh.deleteRows(2, n);
  return { ok: true, archived: n, sheet: copy.getName(), items: [] };
}

function del_(id) {
  const sh = sheet_();
  const row = findRow_(sh, id);
  if (row > 0) sh.deleteRow(row);
  return { ok: true, msg: '삭제했습니다.', items: readAll_() };
}
