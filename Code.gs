/**
 * 인융인의 밤 입장 체크 · 판정 서버 (Google Apps Script 웹 앱)
 *
 * - 운영진 링크(#k=...)의 키가 맞을 때만 판정한다. 키는 Script Properties에만 있다.
 * - 판정: 형식 → 발급 10분 이내 → 입장 시각 → 인융대 학과코드/납부 명단 → 중복 → (미납자 대기) → 입장
 * - 중복 판정과 현황 숫자는 Script Properties(빠름)로, 시트 기록은 대기열에 넣고 1분마다 일괄 기록한다.
 *
 * Script Properties
 *   SHEET_ID         비공개 스프레드시트 ID (설정 / 명단 / 입장기록 탭)
 *   HMAC_KEY         64자리 hex. 시트 판정키(학번 HMAC) 생성용
 *   STAFF_LINK_KEY   64자리 hex. rotateStaffLink()가 만들고 endEvent()가 지운다
 */
const CFG = Object.freeze({
  tz: 'Asia/Seoul',
  ledger: '입장기록',
  qrMaxAgeSec: 600,   // 발급 후 10분 지나면 만료
  qrSkewSec: 120,     // 발급 시각이 2분 이상 미래면 거부
  label: { ok: '입장', duplicate: '중복', wait: '대기', not_member: '비대상' },
});

// ---------- 진입점 ----------
function doGet() { return json_({ status: 'denied' }); }

function doPost(e) {
  try {
    check_(e && !e.queryString && e.postData && /^(?:application\/json|text\/plain)(?:\s*;|$)/i.test(e.postData.type));
    const body = e.postData.contents;
    check_(typeof body === 'string' && body.length <= 8192);
    return json_(dispatch_(JSON.parse(body)));
  } catch (_) { return json_({ status: 'denied' }); }
}

function dispatch_(b) {
  try {
    const c = config_();
    if (b.action === 'scan')  { fields_(b, ['action', 'key', 'qr', 'device']); return scan_(c, b); }
    if (b.action === 'stats') { fields_(b, ['action', 'key']); return stats_(c, b); }
  } catch (_) { /* 상세 오류는 응답하지 않는다 */ }
  return { status: 'denied' };
}

// ---------- 공통 ----------
function check_(v) { if (!v) throw new Error('denied'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fields_(o, keys) {
  check_(o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).sort().join('|') === keys.slice().sort().join('|'));
}
function mac_(key, text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, key, Utilities.Charset.UTF_8)).replace(/=+$/, '');
}
function safeEq_(a, b) { // 길이·내용 비교 시간을 일정하게
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0;
}
function config_() {
  const props = PropertiesService.getScriptProperties();
  const sheet = props.getProperty('SHEET_ID'), key = props.getProperty('HMAC_KEY');
  check_(/^[A-Za-z0-9_-]{25,80}$/.test(sheet || '') && /^[a-f0-9]{64}$/.test(key || ''));
  return { props: props, sheet: sheet, lk: mac_(key, 'ledger|v1') };
}
function requireKey_(c, k) {
  const s = c.props.getProperty('STAFF_LINK_KEY');
  check_(/^[a-f0-9]{64}$/.test(s || '') && typeof k === 'string' && safeEq_(k, s));
}

// ---------- QR 해석 ----------
// 도서관 모바일 이용증 QR: "_KW" + 공백 + "0" + 학번(10) + 발급시각(yyyyMMddHHmmss, KST) + 숫자
// 학번 10자리를 직접 입력한 경우(수기)도 받는다.
function parseQr_(raw) {
  if (typeof raw !== 'string' || raw.length > 120) return null;
  const hand = /^(20\d{8})$/.exec(raw.trim()); if (hand) return { sid: hand[1], manual: true };
  const m = /^_KW\s*0?(\d{10})(\d{14})\d{0,10}$/.exec(raw.trim()); if (!m) return null;
  const t = m[2];
  const ms = Date.parse(t.slice(0,4)+'-'+t.slice(4,6)+'-'+t.slice(6,8)+'T'+t.slice(8,10)+':'+t.slice(10,12)+':'+t.slice(12,14)+'+09:00');
  if (!Number.isFinite(ms) || Utilities.formatDate(new Date(ms), CFG.tz, 'yyyyMMddHHmmss') !== t) return null;
  return { sid: m[1], ms: ms, issued: t.slice(8,10)+':'+t.slice(10,12) };
}
function freshness_(ms) {
  const now = Date.now();
  if (ms > now + CFG.qrSkewSec * 1000) return 'invalid';
  return now - ms > CFG.qrMaxAgeSec * 1000 ? 'expired' : '';
}
function hm_(v, fallback) {
  const s = String(v || '').trim(); if (!s) return fallback;
  const m = /^(\d{1,2}):([0-5]\d)(?::[0-5]\d)?$/.exec(s); check_(m && Number(m[1]) <= 23);
  return ('0' + m[1]).slice(-2) + ':' + m[2];
}

// ---------- 설정(학과코드·납부 명단·입장 시각): 60초 캐시 ----------
function settings_(c) {
  const cache = CacheService.getScriptCache(), hit = cache.get('ADM1:conf');
  if (hit) { const o = JSON.parse(hit); o.paidSet = new Set(o.paid); return o; }
  const ss = SpreadsheetApp.openById(c.sheet), conf = ss.getSheetByName('설정'), roster = ss.getSheetByName('명단');
  check_(conf && roster);
  const nc = Math.max(0, conf.getLastRow() - 1), nr = Math.max(0, roster.getLastRow() - 1);
  const codes = nc ? conf.getRange(2, 1, nc, 1).getDisplayValues().map(r => String(r[0]).replace(/\D/g, '')).filter(x => /^\d{3}$/.test(x)) : [];
  const paid  = nr ? roster.getRange(2, 1, nr, 1).getDisplayValues().map(r => String(r[0]).replace(/\D/g, '')).filter(x => /^\d{10}$/.test(x)) : [];
  const o = { paidAt: hm_(conf.getRange('F3').getDisplayValue(), '16:30'), unpaidAt: hm_(conf.getRange('F2').getDisplayValue(), '16:45'), codes: codes, paid: paid };
  check_(o.paidAt <= o.unpaidAt);
  try { cache.put('ADM1:conf', JSON.stringify(o), 60); } catch (_) {}
  o.paidSet = new Set(paid); return o;
}
function counts_(props) {
  try { const o = JSON.parse(props.getProperty('ADM1:cnt') || '{}'); return { entered: o.entered | 0, waiting: o.waiting | 0, duplicate: o.duplicate | 0 }; }
  catch (_) { return { entered: 0, waiting: 0, duplicate: 0 }; }
}

// ---------- 판정 ----------
function scan_(c, b) {
  requireKey_(c, b.key);
  try {
    const q = parseQr_(b.qr); if (!q) return { status: 'invalid' };
    const early = q.manual ? '' : freshness_(q.ms);
    if (early) return early === 'expired' ? { status: early, issued: q.issued } : { status: early };

    const cf = settings_(c), now = new Date(), hm = Utilities.formatDate(now, CFG.tz, 'HH:mm');
    if (hm < cf.paidAt) return { status: 'closed', open: cf.paidAt };
    const paid = cf.paidSet.has(q.sid), member = paid || cf.codes.indexOf(q.sid.slice(4, 7)) >= 0;
    const tag = mac_(c.lk, 'sid|' + q.sid), dupKey = 'ADM1:d:' + tag;

    // 중복 판정만 잠금 안에서 (속성 읽기/쓰기 몇 번 → 0.1초 수준)
    const lock = LockService.getScriptLock(); if (!lock.tryLock(10000)) return { status: 'busy' };
    let s, first = null, cnt;
    try {
      cnt = counts_(c.props);
      if (!member) s = 'not_member';
      else if ((first = c.props.getProperty(dupKey)) !== null) s = 'duplicate';
      else if (!paid && hm < cf.unpaidAt) s = 'wait';
      else s = 'ok';
      if (s === 'ok') { c.props.setProperty(dupKey, hm); cnt.entered++; }
      else if (s === 'wait') cnt.waiting++;
      else if (s === 'duplicate') cnt.duplicate++;
      c.props.setProperty('ADM1:cnt', JSON.stringify(cnt));
    } finally { lock.releaseLock(); }

    // 시트 기록은 대기열로 (flushQueue가 1분마다 일괄 기록)
    try {
      const dev = String(b.device || '').replace(/[^\w가-힣 .\-]/g, '').slice(0, 20);
      c.props.setProperty('ADM1:q:' + now.getTime() + ':' + Utilities.getUuid().slice(0, 8), JSON.stringify([
        Utilities.formatDate(now, CFG.tz, 'yyyy-MM-dd HH:mm:ss'), CFG.label[s] + (q.manual ? '(수기)' : ''),
        paid ? '납부' : '', s + ':' + tag, '', dev, q.sid]));
    } catch (_) {}

    const out = { status: s, sid: q.sid, stats: cnt };
    if (s === 'wait') out.open = cf.unpaidAt;
    if (s === 'duplicate') out.firstTime = first;
    return out;
  } catch (_) { return { status: 'error' }; }
}

// ---------- 현황·최근 기록 ----------
function queued_(props) {
  const all = props.getProperties();
  return Object.keys(all).filter(k => k.indexOf('ADM1:q:') === 0).sort()
    .map(k => { try { return { k: k, row: JSON.parse(all[k]) }; } catch (_) { return null; } }).filter(Boolean);
}
function recent_(c) {
  try {
    const item = r => ({ t: String(r[0]).slice(11, 19), r: String(r[1]).slice(0, 12), d: String(r[6]).slice(0, 12), v: String(r[5]).slice(0, 20) });
    const queued = queued_(c.props).map(x => x.row).reverse().map(item);
    let fromSheet = [];
    if (queued.length < 30) {
      const led = SpreadsheetApp.openById(c.sheet).getSheetByName(CFG.ledger), last = led.getLastRow();
      const n = Math.min(30 - queued.length, Math.max(0, last - 1));
      if (n) fromSheet = led.getRange(last - n + 1, 1, n, 7).getDisplayValues().reverse().map(item);
    }
    return queued.concat(fromSheet).slice(0, 30);
  } catch (_) { return []; }
}
function stats_(c, b) { requireKey_(c, b.key); return Object.assign({ status: 'stats', recent: recent_(c) }, counts_(c.props)); }

// ---------- 시트 기록 (트리거: 1분마다) ----------
function flushQueue() {
  const cache = CacheService.getScriptCache(); if (cache.get('ADM1:flushing')) return; cache.put('ADM1:flushing', '1', 50);
  try {
    const p = PropertiesService.getScriptProperties(), items = queued_(p); if (!items.length) return;
    const led = SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName(CFG.ledger);
    const start = led.getLastRow() + 1;
    led.getRange(start, 7, items.length, 1).setNumberFormat('@');
    led.getRange(start, 1, items.length, 7).setValues(items.map(x => x.row.map(String)));
    SpreadsheetApp.flush(); items.forEach(x => p.deleteProperty(x.k));
  } finally { cache.remove('ADM1:flushing'); }
}

// ================= 운영 도구 (편집기에서 직접 실행) =================

/** 처음 한 번: 비공개 시트에 설정 / 명단 / 입장기록 탭과 HMAC 키를 만든다. SHEET_ID를 먼저 넣어 둘 것. */
function setupSheet() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('HMAC_KEY')) p.setProperty('HMAC_KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase());
  const ss = SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
  const mk = (name, header) => { const sh = ss.getSheetByName(name) || ss.insertSheet(name); if (sh.getLastRow() === 0) { sh.appendRow(header); sh.setFrozenRows(1); } return sh; };
  const conf = mk('설정', ['학과코드', '', '', '', '항목', '값']);
  if (conf.getLastRow() === 1) {
    const codes = ['202','203','204','205','402','403','404','405','406']; // 인공지능융합대학 학과코드(학번 5~7번째 자리)
    conf.getRange(2, 1, codes.length, 1).setNumberFormat('@').setValues(codes.map(x => [x]));
    conf.getRange('E2:F3').setNumberFormat('@').setValues([['미납부자 입장 시각', '00:00'], ['납부자 입장 시각', '00:00']]);
  }
  mk('명단', ['학번']).getRange('A:A').setNumberFormat('@');
  mk(CFG.ledger, ['시각(KST)', '결과', '학생회비', '판정키(복원 불가)', '', '기기', '학번']);
  console.log('시트 준비 완료');
}
/** 운영진 링크를 새로 만든다(이전 링크는 즉시 차단). 새 링크는 실행 로그에 나온다. */
function rotateStaffLink() {
  const k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
  PropertiesService.getScriptProperties().setProperty('STAFF_LINK_KEY', k);
  console.log('운영진 링크: <GitHub Pages 주소>/#k=' + k);
}
/** 1분 주기 시트 기록 트리거 설치 */
function installFlushTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'flushQueue') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('flushQueue').timeBased().everyMinutes(1).create();
}
/** 리허설 기록·중복 판정·현황 숫자를 모두 비운다 */
function resetForEvent() {
  const p = PropertiesService.getScriptProperties();
  Object.keys(p.getProperties()).forEach(k => { if (k.indexOf('ADM1:') === 0) p.deleteProperty(k); });
  CacheService.getScriptCache().remove('ADM1:conf');
  const l = SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName(CFG.ledger);
  if (l.getLastRow() > 1) l.deleteRows(2, l.getLastRow() - 1);
  SpreadsheetApp.flush();
}
/** 리허설: 지금 바로 판정되도록 입장 시각을 00:00으로 */
function openRehearsal() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  ss.getSheetByName('설정').getRange('F2:F3').setNumberFormat('@').setValues([['00:00'], ['00:00']]);
  CacheService.getScriptCache().remove('ADM1:conf');
}
/** 행사 시작 직전(트리거로 예약 가능): 리허설 기록을 지운다 */
function startEvent() { resetForEvent(); }
/** 행사 종료: 남은 기록을 시트에 쓰고, 운영진 링크를 막고, 트리거를 지운다. 기록은 남긴다. */
function endEvent() {
  flushQueue();
  PropertiesService.getScriptProperties().deleteProperty('STAFF_LINK_KEY');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
}
