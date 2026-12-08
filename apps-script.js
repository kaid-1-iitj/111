/**
 * Google Apps Script — Sadhana Tracker (canonical backend)
 *
 * SETUP / REDEPLOY (do this whenever you change this code):
 *  1. Open your Apps Script project (script.google.com).
 *  2. Replace ALL the code in Code.gs with this entire file.
 *  3. Run setupSheet() once  (function dropdown → setupSheet → Run → allow).
 *  4. Deploy → Manage deployments → ✏️ edit the active deployment →
 *       Version: "New version" → Deploy.
 *     ⚠️ Just saving (Ctrl+S) does NOT update the live /exec URL.
 *        You MUST pick "New version" or the old code keeps running.
 *  5. The /exec URL stays the same after a "New version" redeploy — no need
 *     to touch index.html. (Only a brand-new deployment changes the URL.)
 *
 * Sheet "111" columns:  A=Date(text)  B=Cycles  C=Shambhavi  D=Bhuta  E=Devi  F=Restored
 *   Restored = comma list of practices repaired with a ticket, e.g. "shambhavi,devi"
 * Sheet "Tickets" columns:  A=Id  B=Practice  C=BoughtOn  D=UsedFor  E=UsedAt
 * Sheet "Push" columns:  A=Endpoint  B=Subscription(JSON)  C=Added
 *
 * Daily 11:00 reminder (Web Push): store keys with setVapid_(), then run installTrigger() once.
 */

const SHEET_ID       = '1c3-6c4X9d5wWWe0d9rnwz7R_e-WYDJmpbDN6pPGgN1U';
const SHEET_NAME     = '111';
const TICKETS_SHEET  = 'Tickets';

/* ---------- READ: every logged day + every ticket ---------- */
function doGet(e) {
  try {
    const sheet = getSheet_();
    const last  = sheet.getLastRow();
    let data = [];

    if (last > 1) {
      // getDisplayValues keeps the date column as the exact text shown in the
      // cell ("2026-06-10") so there is never any timezone shifting.
      const rows = sheet.getRange(2, 1, last - 1, 6).getDisplayValues();
      data = rows
        .filter(r => String(r[0]).trim() !== '')
        .map(r => [
          String(r[0]).trim(),                                    // date  "YYYY-MM-DD"
          Number(r[1]) || 0,                                      // cycles 0–3
          r[2] === true || String(r[2]).toUpperCase() === 'TRUE', // shambhavi
          r[3] === true || String(r[3]).toUpperCase() === 'TRUE', // bhuta
          r[4] === true || String(r[4]).toUpperCase() === 'TRUE', // devi
          String(r[5] || '').trim(),                              // restored (csv)
        ]);
    }

    return json({ success: true, data, tickets: readTickets_() });
  } catch (err) {
    return json({ success: false, error: err.toString(), data: [], tickets: [] });
  }
}

/* ---------- WRITE: upsert one day, or one ticket ---------- */
function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.action === 'ticket') return saveTicket_(p);
    if (p.action === 'push-sub')  return savePushSub_(p.sub);
    if (p.action === 'push-test') return json(sendPush_(p.sub));
    return saveDay_(p);
  } catch (err) {
    return json({ success: false, error: err.toString() });
  }
}

function saveDay_(p) {
  const date      = String(p.date || '').trim();
  const cycles    = Number(p.cycles != null ? p.cycles : p.surya_cycles) || 0;
  const shambhavi = p.shambhavi === true || String(p.shambhavi).toUpperCase() === 'TRUE';
  const bhuta     = p.bhuta     === true || String(p.bhuta).toUpperCase()     === 'TRUE';
  const devi      = p.devi      === true || String(p.devi).toUpperCase()      === 'TRUE';
  const restored  = Array.isArray(p.restored) ? p.restored.join(',') : String(p.restored || '');

  if (!date) return json({ success: false, error: 'Missing date' });

  const sheet = getSheet_();
  sheet.getRange('A:A').setNumberFormat('@');  // keep dates as plain text

  const rowIdx = findRow_(sheet, date);
  const row = [date, cycles, shambhavi, bhuta, devi, restored];
  if (rowIdx === -1) sheet.appendRow(row);
  else sheet.getRange(rowIdx, 1, 1, 6).setValues([row]);

  return json({ success: true, date: date });
}

function saveTicket_(p) {
  const id = String(p.id || '').trim();
  if (!id) return json({ success: false, error: 'Missing ticket id' });

  const sheet = getTicketsSheet_();
  const rowIdx = findRow_(sheet, id);
  const row = [id, p.practice || '', p.boughtOn || '', p.usedFor || '', p.usedAt || ''];
  if (rowIdx === -1) sheet.appendRow(row);
  else sheet.getRange(rowIdx, 1, 1, 5).setValues([row]);

  return json({ success: true, id: id });
}

function readTickets_() {
  const sheet = getTicketsSheet_();
  const last  = sheet.getLastRow();
  if (last <= 1) return [];
  return sheet.getRange(2, 1, last - 1, 5).getDisplayValues()
    .filter(r => String(r[0]).trim() !== '')
    .map(r => ({
      id:       String(r[0]).trim(),
      practice: String(r[1]).trim(),
      boughtOn: String(r[2]).trim(),
      usedFor:  String(r[3]).trim() || null,
      usedAt:   String(r[4]).trim() || null,
    }));
}

/* ============================================================
   WEB PUSH — daily 11:00 (IST) reminder to log, no payload needed.
   Keys live in Script Properties (VAPID_D, VAPID_PUB), never in code.
   ============================================================ */
const PUSH_SHEET = 'Push';
const APP_URL    = 'https://kaid-1-iitj.github.io/111/';
const TZ         = 'Asia/Kolkata';
const REMIND_AT  = '11:00';          // HH:mm in TZ
const REMIND_END = '11:10';          // give up if the trigger was delayed past this

/** Run once: stores the VAPID keys (private key d + public key, both base64url). */
function setVapid_(d, pub) {
  PropertiesService.getScriptProperties().setProperties({ VAPID_D: d, VAPID_PUB: pub });
}

/** Run once: a one-minute ticker that fires the reminder at 11:00. */
function installTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'tick').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(1).create();
}

function tick() {
  const now  = new Date();
  const hhmm = Utilities.formatDate(now, TZ, 'HH:mm');
  if (hhmm < REMIND_AT || hhmm > REMIND_END) return;
  const today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('lastReminder') === today) return;
  props.setProperty('lastReminder', today);
  if (isLogged_(today)) return;            // already logged → stay quiet
  sendAll_();
}

function isLogged_(date) {
  const sheet = getSheet_();
  const row = findRow_(sheet, date);
  if (row === -1) return false;
  const v = sheet.getRange(row, 2, 1, 4).getDisplayValues()[0];
  return Number(v[0]) > 0 || v.slice(1).some(x => String(x).toUpperCase() === 'TRUE');
}

function getPushSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(PUSH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PUSH_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['Endpoint', 'Subscription', 'Added']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function savePushSub_(sub) {
  if (!sub || !sub.endpoint) return json({ success: false, error: 'Missing subscription' });
  const sh = getPushSheet_();
  if (findRow_(sh, sub.endpoint) === -1) sh.appendRow([sub.endpoint, JSON.stringify(sub), new Date()]);
  return json({ success: true });
}

function sendAll_() {
  const sh = getPushSheet_();
  const last = sh.getLastRow();
  if (last <= 1) return;
  const rows = sh.getRange(2, 1, last - 1, 2).getValues();
  const dead = [];
  rows.forEach((r, i) => {
    let sub; try { sub = JSON.parse(r[1]); } catch (e) { return; }
    const res = sendPush_(sub);
    if (res.code === 404 || res.code === 410) dead.push(i + 2);
  });
  dead.reverse().forEach(n => sh.deleteRow(n));   // expired subscriptions
}

/** One empty Web Push (the service worker shows the fixed "log your sadhana" notification). */
function sendPush_(sub) {
  try {
    const props = PropertiesService.getScriptProperties();
    const jwt = vapidJwt_(sub.endpoint, props.getProperty('VAPID_D'));
    const res = UrlFetchApp.fetch(sub.endpoint, {
      method: 'post',
      payload: '',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'vapid t=' + jwt + ', k=' + props.getProperty('VAPID_PUB'),
        TTL: '7200',
        Urgency: 'high',
      },
    });
    return { success: res.getResponseCode() < 300, code: res.getResponseCode() };
  } catch (err) {
    return { success: false, error: String(err) };
  }
}

/* ---------- VAPID JWT (ES256 over P-256, pure BigInt) ---------- */
function b64u_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function utf8_(s) { return Utilities.newBlob(s).getBytes(); }
function u8_(a) { return Array.prototype.map.call(a, b => b & 255); }
function s8_(a) { return Array.prototype.map.call(a, b => (b << 24) >> 24); }
function unb64u_(s) { while (s.length % 4) s += '='; return u8_(Utilities.base64DecodeWebSafe(s)); }

function vapidJwt_(endpoint, dB64) {
  const aud  = endpoint.match(/^(https:\/\/[^\/]+)/)[1];
  const head = b64u_(utf8_(JSON.stringify({ typ: 'JWT', alg: 'ES256' })));
  const body = b64u_(utf8_(JSON.stringify({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: APP_URL })));
  const input = head + '.' + body;
  const sig = ecdsaSign_(input, bytesToBig_(unb64u_(dB64)));
  return input + '.' + b64u_(s8_(sig));
}

const P256 = {
  p:  BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  n:  BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  gx: BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
  gy: BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5'),
};

function bytesToBig_(b) { let x = BigInt(0); b.forEach(v => { x = (x << BigInt(8)) | BigInt(v); }); return x; }
function bigToBytes_(x, len) {
  const out = [];
  for (let i = 0; i < len; i++) { out.unshift(Number(x & BigInt(255))); x >>= BigInt(8); }
  return out;
}
function mod_(a, m) { const r = a % m; return r >= BigInt(0) ? r : r + m; }
function inv_(a, m) {
  let r0 = mod_(a, m), r1 = m, s0 = BigInt(1), s1 = BigInt(0);
  while (r1 !== BigInt(0)) {
    const q = r0 / r1;
    const r2 = r0 - q * r1; r0 = r1; r1 = r2;
    const s2 = s0 - q * s1; s0 = s1; s1 = s2;
  }
  return mod_(s0, m);
}
// affine points are [x, y]; null is the point at infinity
function pAdd_(a, b) {
  const p = P256.p;
  if (!a) return b;
  if (!b) return a;
  let l;
  if (a[0] === b[0]) {
    if (mod_(a[1] + b[1], p) === BigInt(0)) return null;
    l = mod_((BigInt(3) * a[0] * a[0] - BigInt(3)) * inv_(BigInt(2) * a[1], p), p);   // curve a = -3
  } else {
    l = mod_((b[1] - a[1]) * inv_(b[0] - a[0], p), p);
  }
  const x = mod_(l * l - a[0] - b[0], p);
  return [x, mod_(l * (a[0] - x) - a[1], p)];
}
function pMul_(k, pt) {
  let r = null, q = pt;
  while (k > BigInt(0)) {
    if (k & BigInt(1)) r = pAdd_(r, q);
    q = pAdd_(q, q);
    k >>= BigInt(1);
  }
  return r;
}
function hmac_(key, data) { return u8_(Utilities.computeHmacSha256Signature(s8_(data), s8_(key))); }

// RFC 6979 deterministic nonce (SHA-256 / P-256)
function nonce_(d, h) {
  const n = P256.n, x = bigToBytes_(d, 32), h1 = bigToBytes_(mod_(bytesToBig_(h), n), 32);
  let V = Array(32).fill(1), K = Array(32).fill(0);
  K = hmac_(K, V.concat([0], x, h1)); V = hmac_(K, V);
  K = hmac_(K, V.concat([1], x, h1)); V = hmac_(K, V);
  for (;;) {
    V = hmac_(K, V);
    const k = bytesToBig_(V);
    if (k > BigInt(0) && k < n) return k;
    K = hmac_(K, V.concat([0])); V = hmac_(K, V);
  }
}

function ecdsaSign_(message, d) {
  const n = P256.n;
  const h = u8_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, message));
  const z = bytesToBig_(h);
  const k = nonce_(d, h);
  const r = mod_(pMul_(k, [P256.gx, P256.gy])[0], n);
  const s = mod_(inv_(k, n) * (z + r * d), n);
  return bigToBytes_(r, 32).concat(bigToBytes_(s, 32));
}

/* ---------- helpers ---------- */
function findRow_(sheet, key) {
  const last = sheet.getLastRow();
  if (last <= 1) return -1;
  const keys = sheet.getRange(2, 1, last - 1, 1).getDisplayValues().flat();
  const found = keys.findIndex(k => String(k).trim() === key);
  return found === -1 ? -1 : found + 2;
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

function getTicketsSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(TICKETS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(TICKETS_SHEET);
    sheet.getRange(1, 1, 1, 5).setValues([['Id', 'Practice', 'Bought On', 'Used For', 'Used At']]);
    sheet.getRange('A:E').setNumberFormat('@');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Run once: create headers and set the date column to plain text. */
function setupSheet() {
  const sheet = getSheet_();
  sheet.getRange(1, 1, 1, 6).setValues([[
    'Date', 'Surya Kriya Cycles', 'Shambhavi', 'Bhuta Shuddhi', 'Devi Sadhana', 'Restored'
  ]]);
  sheet.getRange(1, 1, 1, 6)
    .setFontWeight('bold').setBackground('#EC671B').setFontColor('#FFFFFF');
  sheet.getRange('A:A').setNumberFormat('@');   // dates stored as text
  sheet.setColumnWidth(1, 120);
  sheet.setFrozenRows(1);
  getTicketsSheet_();
  Logger.log('Setup complete. Now Deploy → Manage deployments → New version.');
}
