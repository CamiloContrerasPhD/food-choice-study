/**
 * Food Choice Study — Google Apps Script backend  (v2.3, pairs with index.html CODE_VERSION 2.3.0)
 * ================================================================================================
 * PURPOSE
 *   The study page (GitHub Pages) is static: it cannot keep secrets or trust its own clock.
 *   This script is the only data store (a Google Sheet) and the only place that can verify
 *   what the browser reports. It:
 *     1. Stores one row per submission (creates new columns automatically).
 *     2. Issues a single-use session token (nonce) when a participant starts, and on
 *        submission checks it and measures elapsed time on the SERVER clock.
 *     3. Verifies the reCAPTCHA v3 token with Google and stores the score.
 *     4. Decides the final outcome (complete / filter_out) and tells the page, so the
 *        redirect to Netquest uses the verified decision.
 *     5. Answers the page's lookups: quota counts and duplicate-ticket check.
 *
 * ENDPOINTS
 *   POST <exec-url>                                -> doPost(): append row. Returns {status, filter_out, final_status}
 *   GET  <exec-url>?action=nonce                   -> {nonce}
 *   GET  <exec-url>?action=counts                  -> completes per condition (final_status = complete, non-test)
 *   GET  <exec-url>?action=ticket_exists&ticket=X  -> {exists} (any non-test row with that Respondent_Netquest_ID)
 *        (?action=checkTicket is accepted as an alias)
 *
 * ONE-TIME SETUP (see README section at the bottom of this file)
 *   - Script Properties: RECAPTCHA_SECRET = <your reCAPTCHA v3 secret key>
 *   - Adjust SHEET_ID / SHEET_NAME below.
 *   - Run setupCheck() once from the editor to grant permissions and verify the secret.
 *   - Deploy -> Manage deployments -> Edit -> New version (keeps the same /exec URL).
 */

// ── CONFIG ───────────────────────────────────────────────────────────────────────────────
const SHEET_ID   = '';            // '' => the Sheet this script is bound to
const SHEET_NAME = 'Responses';   // tab where rows are written
const NETQUEST_ID_COL = 'Respondent_Netquest_ID';
const CONDITIONS = ['control', 'information', 'nudge', 'interpretive'];

const NONCE_TTL_SEC        = 21600; // 6 h (CacheService maximum)
const REQUIRE_NONCE        = true;  // reject submissions without a valid, unused nonce
const MIN_SERVER_SECONDS   = 240;   // below this (server clock) => too fast => filter_out. Calibrate with pilot median.
const RECAPTCHA_MIN_SCORE  = 0.5;   // below this => flagged only (decision: do not block on score)
const RECAPTCHA_ACTION     = 'submit';
const EXPECTED_HOSTNAME    = 'tmolinaw-byte.github.io';

// Agent detection (v2.3). The page sends raw behaviour summaries; this decides.
//   STRONG signals (near-certain, no plausible human cause):
//     agent_canary      - followed an instruction that is hidden from people
//     superhuman_typing - median gap between keystrokes < 25 ms (people: ~100-250 ms)
//   WEAK signals (each has some human cause; they count only together):
//     low_mouse_movement, teleport_clicks, scripted_values, untrusted_events,
//     no_pointer_screens, recaptcha_low
// AGENT_FILTER_MODE: 'strong'    => filter_out on a strong signal (weak ones only flagged)
//                    'composite' => also filter_out when >= AGENT_MIN_SIGNALS weak signals coincide
//                    'off'       => flag only
// Switch to 'composite' once the pilot shows how often real respondents trip each weak signal.
const AGENT_FILTER_MODE    = 'strong';
const AGENT_MIN_SIGNALS    = 2;
const LOW_MOVES_PER_CLICK  = 3;    // mouse moves per click (mouse users only; people ~30, agents ~1)
const TELEPORT_RATIO_MAX   = 0.8;  // share of mouse clicks with no approach movement
const MIN_CLICKS_FOR_RATIO = 5;
const NO_POINTER_SCREENS   = 3;    // task screens answered with no pointer activity at all

// ── HELPERS ──────────────────────────────────────────────────────────────────────────────
function getSheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}
function headerMap_(sh) {
  const lastCol = sh.getLastColumn();
  if (lastCol === 0) return {};
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h !== '' && !(h in map)) map[h] = i; });
  return map;
}
function isTrue_(v) { return v === true || v === 'true' || v === 'TRUE' || v === 1 || v === '1'; }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function allRows_(sh) {
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

// ── NONCE (single-use session token) ─────────────────────────────────────────────────────
function issueNonce_() {
  const nonce = Utilities.getUuid();
  CacheService.getScriptCache().put('nonce_' + nonce, String(Date.now()), NONCE_TTL_SEC);
  return nonce;
}
/** Returns issue time (ms) and deletes the nonce; null if missing, expired or already used. */
function consumeNonce_(nonce) {
  if (!nonce) return null;
  const cache = CacheService.getScriptCache();
  const key = 'nonce_' + nonce;
  const issued = cache.get(key);
  if (!issued) return null;
  cache.remove(key);
  return Number(issued);
}

// ── reCAPTCHA v3 ─────────────────────────────────────────────────────────────────────────
function verifyRecaptcha_(token) {
  const out = { recaptcha_success: false, recaptcha_score: '', recaptcha_action: '',
                recaptcha_hostname: '', recaptcha_error: '' };
  const secret = PropertiesService.getScriptProperties().getProperty('RECAPTCHA_SECRET');
  if (!secret) { out.recaptcha_error = 'no_secret_configured'; return out; }
  if (!token)  { out.recaptcha_error = 'no_token'; return out; }
  try {
    const res = UrlFetchApp.fetch('https://www.google.com/recaptcha/api/siteverify', {
      method: 'post', payload: { secret: secret, response: token }, muteHttpExceptions: true,
    });
    const r = JSON.parse(res.getContentText());
    out.recaptcha_success  = r.success === true;
    out.recaptcha_score    = (typeof r.score === 'number') ? r.score : '';
    out.recaptcha_action   = r.action || '';
    out.recaptcha_hostname = r.hostname || '';
    out.recaptcha_error    = (r['error-codes'] || []).join(',');
  } catch (err) {
    out.recaptcha_error = 'verify_failed: ' + String(err);
  }
  return out;
}

// ── APPEND (doPost) ──────────────────────────────────────────────────────────────────────
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ status: 'error', message: 'bad_json' }); }

  const isTest = isTrue_(data.is_test);

  // 1) Session token: blocks direct POSTs that never loaded the page, and replays.
  const issuedAt = consumeNonce_(data.session_nonce);
  if (REQUIRE_NONCE && issuedAt === null) {
    return json_({ status: 'error', message: 'invalid_or_used_nonce' });
  }
  const serverElapsed = issuedAt ? Math.round((Date.now() - issuedAt) / 1000) : '';

  // 2) reCAPTCHA v3 (score stored; not used to block).
  const rc = verifyRecaptcha_(data.recaptcha_token);
  delete data.recaptcha_token;   // long, single-use, useless once verified
  delete data.session_nonce;

  // 3) Quality flags (for post-hoc filtering) and hard filters (for the redirect).
  const flags = [];
  const tooFast = serverElapsed !== '' && serverElapsed < MIN_SERVER_SECONDS;
  if (tooFast)                                        flags.push('too_fast_server');
  if (isTrue_(data.honeypot_filled))                  flags.push('honeypot');
  if (isTrue_(data.webdriver_flag))                   flags.push('webdriver');
  if (isTrue_(data.autotype_suspected))               flags.push('autotype');
  if (Number(data.untrusted_event_count) > 0)         flags.push('untrusted_events');
  if (Number(data.screens_without_pointer) > 0)       flags.push('screens_without_pointer');
  if (!rc.recaptcha_success)                          flags.push('recaptcha_fail');
  else if (rc.recaptcha_score !== '' && rc.recaptcha_score < RECAPTCHA_MIN_SCORE) flags.push('recaptcha_low');
  if (rc.recaptcha_action && rc.recaptcha_action !== RECAPTCHA_ACTION)          flags.push('recaptcha_action_mismatch');
  if (rc.recaptcha_hostname && rc.recaptcha_hostname !== EXPECTED_HOSTNAME)     flags.push('recaptcha_host_mismatch');
  if (data.sex_match === false || data.sex_match === 'false')                   flags.push('sex_mismatch');

  // Agent signals (v2.3).
  const canary = isTrue_(data.canary_word_hit) || isTrue_(data.canary_box_checked);
  if (canary)                                         flags.push('agent_canary');
  if (isTrue_(data.superhuman_typing))                flags.push('superhuman_typing');
  const strongAgent = canary || isTrue_(data.superhuman_typing);
  const has_ = v => v !== null && v !== undefined && v !== '';
  const weak = [];
  if (data.pointer_device === 'mouse' && has_(data.moves_per_click) &&
      Number(data.moves_per_click) < LOW_MOVES_PER_CLICK)                     weak.push('low_mouse_movement');
  if (Number(data.mouse_down_count) >= MIN_CLICKS_FOR_RATIO && has_(data.teleport_ratio) &&
      Number(data.teleport_ratio) >= TELEPORT_RATIO_MAX)                      weak.push('teleport_clicks');
  if (Number(data.untrusted_form_events) > 0)                                 weak.push('scripted_values');
  if (Number(data.untrusted_event_count) > 0)                                 weak.push('untrusted_events');
  if (Number(data.screens_without_pointer) >= NO_POINTER_SCREENS)             weak.push('no_pointer_screens');
  if (rc.recaptcha_success && rc.recaptcha_score !== '' &&
      rc.recaptcha_score < RECAPTCHA_MIN_SCORE)                               weak.push('recaptcha_low');
  weak.forEach(f => { if (flags.indexOf(f) < 0) flags.push(f); });
  const agentSuspect = strongAgent || weak.length >= AGENT_MIN_SIGNALS;
  const agentFilter  = AGENT_FILTER_MODE === 'composite' ? agentSuspect
                     : AGENT_FILTER_MODE === 'strong'    ? strongAgent
                     : false;

  const att = data.attention_check;
  const failedAttention = att !== null && att !== '' && att !== undefined && Number(att) !== 5;
  const profileFilter   = isTrue_(data.profile_filter_out);
  const hardFilter      = failedAttention || profileFilter || tooFast || agentFilter ||
                          isTrue_(data.honeypot_filled) || isTrue_(data.webdriver_flag);
  const finalStatus = hardFilter ? 'filter_out' : 'complete';

  Object.assign(data, rc, {
    server_received_at:  new Date().toISOString(),
    server_elapsed_sec:  serverElapsed,
    quality_flags:       flags.join(','),
    agent_weak_signals:  weak.length,
    agent_suspect:       agentSuspect,
    final_status:        finalStatus,
  });

  // 4) Write the row (lock only around the sheet write).
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSheet_();
    if (sh.getLastRow() === 0) sh.appendRow(Object.keys(data));
    let map = headerMap_(sh);
    const missing = Object.keys(data).filter(k => !(k in map));
    if (missing.length) {
      sh.getRange(1, sh.getLastColumn() + 1, 1, missing.length).setValues([missing]);
      map = headerMap_(sh);
    }
    const row = new Array(sh.getLastColumn()).fill('');
    Object.keys(data).forEach(k => {
      const v = data[k];
      row[map[k]] = (v === null || v === undefined) ? '' : v;
    });
    sh.appendRow(row);
  } catch (err) {
    return json_({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }

  return json_({ status: 'ok', filter_out: finalStatus === 'filter_out', final_status: finalStatus });
}

// ── LOOKUPS (doGet) ──────────────────────────────────────────────────────────────────────
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'nonce')         return json_({ nonce: issueNonce_() });
    if (p.action === 'counts')        return json_(countsByCondition_());
    // 'checkTicket' is the name used by an earlier version of the page (kept as an alias).
    if (p.action === 'ticket_exists' || p.action === 'checkTicket') return json_({ exists: ticketExists_(p.ticket) });
    return json_({ status: 'error', message: 'unknown action' });
  } catch (err) {
    return json_({ status: 'error', message: String(err) });
  }
}

/** Valid completes per condition: non-test rows whose final_status is 'complete'
 *  (rows written before v2.1 have no final_status and still count). */
function countsByCondition_() {
  const sh = getSheet_();
  const out = { control: 0, information: 0, nudge: 0, interpretive: 0 };
  const map = headerMap_(sh);
  const ci = map['condition'], ti = map['is_test'], fi = map['final_status'];
  if (ci === undefined) return out;
  allRows_(sh).forEach(r => {
    if (ti !== undefined && isTrue_(r[ti])) return;
    if (fi !== undefined && r[fi] !== '' && r[fi] !== 'complete') return;
    if (r[ci] in out) out[r[ci]] += 1;
  });
  return out;
}

/** Any non-test row (complete or filtered) with this Netquest ticket counts as "already participated". */
function ticketExists_(ticket) {
  ticket = (ticket === undefined || ticket === null) ? '' : String(ticket).trim();
  if (!ticket) return false;
  const sh = getSheet_();
  const map = headerMap_(sh);
  const ni = map[NETQUEST_ID_COL], ti = map['is_test'];
  if (ni === undefined) return false;
  return allRows_(sh).some(r => !(ti !== undefined && isTrue_(r[ti])) && String(r[ni]).trim() === ticket);
}

// ── ONE-TIME CHECK (run from the editor) ─────────────────────────────────────────────────
/** Run once after pasting: triggers the permission prompt (Sheets, Cache, external
 *  requests) and confirms the secret is configured and Google answers. */
function setupCheck() {
  const secret = PropertiesService.getScriptProperties().getProperty('RECAPTCHA_SECRET');
  Logger.log('RECAPTCHA_SECRET configured: ' + (secret ? 'yes' : 'NO — add it in Project Settings > Script Properties'));
  Logger.log('Sheet: ' + getSheet_().getName() + ' | rows: ' + getSheet_().getLastRow());
  const n = issueNonce_(); Logger.log('Nonce issue/consume OK: ' + (consumeNonce_(n) !== null));
  const rc = verifyRecaptcha_('dummy-token');   // expected: success=false, error invalid-input-response
  Logger.log('Google siteverify reachable: ' + JSON.stringify(rc));
}

/* ── README ───────────────────────────────────────────────────────────────────────────────
 * 1. Open the Apps Script project bound to the response Sheet (Sheet > Extensions > Apps Script).
 * 2. Replace the contents of Code.gs with this file. Set SHEET_NAME (and SHEET_ID if not bound).
 * 3. Project Settings (gear icon) > Script Properties > Add script property:
 *       Property: RECAPTCHA_SECRET     Value: <reCAPTCHA v3 SECRET key>   > Save.
 *    Never put the secret in index.html or in the GitHub repository.
 * 4. In the editor, select setupCheck and click Run. Accept the permission prompt.
 *    The log must show "RECAPTCHA_SECRET configured: yes" and a siteverify response.
 * 5. Deploy > Manage deployments > (existing web app) Edit > Version: New version > Deploy.
 *    The /exec URL stays the same, so index.html needs no change.
 * 6. Test: open the study URL with ?ticket=TEST1&nq_sex=1&nq_age=21 and complete it; then open
 *    the same URL again -> it must redirect to Netquest Filter Out (duplicate ticket).
 *    ?test=TESTMODE still works; its rows carry is_test = true.
 * ─────────────────────────────────────────────────────────────────────────────────────── */
