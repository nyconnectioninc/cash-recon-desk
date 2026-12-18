/**
 * Cash Recon Desk → Supabase mirror (Phase 1).
 *
 * Google Sheets stays the source of truth. This file only COPIES tabs into Supabase; it never writes to the Sheet
 * and none of the recon, email or dashboard code calls it, so if Supabase is down nothing else is affected.
 *
 * Setup (once):
 *   1. Project Settings → Script properties (you add these yourself; never paste the service key into chat or code):
 *        SUPABASE_URL          https://<project-ref>.supabase.co
 *        SUPABASE_SERVICE_KEY  <secret key (sb_secret_...)>
 *   2. Run supaSetup()  → creates two triggers: supaSyncRecent every 15 min, supaSyncAll nightly ~2 AM.
 *   3. Run supaSyncAll() once by hand for the first full backfill (re-runs itself if it nears the time limit).
 *
 * Config switches (Config tab, optional): SUPA_SYNC = OFF stops all syncing.
 */

var SUPA = {
  CHUNK: 500,                 // rows per HTTP request
  RECENT_DAYS: 45,            // (unused since change-only sync; kept for reference)
  BUDGET_MS: 5 * 60 * 1000,   // stop and resume before Apps Script's 6-minute limit
  TZ: 'America/New_York'
};

// tab → table. cols: [Sheet header, db column, type]. key: db columns that identify a row, or 'hash' (row_key = content hash).
// mode 'small' = always sent whole; 'append' = new rows each run (by row count) + whole table nightly; 'window' = recent dates.
var SUPA_TABS = [
  { tab: 'Store Map', table: 'stores', key: ['wz'], mode: 'small', cols: [
    ['WZ Store ID', 'wz', 't'], ['Store Name', 'store_name', 't'], ['Brinks ID', 'brinks_id', 't'], ['Brand', 'company', 't'],
    ['DM', 'dm', 't'], ['DM Email', 'dm_email', 't'], ['Active', 'active', 'b'], ['Notes', 'notes', 't'],
    ['Store Manager', 'sm', 't'], ['SM Email', 'sm_email', 't'], ['Brinks Store ID', 'brinks_store_id', 't'],
    ['Brinks Location Name', 'brinks_location', 't'], ['WZ Match', 'wz_match', 't'], ['RQ Code', 'rq_code', 't'],
    ['Pickup Days', 'pickup_days', 't'], ['Safe Limit', 'safe_limit', 'n'], ['Deposits At', 'deposits_at', 't'],
    ['SM Phone', 'sm_phone', 't'], ['DM Phone', 'dm_phone', 't'], ['Paused Until', 'paused_until', 'd']] },
  { tab: 'Daily_Log', table: 'daily_log', key: ['date', 'wz'], mode: 'window', dateCol: 'date', cols: [
    ['Date', 'date', 'd'], ['WZ #', 'wz', 't'], ['Store', 'store', 't'], ['Company', 'company', 't'], ['DM', 'dm', 't'],
    ['RQ Deposit', 'rq', 'n'], ['Brinks Declared', 'brinks', 'n'], ['Difference', 'diff', 'n'], ['Status', 'status', 't'],
    ['Bags', 'bags', 't'], ['Auto Notes', 'auto_notes', 't'], ['Manual Adj $', 'manual_adj', 'n'], ['Adj Reason', 'adj_reason', 't'],
    ['Adj By', 'adj_by', 't'], ['Note', 'note', 't'], ['Final Difference', 'final_diff', 'n'], ['Final Status', 'final_status', 't'],
    ['Updated', 'updated', 'ts']] },
  { tab: 'RQ_Raw', table: 'rq_raw', key: 'hash', mode: 'append', cols: [
    ['Business Date', 'business_date', 'd'], ['WZ #', 'wz', 't'], ['Location', 'location', 't'], ['Transaction #', 'txn', 't'],
    ['Created On', 'created_on', 'ts'], ['Employee', 'employee', 't'], ['Deposit', 'deposit', 'n'], ['Entered', 'entered', 'n'],
    ['Expected', 'expected', 'n'], ['Float', 'float_amt', 'n'], ['Source File', 'source_file', 't']] },
  { tab: 'Brinks_Raw', table: 'brinks_raw', key: 'hash', hashOn: ['barcode', 'business_day', 'declared', 'source_msg'], mode: 'window', dateCol: 'business_day', cols: [
    ['Barcode', 'barcode', 't'], ['Business Day', 'business_day', 'd'], ['Created At', 'created_at', 'ts'], ['Store ID', 'store_id', 't'],
    ['Location Name', 'location_name', 't'], ['Created By', 'created_by', 't'], ['Status', 'status', 't'], ['Declared', 'declared', 'n'],
    ['Verified', 'verified', 'n'], ['Variance', 'variance', 'n'], ['Comments', 'comments', 't'], ['Bag Received', 'bag_received', 't'],
    ['Assigned Date', 'assigned_date', 'd'], ['Assigned WZ', 'assigned_wz', 't'], ['Assign Note', 'assign_note', 't'],
    ['Report Date', 'report_date', 'd'], ['Source Msg', 'source_msg', 't'], ['Location #', 'location_no', 't'], ['Deposit Type', 'deposit_type', 't']] },
  { tab: 'ACH_Raw', table: 'ach_raw', key: ['key'], mode: 'append', cols: [
    ['Key', 'key', 't'], ['Business Day', 'business_day', 'd'], ['Customer', 'customer', 't'], ['Location Name', 'location_name', 't'],
    ['Bag / Device', 'bag_device', 't'], ['Created By', 'created_by', 't'], ['Activity', 'activity', 't'], ['Process Date', 'process_date', 'd'],
    ['Sent To ACH', 'sent_to_ach', 'd'], ['Amount', 'amount', 'n'], ['Source', 'source', 't'], ['Loaded', 'loaded', 'd']] },
  { tab: 'Brinks_Pickups', table: 'brinks_pickups', key: 'hash', mode: 'append', cols: [
    ['Bag', 'bag', 't'], ['Picked At', 'picked_at', 'ts'], ['Store ID', 'store_id', 't'], ['Location', 'location', 't'],
    ['Type', 'type', 't'], ['Ingested', 'ingested', 'ts']] },
  { tab: 'Deposit_Allocations', table: 'deposit_allocations', key: ['id', 'covers_date'], mode: 'small', cols: [
    ['ID', 'id', 't'], ['WZ #', 'wz', 't'], ['Kind', 'kind', 't'], ['Deposit Date', 'deposit_date', 'd'], ['Covers Date', 'covers_date', 'd'],
    ['Amount', 'amount', 'n'], ['Reason', 'reason', 't'], ['Logged By', 'logged_by', 't'], ['Logged At', 'logged_at', 'ts'], ['Status', 'status', 't']] },
  { tab: 'Store_Day_Locks', table: 'store_day_locks', key: ['date', 'wz'], mode: 'small', cols: [
    ['Date', 'date', 'd'], ['WZ', 'wz', 't'], ['Closed By', 'closed_by', 't'], ['Closed At', 'closed_at', 'ts']] },
  { tab: 'Day_Locks', table: 'day_locks', key: ['date'], mode: 'small', cols: [
    ['Date', 'date', 'd'], ['Closed By', 'closed_by', 't'], ['Closed At', 'closed_at', 'ts']] },
  { tab: 'Pending_Adjustments', table: 'pending_adjustments', key: ['id'], mode: 'small', cols: [
    ['ID', 'id', 't'], ['Date', 'date', 'd'], ['WZ #', 'wz', 't'], ['Store', 'store', 't'], ['Adjust $', 'amount', 'n'], ['Reason', 'reason', 't'],
    ['Note', 'note', 't'], ['Requested By', 'requested_by', 't'], ['Requested At', 'requested_at', 'ts'], ['Status', 'status', 't'],
    ['Decided By', 'decided_by', 't'], ['Decided At', 'decided_at', 'ts']] },
  { tab: 'Users', table: 'users', key: ['email'], mode: 'small', lower: ['email'], cols: [
    ['Email', 'email', 't'], ['Name', 'name', 't'], ['Role', 'role', 't'], ['Scope', 'scope', 't'], ['Active', 'active', 'b'],
    ['Added', 'added', 'ts'], ['Can Reopen', 'can_reopen', 'b'], ['Can Approve $1000+', 'can_approve', 'b']] },
  { tab: 'Access_Requests', table: 'access_requests', key: 'hash', hashOn: ['email', 'requested'], mode: 'small', cols: [
    ['Email', 'email', 't'], ['Name', 'name', 't'], ['Title', 'title', 't'], ['Wants', 'wants', 't'], ['Reason', 'reason', 't'],
    ['Requested', 'requested', 'ts'], ['Status', 'status', 't'], ['Decided By', 'decided_by', 't'], ['Decided At', 'decided_at', 'ts'],
    ['Role', 'role', 't'], ['Scope', 'scope', 't']] },
  { tab: 'Config', table: 'settings', key: ['key'], mode: 'small', cols: [
    ['Key', 'key', 't'], ['Value', 'value', 't'], ['What it does', 'note', 't']] },
  { tab: 'Desk_Activity', table: 'desk_activity', key: 'hash', mode: 'append', cols: [
    ['Time', 'time', 'ts'], ['User', 'user_name', 't'], ['Date', 'date', 'd'], ['WZ #', 'wz', 't'], ['Store', 'store', 't'],
    ['Change', 'change', 't'], ['Detail', 'detail', 't']] }
];

/* ---------------- entry points ---------------- */

function supaSetup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (/^supaSync(Recent|All)$/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('supaSyncRecent').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('supaSyncAll').timeBased().atHour(2).nearMinute(10).everyDays(1).inTimezone(SUPA.TZ).create();
  supaConf_(); // fails loudly here if the Script properties are missing
  return 'Supabase sync triggers set: every 15 min + nightly 2 AM';
}

/** Every 15 min: small tabs whole, new rows of raw tabs, last 14 days of Daily_Log. */
function supaSyncRecent() { return supaRun_('recent'); }

/** Nightly (and first backfill): every tab whole, removes rows deleted from the Sheet, then checks totals. */
function supaSyncAll() { return supaRun_('all'); }

/* ---------------- engine ---------------- */

function supaRun_(mode) {
  if (String((getCfg_() || {}).SUPA_SYNC || '').toUpperCase() === 'OFF') return 'SUPA_SYNC is OFF';
  // Own flag, NOT LockService: the recon engine and the dashboard API use the script lock, and this sync must never make them wait.
  var cache = CacheService.getScriptCache();
  if (cache.get('SUPA_RUNNING')) return 'previous sync still running';
  cache.put('SUPA_RUNNING', '1', 360);
  var t0 = Date.now(), props = PropertiesService.getScriptProperties(), out = [], failed = false, finished = mode !== 'all';
  supaDropKickTrigger_(props);
  if (mode === 'recent') {   // nothing changed since the last clean sync → just mark the copy as still current (≈1 s)
    try {
      var sheetAt = DriveApp.getFileById(SHEET_ID).getLastUpdated().getTime(), okStart = Number(props.getProperty('SUPA_OK_START') || 0);
      if (okStart && sheetAt <= okStart) { props.setProperty('SUPA_OK_END', String(Date.now())); cache.remove('SUPA_RUNNING'); return 'Supabase recent: no changes'; }
    } catch (e) {}
  }
  try {
    var conf = supaConf_(), ss = ss_();
    try { out.push('outbox: ' + sheetOutboxFlush_()); } catch (eF) { out.push('outbox: ' + eF.message); }   // dashboard edits reach the Sheet first
    var pendingKeys = sheetOutboxPendingKeys_(conf);
    var start = mode === 'all' ? Number(props.getProperty('SUPA_RESUME_AT') || 0) : 0;
    if (mode === 'all') supaDropResumeTrigger_(props);
    for (var i = start; i < SUPA_TABS.length; i++) {
      if (Date.now() - t0 > SUPA.BUDGET_MS) {           // out of time: resume this tab in a minute
        props.setProperty('SUPA_RESUME_AT', String(i));
        props.setProperty('SUPA_RESUME_TRIGGER', ScriptApp.newTrigger('supaSyncAll').timeBased().after(60 * 1000).create().getUniqueId());
        out.push('paused before ' + SUPA_TABS[i].tab);
        break;
      }
      out.push(supaSyncTab_(conf, ss, SUPA_TABS[i], mode, props, pendingKeys));
      if (mode === 'all' && i === SUPA_TABS.length - 1) {
        props.deleteProperty('SUPA_RESUME_AT');
        finished = true;
        out.push(supaCheck_(conf, ss));
        try {   // keep sync_log small (free-plan friendly): 30 days is plenty for troubleshooting
          var old = new Date(Date.now() - 30 * 864e5).toISOString();
          supaReq_(conf, 'delete', 'sync_log?at=lt.' + encodeURIComponent(old), undefined, { Prefer: 'return=minimal' });
        } catch (e) { console.log('sync_log trim failed: ' + e.message); }
      }
    }
  } catch (e) {
    failed = true;
    out.push('ERROR ' + e.message);
    supaAlert_('Supabase sync (' + mode + ') failed: ' + e.message);
  } finally { cache.remove('SUPA_RUNNING'); }
  if (!failed && finished) {   // the dashboard reads the database only when it is at least as new as the Sheet (FastRead.gs)
    props.setProperty('SUPA_OK_START', String(t0));
    props.setProperty('SUPA_OK_END', String(Date.now()));
  }
  var msg = 'Supabase ' + mode + ': ' + out.join(' | ') + ' (' + Math.round((Date.now() - t0) / 1000) + 's)';
  console.log(msg);
  return msg;
}

function supaSyncTab_(conf, ss, def, mode, props, pendingKeys) {
  var t0 = Date.now(), sh = ss.getSheetByName(def.tab);
  if (!sh) return def.tab + ': no tab';
  var last = sh.getLastRow(), progKey = 'SUPA_ROWS_' + def.table;
  if (last < 2) return def.tab + ': empty';
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
  var idx = def.cols.map(function (c) { return head.indexOf(c[0]); });

  var from = 2, full = mode === 'all' || def.mode === 'small';
  if (!full && def.mode === 'append') {
    from = Math.max(2, Number(props.getProperty(progKey) || 0) + 1);
    if (from > last) return def.tab + ': 0 new';
  }
  var raw = sh.getRange(from, 1, last - from + 1, head.length).getValues();
  var rows = supaRows_(def, raw, idx);

  var hashKey = 'SUPA_H_' + def.table, sent = rows;
  if (def.mode === 'window') {   // whole tab, but only the 250-row blocks whose content changed since the last sync
    var size = 250, old = JSON.parse(props.getProperty(hashKey) || '[]'), hashes = [];
    sent = [];
    for (var i = 0; i < rows.length; i += size) {
      var part = rows.slice(i, i + size), h = supaMd5_(JSON.stringify(part)).slice(0, 16);
      hashes.push(h);
      if (full || old[i / size] !== h) sent = sent.concat(part);
    }
  }
  var hold = null;
  if (pendingKeys && sheetOutboxRowKey_(def.table, {}) !== null) {   // never copy the Sheet's older version over a dashboard edit still on its way to the Sheet
    var fresh = sheetOutboxPendingKeys_(conf);                         // re-read right before writing: edits keep arriving during a sync
    if (fresh.failed) throw new Error('could not read pending dashboard edits');
    hold = fresh[def.table] || {};
    var held = 0;
    sent = sent.filter(function (r) { var k = hold[sheetOutboxRowKey_(def.table, r)]; if (k) held++; return !k; });
    if (held && hashes) hashes = [];                    // re-check those blocks next run
  }
  supaUpsert_(conf, def, sent);
  if (def.mode === 'window') props.setProperty(hashKey, JSON.stringify(hashes));   // only after the upload succeeded
  var deleted = 0;
  if (mode === 'all') deleted = supaPrune_(conf, def, rows, hold);
  if (def.mode === 'append') props.setProperty(progKey, String(last));
  supaLog_(conf, mode, def.tab, sent.length, deleted, Date.now() - t0, true, '');
  return def.tab + ': ' + sent.length + (sent.length !== rows.length ? '/' + rows.length : '') + (deleted ? ' (-' + deleted + ')' : '');
}

/** Sheet rows → objects keyed by db column. Skips blank rows; adds row_key for 'hash' tables (#n for exact repeats). */
function supaRows_(def, raw, idx) {
  var out = [], seen = {}, seenKey = {};
  raw.forEach(function (r) {
    var o = {}, any = false;
    def.cols.forEach(function (c, j) {
      var v = idx[j] < 0 ? null : supaCast_(r[idx[j]], c[2]);
      if (v !== null && v !== '') any = true;
      o[c[1]] = v;
    });
    if (!any) return;
    (def.lower || []).forEach(function (k) { if (o[k]) o[k] = String(o[k]).trim().toLowerCase(); });
    if (def.key === 'hash') {
      var basis = (def.hashOn || def.cols.map(function (c) { return c[1]; })).map(function (k) { return o[k] === null ? '' : String(o[k]); }).join('␟');
      var h = supaMd5_(basis);
      seen[h] = (seen[h] || 0) + 1;
      o.row_key = h + '#' + seen[h];
    } else {
      if (def.key.some(function (k) { return o[k] === null || o[k] === ''; })) return;   // no key = can't store
      var k = def.key.map(function (k) { return o[k]; }).join('|');
      if (seenKey[k] !== undefined) { out[seenKey[k]] = o; return; }                    // last copy in the Sheet wins
      seenKey[k] = out.length;
    }
    out.push(o);
  });
  return out;
}

function supaCast_(v, type) {
  if (v === null || v === undefined) return null;
  if (typeof v === 'string') { v = v.trim(); if (v === '') return null; }
  switch (type) {
    case 'n':
      if (typeof v === 'number') return isFinite(v) ? v : null;
      var n = Number(String(v).replace(/[$,\s]/g, '').replace(/^\((.*)\)$/, '-$1'));
      return isFinite(n) && String(v).replace(/[$,\s()\-.]/g, '') !== '' ? n : null;
    case 'b':
      if (typeof v === 'boolean') return v;
      return /^(y|yes|true|1|x|✓)$/i.test(String(v));
    case 'd': {
      var d = v instanceof Date ? v : supaParseDate_(v);
      return d ? Utilities.formatDate(d, SUPA.TZ, 'yyyy-MM-dd') : null;
    }
    case 'ts': {
      var t = v instanceof Date ? v : supaParseDate_(v);
      return t ? t.toISOString() : null;
    }
    default:
      if (v instanceof Date) { var f = Utilities.formatDate(v, SUPA.TZ, "yyyy-MM-dd'T'HH:mm:ss"); return /T00:00:00$/.test(f) ? f.slice(0, 10) : f; }
      return String(v);
  }
}

function supaParseDate_(s) {
  s = String(s).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], 12);                    // date only: noon avoids TZ day shifts
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[1] - 1, +m[2], 12);
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

/* ---------------- Supabase REST ---------------- */

function supaConf_() {
  var p = PropertiesService.getScriptProperties();
  var url = String(p.getProperty('SUPABASE_URL') || '').replace(/\/+$/, ''), key = p.getProperty('SUPABASE_SERVICE_KEY');
  if (!/^https:\/\/[a-z0-9-]+\.supabase\.co$/.test(url) || !key) throw new Error('Add SUPABASE_URL and SUPABASE_SERVICE_KEY in Project Settings → Script properties');
  return { url: url + '/rest/v1/', key: key };
}

function supaReq_(conf, method, path, body, extraHeaders) {
  var headers = { apikey: conf.key, 'Content-Profile': 'recon', 'Accept-Profile': 'recon' };
  if (/^eyJ/.test(conf.key)) headers.Authorization = 'Bearer ' + conf.key;   // legacy service_role JWT only; new sb_secret_ keys go on apikey alone
  Object.keys(extraHeaders || {}).forEach(function (k) { headers[k] = extraHeaders[k]; });
  var opt = { method: method, headers: headers, muteHttpExceptions: true, contentType: 'application/json' };
  if (body !== undefined) opt.payload = JSON.stringify(body);
  for (var attempt = 0; attempt < 3; attempt++) {
    var res = UrlFetchApp.fetch(conf.url + path, opt), code = res.getResponseCode();
    if (code < 300) return res.getContentText() ? JSON.parse(res.getContentText()) : null;
    if (code !== 429 && code < 500) throw new Error(method + ' ' + path.split('?')[0] + ' → ' + code + ' ' + res.getContentText().slice(0, 300));
    Utilities.sleep(1500 * (attempt + 1));
  }
  throw new Error(method + ' ' + path.split('?')[0] + ' → gave up after retries');
}

function supaUpsert_(conf, def, rows) {
  var conflict = def.key === 'hash' ? 'row_key' : def.key.join(',');
  var now = new Date().toISOString();
  for (var i = 0; i < rows.length; i += SUPA.CHUNK) {
    var part = rows.slice(i, i + SUPA.CHUNK).map(function (r) { r.synced_at = now; return r; });
    supaReq_(conf, 'post', def.table + '?on_conflict=' + conflict, part,
      { Prefer: 'resolution=merge-duplicates,return=minimal' });
  }
}

/** Nightly only: delete DB rows whose key is no longer in the Sheet (row deleted or edited there). */
function supaPrune_(conf, def, rows, hold) {
  var keyCols = def.key === 'hash' ? ['row_key'] : def.key;
  var keep = {};
  rows.forEach(function (r) { keep[keyCols.map(function (k) { return r[k]; }).join('|')] = 1; });
  var gone = [], page = 1000;
  for (var off = 0; ; off += page) {
    var got = supaReq_(conf, 'get', def.table + '?select=' + keyCols.join(',') + '&order=' + keyCols.join(',') + '&limit=' + page + '&offset=' + off);
    got.forEach(function (r) {
      if (keep[keyCols.map(function (k) { return r[k]; }).join('|')]) return;
      if (hold && hold[sheetOutboxRowKey_(def.table, r)]) return;      // a dashboard edit the Sheet hasn't received yet
      gone.push(r);
    });
    if (got.length < page) break;
  }
  if (gone.length > Math.max(50, rows.length * 0.2)) {      // safety: never mass-delete because of a bad read
    supaAlert_('Supabase sync skipped deleting ' + gone.length + ' rows from ' + def.table + ' (more than 20% of the table). Check the ' + def.tab + ' tab.');
    return 0;
  }
  gone.forEach(function (r) {
    var q = keyCols.map(function (k) { return k + '=eq.' + encodeURIComponent(r[k]); }).join('&');
    supaReq_(conf, 'delete', def.table + '?' + q, undefined, { Prefer: 'return=minimal' });
  });
  return gone.length;
}

function supaLog_(conf, mode, tab, sent, deleted, ms, ok, err) {
  try {
    supaReq_(conf, 'post', 'sync_log', [{ mode: mode, tab: tab, rows_sent: sent, rows_deleted: deleted, ms: ms, ok: ok, error: err || null }],
      { Prefer: 'return=minimal' });
  } catch (e) { console.log('sync_log write failed: ' + e.message); }
}

/** Nightly: Daily_Log totals by date, Sheet vs DB (last 45 days). Emails the admin on any mismatch. */
function supaCheck_(conf, ss) {
  var def = SUPA_TABS.filter(function (d) { return d.table === 'daily_log'; })[0];
  var sh = ss.getSheetByName(def.tab), v = sh.getDataRange().getValues(), head = v[0].map(String);
  var rows = supaRows_(def, v.slice(1), def.cols.map(function (c) { return head.indexOf(c[0]); }));
  var cut = Utilities.formatDate(new Date(Date.now() - 45 * 864e5), SUPA.TZ, 'yyyy-MM-dd'), sheet = {};
  rows.forEach(function (r) {
    if (r.date < cut) return;
    var s = sheet[r.date] = sheet[r.date] || { n: 0, rq: 0, brinks: 0 };
    s.n++; s.rq += r.rq || 0; s.brinks += r.brinks || 0;
  });
  var db = {};
  supaReq_(conf, 'get', 'daily_log_totals?date=gte.' + cut).forEach(function (r) { db[r.date] = r; });
  var bad = Object.keys(sheet).sort().filter(function (d) {
    var a = sheet[d], b = db[d];
    return !b || a.n !== Number(b.n) || Math.abs(a.rq - Number(b.rq)) > 0.01 || Math.abs(a.brinks - Number(b.brinks)) > 0.01;
  });
  if (bad.length) {
    supaAlert_('Supabase check: Daily_Log totals differ from the Sheet on ' + bad.length + ' day(s): ' + bad.slice(0, 10).join(', ') +
      '. The Sheet is still the source of truth; the next nightly sync usually fixes this. If it repeats, look at Run_Log.');
    return 'check: ' + bad.length + ' day(s) differ';
  }
  return 'check OK (' + Object.keys(sheet).length + ' days)';
}

function supaAlert_(msg) {
  console.log(msg);
  try { logRun('[Supabase] ' + msg); } catch (e) {}
  try {
    var to = String((getCfg_() || {}).ADMIN_EMAIL || '') || Session.getEffectiveUser().getEmail();
    var k = 'SUPA_ALERT_' + Utilities.formatDate(new Date(), SUPA.TZ, 'yyyyMMddHH'), c = CacheService.getScriptCache();
    if (c.get(k)) return;                                        // at most one alert email an hour
    c.put(k, '1', 3600);
    MailApp.sendEmail(to, 'Cash Recon: Supabase sync needs a look', msg);
  } catch (e) {}
}

/** One-off "resume in a minute" triggers stay listed after they fire; remove the last one so they never pile up. */
function supaDropResumeTrigger_(props) {
  var id = props.getProperty('SUPA_RESUME_TRIGGER');
  if (!id) return;
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getUniqueId() === id) ScriptApp.deleteTrigger(t); });
  props.deleteProperty('SUPA_RESUME_TRIGGER');
}

/** One-off "catch up now" triggers from the dashboard (FastRead.gs deskKickSync_): remove the spent one. */
function supaDropKickTrigger_(props) {
  var id = props.getProperty('SUPA_KICK_TRIGGER');
  if (!id) return;
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getUniqueId() === id) ScriptApp.deleteTrigger(t); });
  props.deleteProperty('SUPA_KICK_TRIGGER');
}

function supaMd5_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

/* ---------------- dry run (no Supabase needed) ---------------- */

/** Reads every tab and reports what WOULD be sent — row counts, rows without a key, unknown headers. Writes nothing. */
function supaDryRun() {
  var ss = ss_(), out = [];
  SUPA_TABS.forEach(function (def) {
    var sh = ss.getSheetByName(def.tab);
    if (!sh || sh.getLastRow() < 2) { out.push(def.tab + ': missing/empty'); return; }
    var v = sh.getDataRange().getValues(), head = v[0].map(function (h) { return String(h).trim(); });
    var idx = def.cols.map(function (c) { return head.indexOf(c[0]); });
    var missing = def.cols.filter(function (c, j) { return idx[j] < 0; }).map(function (c) { return c[0]; });
    var rows = supaRows_(def, v.slice(1), idx);
    out.push(def.tab + ': ' + rows.length + ' rows of ' + (v.length - 1) + (missing.length ? ' | headers not found: ' + missing.join(', ') : ''));
  });
  console.log(out.join('\n'));
  return out.join('\n');
}

/**
 * Save the Supabase secret key without the Script-properties page (read-only past 50 properties).
 * Run with the Control Sheet open: the prompt appears in the Sheet; the key goes straight to Script properties.
 */
function supaSetKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Supabase secret key',
    'Paste the secret key (starts with sb_secret_). It is saved to this project\'s Script properties and is not shown again.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var k = r.getResponseText().trim();
  if (!/^(sb_secret_|eyJ)/.test(k)) { ui.alert('That doesn\'t look like a Supabase secret key, so nothing was saved.'); return; }
  PropertiesService.getScriptProperties().setProperty('SUPABASE_SERVICE_KEY', k);
  try {
    supaReq_(supaConf_(), 'get', 'sync_log?select=id&limit=1');
    ui.alert('Saved, and Supabase answered. You can close this.');
  } catch (e) {
    ui.alert('Saved, but the test call to Supabase failed: ' + String(e.message).slice(0, 200));
  }
}
