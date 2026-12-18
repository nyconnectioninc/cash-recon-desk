/**
 * Cash Recon Desk — fast reads from Supabase for the dashboard (Phase 2).
 *
 * The dashboard reads Daily_Log, Brinks_Raw, RQ_Raw and Brinks_Pickups from Supabase ONLY when the copy there is
 * at least as new as the Sheet. Otherwise it reads the Sheet exactly as before, so a screen is never older than the Sheet:
 *   - Script property DASH_SOURCE = SHEET              → always the Sheet (off switch)
 *   - last good sync finished > 30 min ago             → Sheet
 *   - the Sheet changed after the last good sync began  → Sheet (dashboard edit, recon run, hand edit), and a sync is
 *                                                        kicked off within a minute so the database catches up
 * Writes still go to the Sheet only (Phase 2). The recon engine never uses these functions.
 */

var DESK_SRC_CACHE_ = null;
var DESK_WRITE_ACTIONS_ = {};   // Sheet-first edit actions: none left — every dashboard edit saves to Supabase first (WriteFirst.gs)
var DESK_REQ_ = false;          // true only while serving a dashboard read (doPost); the recon engine always reads the Sheet fresh
var DESK_TAB_MEMO_ = {};
var DESK_LOCKS_MEMO_ = null;
var DESK_TAB_TTL_ = 120;        // seconds: hand edits to Users / Store Map / Config show on the dashboard within 2 min

function deskCacheable_(name) { return name === TABS.CFG || name === TABS.MAP || name === DESK.USERS; }

/** Whole-tab values for Users / Store Map / Config during dashboard reads, from a 2-minute cache (the Sheet otherwise). */
function deskTabValues_(name) {
  if (DESK_TAB_MEMO_[name]) return DESK_TAB_MEMO_[name];
  if (name !== DESK.USERS && DESK_SRC_CACHE_ && DESK_SRC_CACHE_.db) {          // Store Map / Config straight from the database
    var dv = deskTabValuesDb_(name);
    if (dv) { DESK_TAB_MEMO_[name] = dv; return dv; }
  }
  var c = CacheService.getScriptCache(), key = 'tab2:' + name, v = null, s = null;
  try { s = c.get(key); } catch (e) {}
  if (s) v = JSON.parse(s);
  else {
    var sh = ss_().getSheetByName(name);
    v = sh ? sh.getDataRange().getValues() : null;
    if (v) try { var j = JSON.stringify(v); if (j.length < 95000) c.put(key, j, DESK_TAB_TTL_); } catch (e2) {}
  }
  DESK_TAB_MEMO_[name] = v;
  return v;
}
function deskTabCacheClear_() {
  DESK_TAB_MEMO_ = {};
  try { CacheService.getScriptCache().removeAll(['tab2:' + TABS.CFG, 'tab2:' + TABS.MAP, 'tab2:' + DESK.USERS, 'tabdb:' + TABS.CFG, 'tabdb:' + TABS.MAP]); } catch (e) {}
}

/** Store Map / Config rebuilt in the Sheet's shape (header row + rows, by header name) from Supabase; 60-s cache. null on failure. */
function deskTabValuesDb_(name) {
  var def = SUPA_TABS.filter(function (d) { return d.tab === name; })[0];
  if (!def) return null;
  var c = CacheService.getScriptCache(), key = 'tabdb:' + name, s = null;
  try { s = c.get(key); } catch (e) {}
  if (s) return JSON.parse(s);
  try {
    var rows = deskSupaAll_(DESK_SRC_CACHE_.conf, def.table + '?select=' + def.cols.map(function (x) { return x[1]; }).join(',') + '&order=' + def.key.join(','));
    if (!rows.length) return null;                                    // table not filled yet → Sheet
    var v = [def.cols.map(function (x) { return x[0]; })].concat(rows.map(function (o) {
      return def.cols.map(function (x) {
        var val = o[x[1]];
        if (val === null || val === undefined) return '';
        if (x[2] === 'b') return val ? 'Y' : 'N';
        if (x[2] === 'n') return Number(val);
        return val;
      });
    }));
    try { var j = JSON.stringify(v); if (j.length < 95000) c.put(key, j, 60); } catch (e2) {}
    return v;
  } catch (e) { console.log('tab from DB failed (' + name + '): ' + e.message); return null; }
}

/** Where this request reads from: { db: true, conf, asOf } or { db: false, why }. Decided once per request. */
function deskSrc_() {
  if (DESK_SRC_CACHE_) return DESK_SRC_CACHE_;
  var src;
  try {
    // Off switch: Script property DASH_SOURCE = SHEET (not the Config tab — Config itself is read from the database).
    if (String(PropertiesService.getScriptProperties().getProperty('DASH_SOURCE') || '').toUpperCase() === 'SHEET') src = { db: false, why: 'DASH_SOURCE = SHEET' };
    else {
      var p = PropertiesService.getScriptProperties();
      var okStart = Number(p.getProperty('SUPA_OK_START') || 0), okEnd = Number(p.getProperty('SUPA_OK_END') || 0);
      // Skip the Drive "did the Sheet change?" call (~0.3 s) when a request in the last 30 s already confirmed the database was current.
      var hit = null; try { hit = CacheService.getScriptCache().get('DESK_SRC_OK'); } catch (eC) {}
      if (hit && Number(hit) === okStart && Number(p.getProperty('DESK_LAST_WRITE') || 0) <= okStart) { DESK_SRC_CACHE_ = { db: true, conf: supaConf_(), asOf: okStart }; return DESK_SRC_CACHE_; }
      var lastWrite = Number(p.getProperty('DESK_LAST_WRITE') || 0);
      var sheetAt = DriveApp.getFileById(SHEET_ID).getLastUpdated().getTime();
      if (!okEnd || Date.now() - okEnd > 30 * 60 * 1000) { src = { db: false, why: 'database sync is behind' }; deskKickSync_(); }
      else if (Math.max(sheetAt, lastWrite) > okStart) { src = { db: false, why: 'the Sheet just changed; database catching up' }; deskKickSync_(); }
      else { src = { db: true, conf: supaConf_(), asOf: okStart }; try { CacheService.getScriptCache().put('DESK_SRC_OK', String(okStart), 30); } catch (eP) {} }
    }
  } catch (e) { src = { db: false, why: 'database unavailable' }; }
  DESK_SRC_CACHE_ = src;
  return src;
}

/** Called by doPost for edit actions: reads go to the Sheet until a sync that started after this edit has finished. */
function deskMarkWrite_(action) {
  if (!DESK_WRITE_ACTIONS_[action]) return;
  DESK_REQ_ = false; deskTabCacheClear_();          // Sheet-path edits read and write the Sheet directly
  try { PropertiesService.getScriptProperties().setProperty('DESK_LAST_WRITE', String(Date.now())); deskKickSync_(); } catch (e) {}
  DESK_SRC_CACHE_ = { db: false, why: 'edit in progress' };
}

/** Run supaSyncRecent in about a minute (at most one pending). */
function deskKickSync_() {
  try {
    var c = CacheService.getScriptCache(), p = PropertiesService.getScriptProperties();
    if (c.get('SUPA_KICKED') || p.getProperty('SUPA_KICK_TRIGGER')) return;
    c.put('SUPA_KICKED', '1', 90);
    p.setProperty('SUPA_KICK_TRIGGER', ScriptApp.newTrigger('supaSyncRecent').timeBased().after(45 * 1000).create().getUniqueId());
  } catch (e) { console.log('kick failed: ' + e.message); }
}

/**
 * Rows of a tab in the Sheet's own column order (same shape readTab_ returns), from Supabase when deskSrc_() allows.
 * filter: optional PostgREST filter (e.g. 'date=gte.2026-12-01') — applied in the database; callers still filter as before.
 */
function deskReadFast_(tab, filter) {
  var src = deskSrc_();
  if (!src.db) return readTab_(tab);
  var def = SUPA_TABS.filter(function (d) { return d.tab === tab; })[0];
  if (!def) return readTab_(tab);
  var order = { daily_log: 'date,wz', brinks_raw: 'report_date,created_at,row_key', rq_raw: 'business_date,row_key',
    brinks_pickups: 'ingested,picked_at,row_key', access_requests: 'requested,row_key', store_day_locks: 'date,wz' }[def.table] || (def.key === 'hash' ? 'row_key' : def.key.join(','));
  var path = def.table + '?select=' + def.cols.map(function (c) { return c[1]; }).join(',') + '&order=' + order + (filter ? '&' + filter : '');
  try {
    return deskSupaAll_(src.conf, path).map(function (o) {
      return def.cols.map(function (c) {
        var v = o[c[1]];
        if (v === null || v === undefined) return '';
        if (c[2] === 'ts') return new Date(v);
        if (c[2] === 'n') return Number(v);
        if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T00:00:00$/.test(v)) return v.slice(0, 10);   // a date typed into a text cell
        return v;
      });
    });
  } catch (e) {
    console.log('fast read failed (' + tab + '), using Sheet: ' + e.message);
    DESK_SRC_CACHE_ = { db: false, why: 'database error' };
    return readTab_(tab);
  }
}

/** Every row of a PostgREST query: first page with an exact count, the rest fetched in parallel. */
function deskSupaAll_(conf, path) {
  var page = 1000, sep = path.indexOf('?') < 0 ? '?' : '&';
  var headers = { apikey: conf.key, 'Accept-Profile': 'recon' };
  if (/^eyJ/.test(conf.key)) headers.Authorization = 'Bearer ' + conf.key;
  var first = UrlFetchApp.fetch(conf.url + path + sep + 'limit=' + page + '&offset=0',
    { headers: Object.keys(headers).reduce(function (h, k) { h[k] = headers[k]; return h; }, { Prefer: 'count=exact' }), muteHttpExceptions: true });
  if (first.getResponseCode() >= 300) throw new Error('GET ' + path.split('?')[0] + ' → ' + first.getResponseCode() + ' ' + first.getContentText().slice(0, 200));
  var rows = JSON.parse(first.getContentText());
  var range = String(first.getHeaders()['Content-Range'] || first.getHeaders()['content-range'] || ''), total = Number(range.split('/')[1]);
  if (!(total > rows.length)) return rows;
  var reqs = [];
  for (var off = page; off < total; off += page) {
    reqs.push({ url: conf.url + path + sep + 'limit=' + page + '&offset=' + off, headers: headers, muteHttpExceptions: true });
  }
  UrlFetchApp.fetchAll(reqs).forEach(function (res) {
    if (res.getResponseCode() >= 300) throw new Error('GET page → ' + res.getResponseCode());
    rows = rows.concat(JSON.parse(res.getContentText()));
  });
  return rows;
}
