/**
 * Cash Recon Desk — fast reads from Supabase for the dashboard (Phase 2).
 *
 * The dashboard reads Daily_Log, Brinks_Raw, RQ_Raw and Brinks_Pickups from Supabase ONLY when the copy there is
 * at least as new as the Sheet. Otherwise it reads the Sheet exactly as before, so a screen is never older than the Sheet:
 *   - Config DASH_SOURCE = SHEET                       → always the Sheet (off switch)
 *   - last good sync finished > 30 min ago             → Sheet
 *   - the Sheet changed after the last good sync began  → Sheet (dashboard edit, recon run, hand edit), and a sync is
 *                                                        kicked off within a minute so the database catches up
 * Writes still go to the Sheet only (Phase 2). The recon engine never uses these functions.
 */

var DESK_SRC_CACHE_ = null;
var DESK_WRITE_ACTIONS_ = { saveUser: 1,   // saveAdj / decideAdj now save to Supabase first (WriteFirst.gs)
   allocate: 1, undoAlloc: 1, lockDay: 1, settings: 1, saveStore: 1, decide: 1 };

/** Where this request reads from: { db: true, conf, asOf } or { db: false, why }. Decided once per request. */
function deskSrc_() {
  if (DESK_SRC_CACHE_) return DESK_SRC_CACHE_;
  var src;
  try {
    if (String(getCfg_().DASH_SOURCE || '').toUpperCase() === 'SHEET') src = { db: false, why: 'DASH_SOURCE = SHEET' };
    else {
      var p = PropertiesService.getScriptProperties();
      var okStart = Number(p.getProperty('SUPA_OK_START') || 0), okEnd = Number(p.getProperty('SUPA_OK_END') || 0);
      var lastWrite = Number(p.getProperty('DESK_LAST_WRITE') || 0);
      var sheetAt = DriveApp.getFileById(SHEET_ID).getLastUpdated().getTime();
      if (!okEnd || Date.now() - okEnd > 30 * 60 * 1000) { src = { db: false, why: 'database sync is behind' }; deskKickSync_(); }
      else if (Math.max(sheetAt, lastWrite) > okStart) { src = { db: false, why: 'the Sheet just changed; database catching up' }; deskKickSync_(); }
      else src = { db: true, conf: supaConf_(), asOf: okStart };
    }
  } catch (e) { src = { db: false, why: 'database unavailable' }; }
  DESK_SRC_CACHE_ = src;
  return src;
}

/** Called by doPost for edit actions: reads go to the Sheet until a sync that started after this edit has finished. */
function deskMarkWrite_(action) {
  if (!DESK_WRITE_ACTIONS_[action]) return;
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
    brinks_pickups: 'ingested,picked_at,row_key' }[def.table] || (def.key === 'hash' ? 'row_key' : def.key.join(','));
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
