/**
 * Cash Recon Desk — edits saved to Supabase first (Phase 3, step 1: adjustments & notes).
 *
 *   dashboard edit → Supabase (instant) → recon.sheet_outbox → Google Sheet (background, ~1 min)
 *
 * Same rules as the Sheet path (note over $100, sign / split checks, $1,000+ approval, conflicts, locked days).
 * Falls back to the Sheet path (deskSaveAdjSheet_) — after flushing anything still queued — when the database copy
 * isn't current (deskSrc_), DASH_SOURCE = SHEET, or Supabase fails.
 * The queue is flushed: ~30 s after an edit, at the start of every sync, and at the start of runDaily (recon engine).
 */

/** Dispatcher: every adjustment / note save (and approvals, via deskDecideAdj_) comes through here. */
function deskSaveAdj_(me, b, approved) {
  var src = deskSrc_();
  if (src.db) {
    try { return deskSaveAdjDb_(me, b, approved, src.conf); }
    catch (e) { console.log('DB save failed, using Sheet: ' + e.message); }
  }
  try { sheetOutboxFlush_(); } catch (e2) {}                   // never let an older queued edit land on top of this one
  var res = deskSaveAdjSheet_(me, b, approved);
  try { PropertiesService.getScriptProperties().setProperty('DESK_LAST_WRITE', String(Date.now())); deskKickSync_(); } catch (e3) {}
  return res;
}

function deskSaveAdjDb_(me, b, approved, conf) {
  if (!me.canEdit) return { ok: false, error: 'read_only' };
  var date = String(b.date || ''), wz = String(b.wz || ''), ack = b.ack || [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !wz) return { ok: false, error: 'not_found' };
  var adj = b.adj === '' || b.adj === null || b.adj === undefined ? '' : Number(b.adj);
  if (adj !== '' && (isNaN(adj) || Math.abs(adj) > 100000)) return { ok: false, error: 'bad_amount' };
  var reason = String(b.reason || '').trim().slice(0, 200), note = String(b.note || '').trim().slice(0, 1000);
  if (adj !== '' && adj !== 0 && !reason) return { ok: false, error: 'reason_required' };
  if (desk2Locks_()[date]) return { ok: false, error: 'day_locked' };

  var q = 'daily_log?date=eq.' + date + '&wz=eq.' + encodeURIComponent(wz);
  var got = supaReq_(conf, 'get', q + '&select=*');
  if (!got || !got.length) throw new Error('row not in database');   // → Sheet path
  var o = got[0], cur = deskRow_(deskDbLogArr_(o)), v = deskDbLogArr_(o);

  if (b.prev && !approved) {
    var same = function (x, y) { return String(x === '' || x === null || x === undefined ? '' : x).trim() === String(y === '' || y === null || y === undefined ? '' : y).trim(); };
    var pa = b.prev.adj === '' || b.prev.adj === null || b.prev.adj === undefined ? '' : Number(b.prev.adj);
    if (!same(pa, cur.adj) || !same(b.prev.reason, cur.adjReason) || !same(b.prev.note, cur.note))
      return { ok: false, error: 'conflict', by: cur.adjBy, row: cur };
  }
  var a = adj === '' ? 0 : adj, changed = round2_(a) !== round2_(cur.adj === '' ? 0 : cur.adj);
  if (changed && !approved) {
    var tolC = Number(getCfg_().TOLERANCE) || 5, diff = Number(v[7]) || 0;
    if (Math.abs(a) > ADJ_RULES.NOTE_OVER && !note) return { ok: false, error: 'note_required' };
    if (a && Math.abs(diff + a) > Math.abs(diff) + tolC && ack.indexOf('sign') < 0)
      return { ok: false, error: 'wrong_sign', suggest: round2_(-diff) };
    if (a && (Math.abs(a) > ADJ_RULES.SPLIT_OVER || /late|drop|combined|several days|multiple days/i.test(reason)) && ack.indexOf('split') < 0)
      return { ok: false, error: 'use_split' };
    if (!me.canApprove && Math.abs(a) > ADJ_RULES.APPROVAL_OVER) {
      // Approval requests stay on the Sheet path (rare): Pending_Adjustments tab + admin email, exactly as before.
      return deskSaveAdjSheet_(me, b, approved);
    }
  }
  var tol = Number(getCfg_().TOLERANCE) || 5, base = String(v[8]), fd = round2_((Number(v[7]) || 0) + a);
  var fs = a ? (Math.abs(fd) <= tol ? 'RESOLVED (manual)' : base + ' (adj)')
             : (/late drop/.test(String(v[16])) ? String(v[16]) : base);
  if (!a && /late drop/.test(String(v[16]))) fd = Number(v[15]) || 0;
  var by = approved ? approved.by : me.name, now = new Date();
  var cells = [adj === 0 ? '' : adj, reason, by, note, fd, fs, now.toISOString()];

  // 1) the database (what every screen reads) — guarded on the row not having changed under us
  var patch = { manual_adj: cells[0] === '' ? null : cells[0], adj_reason: reason || null, adj_by: by || null, note: note || null,
    final_diff: fd, final_status: fs, updated: cells[6], synced_at: cells[6] };
  var guard = '&manual_adj=' + (o.manual_adj === null ? 'is.null' : 'eq.' + o.manual_adj);
  var upd = supaReq_(conf, 'patch', q + guard, patch, { Prefer: 'return=representation' });
  if (!upd || !upd.length) return { ok: false, error: 'conflict', by: cur.adjBy, row: cur };
  // 2) the queue to the Sheet (Daily_Log columns L:R + the Desk_Activity line)
  var change = adj !== '' && adj !== 0 ? 'Adjustment ' + money_(adj) + (approved ? ' (approved)' : '') : 'Note';
  supaReq_(conf, 'post', 'sheet_outbox', [{ kind: 'log_user', key: date + '|' + wz,
    payload: { date: date, wz: wz, cells: cells,
      activity: [now.toISOString(), me.name + ' <' + me.email + '>', date, wz, String(v[2]), change, [reason, note].filter(String).join(' — ').slice(0, 500)] } }],
    { Prefer: 'return=minimal' });
  sheetOutboxKick_();
  return { ok: true, row: deskRow_(deskDbLogArr_(upd[0])) };
}

/** A daily_log row from Supabase → the Sheet's 18-column array (what deskRow_ reads). */
function deskDbLogArr_(o) {
  var def = SUPA_TABS.filter(function (d) { return d.table === 'daily_log'; })[0];
  return def.cols.map(function (c) {
    var x = o[c[1]];
    if (x === null || x === undefined) return '';
    if (c[2] === 'ts') return new Date(x);
    if (c[2] === 'n') return Number(x);
    return x;
  });
}

/* ---------------- queue → Sheet ---------------- */

/** Write every queued edit into the Sheet. Safe to call any time; holds the script lock while writing. */
function sheetOutboxFlush_() {
  var conf; try { conf = supaConf_(); } catch (e) { return 'no database'; }
  var items = supaReq_(conf, 'get', 'sheet_outbox?done_at=is.null&order=id&limit=500');
  if (!items || !items.length) return 'nothing queued';
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { sheetOutboxKick_(); return 'busy — retry queued'; }
  var props = PropertiesService.getScriptProperties(), done = [], failed = [];
  try {
    var sheetAtBefore = DriveApp.getFileById(SHEET_ID).getLastUpdated().getTime(), okStart = Number(props.getProperty('SUPA_OK_START') || 0);
    var sh = sheet_(TABS.LOG, LOG_HEADERS), v = sh.getDataRange().getValues(), idx = {};
    for (var i = 1; i < v.length; i++) idx[normDate_(v[i][0]) + '|' + String(v[i][1])] = i;
    var act = ss_().getSheetByName(DESK.ACT), actRows = [];
    items.forEach(function (it) {
      try {
        if (it.kind === 'log_user') {
          var p = it.payload, r = idx[p.date + '|' + p.wz];
          if (r === undefined) throw new Error('row ' + it.key + ' not in Daily_Log');
          var c = p.cells.slice();
          c[6] = new Date(c[6]);
          sh.getRange(r + 1, 12, 1, 7).setValues([c]);
          if (p.activity) { var a = p.activity.slice(); a[0] = new Date(a[0]); actRows.push(a); }
        } else throw new Error('unknown kind ' + it.kind);
        done.push(it.id);
      } catch (e) { failed.push({ id: it.id, attempts: (it.attempts || 0) + 1, error: String(e.message).slice(0, 300) }); }
    });
    if (act && actRows.length) act.getRange(act.getLastRow() + 1, 1, actRows.length, 7).setValues(actRows);
    SpreadsheetApp.flush();
    if (done.length) supaReq_(conf, 'patch', 'sheet_outbox?id=in.(' + done.join(',') + ')', { done_at: new Date().toISOString() }, { Prefer: 'return=minimal' });
    failed.forEach(function (f) { supaReq_(conf, 'patch', 'sheet_outbox?id=eq.' + f.id, { attempts: f.attempts, error: f.error }, { Prefer: 'return=minimal' }); });
    // The Sheet was current before and we only wrote what the database already holds → still current.
    if (okStart && sheetAtBefore <= okStart && !failed.length) props.setProperty('SUPA_OK_START', String(Date.now() + 3000));
  } finally { lock.releaseLock(); }
  if (failed.length) {
    if (failed.some(function (f) { return f.attempts >= 3; }))
      supaAlert_('Cash Recon: ' + failed.length + ' dashboard edit(s) could not be copied to the Sheet. First error: ' + failed[0].error);
    sheetOutboxKick_();
  }
  return 'flushed ' + done.length + (failed.length ? ', failed ' + failed.length : '');
}

/** Trigger target. */
function sheetOutboxRun() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('OUTBOX_TRIGGER');
  if (id) { ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getUniqueId() === id) ScriptApp.deleteTrigger(t); }); p.deleteProperty('OUTBOX_TRIGGER'); }
  console.log(sheetOutboxFlush_());
}

/** Flush in ~30 s (at most one pending). */
function sheetOutboxKick_() {
  try {
    var p = PropertiesService.getScriptProperties();
    if (p.getProperty('OUTBOX_TRIGGER')) return;
    p.setProperty('OUTBOX_TRIGGER', ScriptApp.newTrigger('sheetOutboxRun').timeBased().after(30 * 1000).create().getUniqueId());
  } catch (e) { console.log('outbox kick failed: ' + e.message); }
}

/** Daily_Log keys ("date|wz") with edits still waiting for the Sheet — the Sheet→DB sync must not overwrite them. */
function sheetOutboxPendingKeys_(conf) {
  var out = {};
  try { (supaReq_(conf, 'get', 'sheet_outbox?done_at=is.null&kind=eq.log_user&select=key&limit=5000') || []).forEach(function (r) { out[r.key] = 1; }); } catch (e) {}
  return out;
}
