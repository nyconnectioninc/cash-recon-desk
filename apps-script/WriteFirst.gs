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
  if (deskLockedFor_(date, wz)) return { ok: false, error: 'day_locked' };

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
      return deskViaSheet_(function () { return deskSaveAdjSheet_(me, b, approved); });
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
    var act = ss_().getSheetByName(DESK.ACT), actRows = [], allocAdd = [];
    items.forEach(function (it) {
      try {
        if (it.kind === 'log_user') {
          var p = it.payload, r = idx[p.date + '|' + p.wz];
          if (r === undefined) throw new Error('row ' + it.key + ' not in Daily_Log');
          var c = p.cells.slice();
          c[6] = new Date(c[6]);
          sh.getRange(r + 1, 12, 1, 7).setValues([c]);
        } else if (it.kind === 'log_set') {                     // allocations / undo: some of columns L:R
          var p = it.payload, r = idx[p.date + '|' + p.wz];
          if (r === undefined) throw new Error('row ' + it.key + ' not in Daily_Log');
          Object.keys(p.set).forEach(function (col) {
            var val = p.set[col]; if (Number(col) === 18) val = new Date(val);
            sh.getRange(r + 1, Number(col)).setValue(val);
          });
        } else if (it.kind === 'alloc_add') {
          var row = it.payload.row.slice(); row[8] = new Date(row[8]);
          allocAdd.push(row);
        } else if (it.kind === 'alloc_undo') {
          var al = desk2Tab_(DESK2.ALLOC, DESK2.ALLOC_H), av = al.getDataRange().getValues();
          for (var k = 1; k < av.length; k++) if (String(av[k][0]) === it.payload.id && String(av[k][9]) !== 'Undone') al.getRange(k + 1, 10).setValue('Undone');
          allocAdd.forEach(function (x) { if (String(x[0]) === it.payload.id) x[9] = 'Undone'; });   // added in this same batch
        } else if (it.kind === 'pending_status') {
          var ps = ss_().getSheetByName(ADJ_RULES.PENDING), pv = ps ? ps.getDataRange().getValues() : [], hit = false;
          for (var q = 1; q < pv.length; q++) if (String(pv[q][0]) === it.payload.id) { ps.getRange(q + 1, 10, 1, 3).setValues([[it.payload.status, it.payload.by, new Date(it.payload.at)]]); hit = true; }
          if (!hit) throw new Error('request ' + it.key + ' not in Pending_Adjustments');
        } else if (it.kind === 'slock_add' || it.kind === 'slock_del') {
          var sl = desk2Tab_(DESK_SLOCK_TAB_, DESK_SLOCK_H_), sv = sl.getDataRange().getValues(), shere = false;
          for (var y = sv.length - 1; y >= 1; y--) if (normDate_(sv[y][0]) === it.payload.date && String(sv[y][1]) === it.payload.wz) {
            if (it.kind === 'slock_del') sl.deleteRow(y + 1); else shere = true;
          }
          if (it.kind === 'slock_add' && !shere) sl.appendRow([it.payload.date, it.payload.wz, it.payload.by, new Date(it.payload.at)]);
        } else if (it.kind === 'lock_add' || it.kind === 'lock_del') {
          var lk = desk2Tab_(DESK2.LOCKS, DESK2.LOCK_H), lv = lk.getDataRange().getValues(), there = false;
          for (var z = lv.length - 1; z >= 1; z--) if (normDate_(lv[z][0]) === it.payload.date) {
            if (it.kind === 'lock_del') lk.deleteRow(z + 1); else there = true;
          }
          if (it.kind === 'lock_add' && !there) lk.appendRow([it.payload.date, it.payload.by, new Date(it.payload.at)]);
        } else if (it.kind === 'store_set') {
          deskSheetStoreSet_(it.payload.wz, it.payload.set);
        } else if (it.kind === 'user_set') {
          deskSheetUserSet_(it.payload.row);
        } else if (it.kind === 'cfg_set') {
          var cs = sheet_(TABS.CFG, ['Key', 'Value', 'What it does']), cv = cs.getDataRange().getValues(), cHit = false;
          for (var ci = 1; ci < cv.length; ci++) if (String(cv[ci][0]).trim() === it.payload.key) { cs.getRange(ci + 1, 2).setValue(it.payload.value); cHit = true; break; }
          if (!cHit) cs.appendRow([it.payload.key, it.payload.value, '']);
        } else if (it.kind === 'req_set') {
          var rs = desk2Tab_(DESK2.REQ, DESK2.REQ_H), rv = rs.getDataRange().getValues(), rHit = false;
          for (var ri = 1; ri < rv.length; ri++) if (deskEmail_(rv[ri][0]) === it.payload.email) {
            var st = it.payload.set.slice(); st[2] = new Date(st[2]); rs.getRange(ri + 1, 7, 1, 5).setValues([st]); rHit = true; break;
          }
          if (!rHit) throw new Error('request ' + it.key + ' not in Access_Requests');
        } else throw new Error('unknown kind ' + it.kind);
        if (it.payload.activity) { var a = it.payload.activity.slice(); a[0] = new Date(a[0]); actRows.push(a); }
        done.push(it.id);
      } catch (e) { failed.push({ id: it.id, attempts: (it.attempts || 0) + 1, error: String(e.message).slice(0, 300) }); }
    });
    if (allocAdd.length) { var at = desk2Tab_(DESK2.ALLOC, DESK2.ALLOC_H); at.getRange(at.getLastRow() + 1, 1, allocAdd.length, 10).setValues(allocAdd); }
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

/** Rows with edits still waiting for the Sheet, by table — the Sheet→DB sync must not overwrite or delete them.
 *  { daily_log: {'date|wz':1}, deposit_allocations: {id:1}, pending_adjustments: {id:1} } */
function sheetOutboxPendingKeys_(conf) {
  var out = { daily_log: {}, deposit_allocations: {}, pending_adjustments: {}, day_locks: {}, stores: {}, users: {}, settings: {}, access_requests: {}, store_day_locks: {} };
  try {
    (supaReq_(conf, 'get', 'sheet_outbox?done_at=is.null&select=kind,key&limit=5000') || []).forEach(function (r) {
      if (r.kind === 'log_user' || r.kind === 'log_set') out.daily_log[r.key] = 1;
      else if (r.kind === 'alloc_add' || r.kind === 'alloc_undo') out.deposit_allocations[String(r.key).split('|')[0]] = 1;
      else if (r.kind === 'pending_status') out.pending_adjustments[r.key] = 1;
      else if (r.kind === 'lock_add' || r.kind === 'lock_del') out.day_locks[r.key] = 1;
      else if (r.kind === 'slock_add' || r.kind === 'slock_del') out.store_day_locks[r.key] = 1;
      else if (r.kind === 'store_set') out.stores[r.key] = 1;
      else if (r.kind === 'user_set') out.users[r.key] = 1;
      else if (r.kind === 'cfg_set') out.settings[r.key] = 1;
      else if (r.kind === 'req_set') out.access_requests[r.key] = 1;
    });
  } catch (e) { out.failed = true; }
  return out;
}

/** The key a pending-edit guard uses for a db row of this table (null = table has no dashboard edits). */
function sheetOutboxRowKey_(table, r) {
  if (table === 'daily_log') return r.date + '|' + r.wz;
  if (table === 'deposit_allocations' || table === 'pending_adjustments') return String(r.id);
  if (table === 'day_locks') return String(r.date);
  if (table === 'store_day_locks') return String(r.date) + '|' + String(r.wz);
  if (table === 'stores') return String(r.wz);
  if (table === 'users') return String(r.email || '').toLowerCase();
  if (table === 'settings') return String(r.key);
  if (table === 'access_requests') return String(r.email || '').toLowerCase();
  return null;
}

/* ================= Phase 3, step 2: approvals + allocations (match / combined deposit / undo) ================= */

/** Approve / reject a $1,000+ adjustment request. */
function deskDecideAdj_(me, b) {
  var src = deskSrc_();
  if (src.db) {
    try { return deskDecideAdjDb_(me, b, src.conf); }
    catch (e) { console.log('DB decide failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return deskDecideAdjSheet_(me, b); });
}

function deskDecideAdjDb_(me, b, conf) {
  if (!me.canApprove) return { ok: false, error: 'admin_only' };
  var id = String(b.id || '');
  var got = supaReq_(conf, 'get', 'pending_adjustments?id=eq.' + encodeURIComponent(id) + '&select=*');
  if (!got || !got.length) throw new Error('request not in database');          // → Sheet path
  var p = got[0];
  if (p.status !== 'Pending') return { ok: false, error: 'not_found' };          // already decided
  var status = b.approve ? 'Approved' : 'Rejected', now = new Date().toISOString();
  // claim it first, so two admins can't both decide it
  var claimed = supaReq_(conf, 'patch', 'pending_adjustments?id=eq.' + encodeURIComponent(id) + '&status=eq.Pending',
    { status: status, decided_by: me.name, decided_at: now, synced_at: now }, { Prefer: 'return=representation' });
  if (!claimed || !claimed.length) return { ok: false, error: 'not_found' };
  var res = { ok: true }, requester = String(p.requested_by || '').replace(/ <.*$/, '');
  if (b.approve) {
    try {
      res = deskSaveAdjDb_(me, { date: p.date, wz: p.wz, adj: Number(p.amount), reason: String(p.reason || ''),
        note: String(p.note || '') + ' [approved by ' + me.name + ']' }, { by: requester }, conf);
    } catch (e) { res = { ok: false, error: 'busy', detail: e.message }; }
    if (!res.ok) {   // put the request back
      supaReq_(conf, 'patch', 'pending_adjustments?id=eq.' + encodeURIComponent(id),
        { status: 'Pending', decided_by: null, decided_at: null }, { Prefer: 'return=minimal' });
      return res;
    }
  }
  supaReq_(conf, 'post', 'sheet_outbox', [{ kind: 'pending_status', key: id,
    payload: { id: id, status: status, by: me.name, at: now,
      activity: [now, me.name + ' <' + me.email + '>', p.date, p.wz, String(p.store || ''), status + ' adjustment ' + money_(p.amount), id] } }],
    { Prefer: 'return=minimal' });
  sheetOutboxKick_();
  return res;
}

/** Match an extra deposit / log a combined deposit. */
function desk2Allocate_(me, b) {
  var src = deskSrc_();
  if (src.db) {
    try { return desk2AllocateDb_(me, b, src.conf); }
    catch (e) { console.log('DB allocate failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return desk2AllocateSheet_(me, b); });
}

function desk2UndoAlloc_(me, id) {
  var src = deskSrc_();
  if (src.db) {
    try { return desk2UndoAllocDb_(me, id, src.conf); }
    catch (e) { console.log('DB undo failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return desk2UndoAllocSheet_(me, id); });
}

function desk2AllocateDb_(me, b, conf) {
  if (!me.canEdit) return { ok: false, error: 'read_only' };
  var wz = String(b.wz || ''), dep = String(b.depDate || ''), kind = b.kind === 'combo' ? 'combo' : 'match';
  var days = (b.days || []).map(String).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d) && d < dep; }).sort();
  var reason = String(b.reason || '').trim();
  if (!days.length) return { ok: false, error: 'pick_days' };
  if (kind === 'combo' && !reason) return { ok: false, error: 'reason_required' };
  if (!deskScope_(me).allowed[wz]) return { ok: false, error: 'not_allowed' };
  if (deskLockedFor_(dep, wz) || days.some(function (d) { return deskLockedFor_(d, wz); })) return { ok: false, error: 'day_locked' };

  var rows = deskDbLogRows_(conf, wz, days.concat([dep]));
  if (!rows[dep]) throw new Error('deposit day not in database');              // → Sheet path
  var tol = Number(getCfg_().TOLERANCE) || 5, depRow = deskRow_(rows[dep].arr);
  var extra = round2_(depRow.finalDiff);
  if (extra <= tol) return { ok: false, error: 'no_extra' };
  var id = (kind === 'combo' ? 'CD-' : 'XM-') + dep.slice(5).replace('-', '') + '-' + wz + '-' + Utilities.getUuid().slice(0, 4);
  var moves = [], rem = extra;
  days.forEach(function (d) {
    if (!rows[d] || rem <= 0.004) return;
    var need = round2_(-deskRow_(rows[d].arr).finalDiff);
    if (need <= 0.004) return;
    var amt = round2_(Math.min(rem, need)); rem = round2_(rem - amt); moves.push({ date: d, amt: amt });
  });
  if (!moves.length) return { ok: false, error: 'nothing_to_move' };
  var total = round2_(moves.reduce(function (t, m) { return t + m.amt; }, 0));
  var label = (kind === 'combo' ? 'Combined deposit ' : 'Matched extra deposit ') + id + (reason ? ' · ' + reason : '');
  var now = new Date().toISOString();

  var changes = moves.concat([{ date: dep, amt: -total }]).map(function (m) {
    var row = rows[m.date].arr, prevAdj = row[11] === '' ? 0 : Number(row[11]) || 0, adj = round2_(prevAdj + m.amt);
    var f = desk2Final_(Number(row[7]) || 0, adj, String(row[8]), row[16], row[15], tol);
    var rs = String(row[12] || ''); rs = (rs ? rs + ' | ' + label : label).slice(0, 400);
    return { date: m.date, amt: m.amt, orig: rows[m.date].obj,
      patch: { manual_adj: adj || null, adj_reason: rs, adj_by: me.name, final_diff: f.fd, final_status: f.fs, updated: now, synced_at: now },
      set: { 12: adj || '', 13: rs, 14: me.name, 16: f.fd, 17: f.fs, 18: now } };
  });
  deskDbPatchLogRows_(conf, wz, changes);
  var allocRows = changes.map(function (c) {
    return { id: id, wz: wz, kind: kind, deposit_date: dep, covers_date: c.date, amount: c.amt,
      reason: reason || (kind === 'match' ? 'Matched extra deposit' : ''), logged_by: me.name, logged_at: now, status: 'Active', synced_at: now };
  });
  try { supaReq_(conf, 'post', 'deposit_allocations', allocRows, { Prefer: 'return=minimal' }); }
  catch (e) { deskDbRevertLogRows_(conf, wz, changes); throw e; }

  var out = changes.map(function (c) { return { kind: 'log_set', key: c.date + '|' + wz, payload: { date: c.date, wz: wz, set: c.set } }; });
  allocRows.forEach(function (r) {
    out.push({ kind: 'alloc_add', key: id + '|' + r.covers_date,
      payload: { row: [r.id, r.wz, r.kind, r.deposit_date, r.covers_date, r.amount, r.reason, r.logged_by, now, 'Active'] } });
  });
  out[out.length - 1].payload.activity = [now, me.name + ' <' + me.email + '>', dep, wz, depRow.store, kind === 'combo' ? 'Combined deposit' : 'Matched extra $',
    money_(total) + ' → ' + moves.map(function (m) { return m.date.slice(5) + ' ' + money_(m.amt); }).join(', ') + (reason ? ' · ' + reason : '')];
  supaReq_(conf, 'post', 'sheet_outbox', out, { Prefer: 'return=minimal' });
  sheetOutboxKick_();
  return { ok: true, id: id, moved: total, left: rem, moves: moves };
}

function desk2UndoAllocDb_(me, id, conf) {
  if (!me.canEdit) return { ok: false, error: 'read_only' };
  var items = supaReq_(conf, 'get', 'deposit_allocations?id=eq.' + encodeURIComponent(id) + '&or=(status.is.null,status.neq.Undone)&select=*');
  if (!items || !items.length) {
    if (readTab_(DESK2.ALLOC).some(function (r) { return String(r[0]) === id && String(r[9]) !== 'Undone'; })) throw new Error('allocation not in database yet');
    return { ok: false, error: 'not_found' };
  }
  if (items.some(function (x) { return deskLockedFor_(x.covers_date, x.wz); })) return { ok: false, error: 'day_locked' };
  var wz = String(items[0].wz), tol = Number(getCfg_().TOLERANCE) || 5, now = new Date().toISOString();
  var rows = deskDbLogRows_(conf, wz, items.map(function (x) { return x.covers_date; }));
  var changes = items.filter(function (x) { return rows[x.covers_date]; }).map(function (x) {
    var v = rows[x.covers_date].arr;
    var adj = round2_((v[11] === '' ? 0 : Number(v[11]) || 0) - (Number(x.amount) || 0));
    var rs = String(v[12] || '').split(' | ').filter(function (p) { return p.indexOf(id) < 0; }).join(' | ');
    var f = desk2Final_(Number(v[7]) || 0, adj, String(v[8]), v[16], v[15], tol);
    return { date: x.covers_date, orig: rows[x.covers_date].obj,
      patch: { manual_adj: adj || null, adj_reason: rs || null, final_diff: f.fd, final_status: f.fs, updated: now, synced_at: now },
      set: { 12: adj || '', 13: rs, 16: f.fd, 17: f.fs, 18: now } };
  });
  deskDbPatchLogRows_(conf, wz, changes);
  try { supaReq_(conf, 'patch', 'deposit_allocations?id=eq.' + encodeURIComponent(id), { status: 'Undone', synced_at: now }, { Prefer: 'return=minimal' }); }
  catch (e) { deskDbRevertLogRows_(conf, wz, changes); throw e; }
  var out = changes.map(function (c) { return { kind: 'log_set', key: c.date + '|' + wz, payload: { date: c.date, wz: wz, set: c.set } }; });
  out.push({ kind: 'alloc_undo', key: id, payload: { id: id,
    activity: [now, me.name + ' <' + me.email + '>', items[0].covers_date, wz, '', 'Undo allocation', id] } });
  supaReq_(conf, 'post', 'sheet_outbox', out, { Prefer: 'return=minimal' });
  sheetOutboxKick_();
  return { ok: true };
}

/** { 'yyyy-mm-dd': { obj: db row, arr: Sheet-shaped array } } for one store and some dates. */
function deskDbLogRows_(conf, wz, dates) {
  var uniq = dates.filter(function (d, i) { return dates.indexOf(d) === i; });
  var got = supaReq_(conf, 'get', 'daily_log?wz=eq.' + encodeURIComponent(wz) + '&date=in.(' + uniq.join(',') + ')&select=*') || [];
  var out = {};
  got.forEach(function (o) { out[o.date] = { obj: o, arr: deskDbLogArr_(o) }; });
  return out;
}

/** Apply each change, guarded on manual_adj not having moved under us; on any conflict, undo the ones already applied. */
function deskDbPatchLogRows_(conf, wz, changes) {
  var applied = [];
  for (var i = 0; i < changes.length; i++) {
    var c = changes[i], o = c.orig;
    var q = 'daily_log?date=eq.' + c.date + '&wz=eq.' + encodeURIComponent(wz) + '&manual_adj=' + (o.manual_adj === null ? 'is.null' : 'eq.' + o.manual_adj);
    var upd = supaReq_(conf, 'patch', q, c.patch, { Prefer: 'return=representation' });
    if (!upd || !upd.length) { deskDbRevertLogRows_(conf, wz, applied); throw new Error('row ' + c.date + ' changed while saving'); }
    applied.push(c);
  }
}
function deskDbRevertLogRows_(conf, wz, changes) {
  changes.forEach(function (c) {
    var o = c.orig, back = {};
    Object.keys(c.patch).forEach(function (k) { if (k !== 'synced_at') back[k] = o[k] === undefined ? null : o[k]; });
    try { supaReq_(conf, 'patch', 'daily_log?date=eq.' + c.date + '&wz=eq.' + encodeURIComponent(wz), back, { Prefer: 'return=minimal' }); } catch (e) {}
  });
}

/** Sheet path for an edit: flush anything queued first, run it, then let the database catch up. */
function deskViaSheet_(fn) {
  try { sheetOutboxFlush_(); } catch (e) {}
  var res = fn();
  try { PropertiesService.getScriptProperties().setProperty('DESK_LAST_WRITE', String(Date.now())); deskKickSync_(); } catch (e2) {}
  DESK_SRC_CACHE_ = { db: false, why: 'edit saved to the Sheet' };
  return res;
}

/* ================= Phase 3, step 3: close / reopen a day ================= */

function desk2Lock_(me, date, lockIt) {
  var src = deskSrc_();
  if (src.db) {
    try { return desk2LockDb_(me, date, lockIt, src.conf); }
    catch (e) { console.log('DB lock failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { DESK_LOCKS_MEMO_ = null; var r = desk2LockSheet_(me, date, lockIt); DESK_LOCKS_MEMO_ = null; return r; });
}

function desk2LockDb_(me, date, lockIt, conf) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'bad_date' };
  if (lockIt && !me.canEdit) return { ok: false, error: 'read_only' };
  if (!lockIt && !(me.isAdmin || me.canReopen)) return { ok: false, error: 'admin_only' };
  var now = new Date().toISOString(), changed;
  if (lockIt) changed = supaReq_(conf, 'post', 'day_locks?on_conflict=date', [{ date: date, closed_by: me.name, closed_at: now, synced_at: now }],
    { Prefer: 'resolution=ignore-duplicates,return=representation' });
  else changed = supaReq_(conf, 'delete', 'day_locks?date=eq.' + date, undefined, { Prefer: 'return=representation' });
  DESK_LOCKS_MEMO_ = null;
  if (changed && changed.length) {
    supaReq_(conf, 'post', 'sheet_outbox', [{ kind: lockIt ? 'lock_add' : 'lock_del', key: date,
      payload: { date: date, by: me.name, at: now, activity: [now, me.name + ' <' + me.email + '>', date, '', '', lockIt ? 'Closed day' : 'Reopened day', ''] } }],
      { Prefer: 'return=minimal' });
    sheetOutboxKick_();
  }
  return { ok: true, locks: desk2Locks_() };
}

/* ================= Phase 3, step 4: directory contacts, safe limits, team access ================= */

var DESK_CONTACT_COLS_ = { sm: ['Store Manager', 'sm'], smEmail: ['SM Email', 'sm_email'], smPhone: ['SM Phone', 'sm_phone'],
  dm: ['DM', 'dm'], dmEmail: ['DM Email', 'dm_email'], dmPhone: ['DM Phone', 'dm_phone'] };

/** US numbers → (631) 339-0009; several numbers stay comma-separated; anything else is kept as typed. */
function deskPhone_(raw) {
  return String(raw || '').split(/\s*[,;\/]\s*/).map(function (p) {
    var d = p.replace(/\D/g, ''); if (d.length === 11 && d[0] === '1') d = d.slice(1);
    return d.length === 10 ? '(' + d.slice(0, 3) + ') ' + d.slice(3, 6) + '-' + d.slice(6) : p.trim();
  }).filter(String).join(', ');
}

/** Directory from the database (Store Map in the Sheet when the database copy isn't current). */
function desk2Directory_(me) {
  var cfg = getCfg_(), quiet = String(cfg.QUIET_STORES || '').toUpperCase().split(/[,;\s]+/).filter(String), list = null, src = deskSrc_();
  if (src.db) try {
    list = deskSupaAll_(src.conf, 'stores?select=wz,store_name,company,dm,dm_email,dm_phone,sm,sm_email,sm_phone,active&order=wz').map(function (o) {
      return { wz: o.wz, name: String(o.store_name || o.wz), company: String(o.company || ''), dm: String(o.dm || ''), dmEmail: String(o.dm_email || ''),
        dmPhone: String(o.dm_phone || ''), sm: String(o.sm || ''), smEmail: String(o.sm_email || ''), smPhone: String(o.sm_phone || ''), active: !!o.active };
    });
  } catch (e) { list = null; }
  if (!list) {
    var v = ss_().getSheetByName(TABS.MAP).getDataRange().getValues(), h = v[0].map(String), c = function (n) { var i = h.indexOf(n); return function (r) { return i < 0 ? '' : String(r[i]).trim(); }; };
    var W = c('WZ Store ID'), N = c('Store Name'), B = c('Brand'), D = c('DM'), DE = c('DM Email'), DP = c('DM Phone'), S = c('Store Manager'), SE = c('SM Email'), SP = c('SM Phone'), A = c('Active');
    list = v.slice(1).filter(function (r) { return W(r); }).map(function (r) {
      return { wz: W(r), name: N(r) || W(r), company: B(r), dm: D(r), dmEmail: DE(r), dmPhone: DP(r), sm: S(r), smEmail: SE(r), smPhone: SP(r), active: A(r).toUpperCase() === 'Y' };
    });
  }
  list = list.filter(function (s) { return me.isAdmin || quiet.indexOf(String(s.wz).toUpperCase()) < 0; });
  list.sort(function (x, y) { return x.name.localeCompare(y.name); });
  return { ok: true, stores: list, canEdit: !!me.canEdit };
}

/** Save contacts for one store (b.wz) or for every store of one DM (b.dmGroup = the DM name as it is now). */
function desk2SaveContacts_(me, b) {
  if (!me.canEdit) return { ok: false, error: 'read_only' };
  var f = b.fields || {}, set = {}, patch = {}, n = 0;
  Object.keys(DESK_CONTACT_COLS_).forEach(function (k) {
    if (f[k] === undefined) return;
    if (b.dmGroup && !/^dm/.test(k)) return;                 // a DM edit only touches DM columns
    var val = String(f[k] || '').trim().slice(0, 300);
    if (/Phone$/.test(k)) val = deskPhone_(val);
    if (/Email$/.test(k)) val = val.toLowerCase().replace(/\s*[,;]\s*/g, ', ');
    set[DESK_CONTACT_COLS_[k][0]] = val; patch[DESK_CONTACT_COLS_[k][1]] = val || null; n++;
  });
  if (!n) return { ok: false, error: 'nothing_to_save' };
  var bad = String(f.smEmail || '') + ',' + String(f.dmEmail || '');
  if (bad.split(/\s*,\s*/).some(function (e) { return e && !/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(e); })) return { ok: false, error: 'bad_email' };
  var filter = b.dmGroup ? 'dm=eq.' + encodeURIComponent(String(b.dmGroup)) : 'wz=eq.' + encodeURIComponent(String(b.wz || ''));
  if (!b.dmGroup && !b.wz) return { ok: false, error: 'not_found' };
  var label = b.dmGroup ? 'DM contact' : 'Store contacts', detail = Object.keys(set).map(function (k) { return k + ': ' + (set[k] || '—'); }).join(' · ');
  var src = deskSrc_();
  if (src.db) {
    try {
      var now = new Date().toISOString(); patch.synced_at = now;
      var upd = supaReq_(src.conf, 'patch', 'stores?' + filter, patch, { Prefer: 'return=representation' });
      if (!upd || !upd.length) return { ok: false, error: 'not_found' };
      var out = upd.map(function (r) { return { kind: 'store_set', key: r.wz, payload: { wz: r.wz, set: set } }; });
      out[0].payload.activity = [now, me.name + ' <' + me.email + '>', '', b.dmGroup ? '' : String(b.wz), b.dmGroup ? String(b.dmGroup) + ' (' + upd.length + ' stores)' : String(upd[0].store_name || ''), label, detail.slice(0, 500)];
      supaReq_(src.conf, 'post', 'sheet_outbox', out, { Prefer: 'return=minimal' });
      sheetOutboxKick_(); deskTabCacheClear_();
      return desk2Directory_(me);
    } catch (e) { console.log('DB contacts failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () {
    var v = ss_().getSheetByName(TABS.MAP).getDataRange().getValues(), h = v[0].map(String), iW = h.indexOf('WZ Store ID'), iD = h.indexOf('DM'), hit = 0;
    for (var i = 1; i < v.length; i++) {
      var match = b.dmGroup ? String(v[i][iD]).trim() === String(b.dmGroup) : String(v[i][iW]).trim() === String(b.wz);
      if (match) { deskSheetStoreSet_(String(v[i][iW]).trim(), set); hit++; }
    }
    if (!hit) return { ok: false, error: 'not_found' };
    deskLog_(me, '', b.dmGroup ? '' : String(b.wz), b.dmGroup ? String(b.dmGroup) : '', label, detail);
    deskTabCacheClear_();
    return desk2Directory_(me);
  });
}

/** Write named Store Map columns for one WZ row (adds a missing column; phone columns are plain text). */
function deskSheetStoreSet_(wz, set) {
  var sh = ss_().getSheetByName(TABS.MAP), v = sh.getDataRange().getValues(), h = v[0].map(String), iW = h.indexOf('WZ Store ID'), row = -1;
  for (var i = 1; i < v.length; i++) if (String(v[i][iW]).trim() === wz) { row = i + 1; break; }
  if (row < 0) throw new Error('store ' + wz + ' not in Store Map');
  Object.keys(set).forEach(function (name) {
    var col = desk2MapCol_(name);
    if (/Phone$/.test(name)) sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    sh.getRange(row, col).setValue(set[name] === null ? '' : set[name]);
  });
}

/* ---------- safe limits ---------- */
function desk2SaveStore_(me, b) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var src = deskSrc_(), val = b.safeLimit === '' || b.safeLimit == null ? '' : Number(b.safeLimit) || '';
  if (src.db) {
    try {
      var id = encodeURIComponent(String(b.id)), now = new Date().toISOString();
      var upd = supaReq_(src.conf, 'patch', 'stores?or=(brinks_store_id.eq.' + id + ',wz.eq.' + id + ')', { safe_limit: val === '' ? null : val, synced_at: now }, { Prefer: 'return=representation' });
      if (!upd || !upd.length) return { ok: false, error: 'not_found' };
      var out = upd.map(function (r) { return { kind: 'store_set', key: r.wz, payload: { wz: r.wz, set: { 'Safe Limit': val } } }; });
      out[0].payload.activity = [now, me.name + ' <' + me.email + '>', '', String(b.id), '', 'Safe limit', String(val || 'default')];
      supaReq_(src.conf, 'post', 'sheet_outbox', out, { Prefer: 'return=minimal' });
      sheetOutboxKick_(); deskTabCacheClear_();
      return desk2Safe_(me);
    } catch (e) { console.log('DB safe limit failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return desk2SaveStoreSheet_(me, b); });
}

/** Safe limits by WZ — database when current (so a just-saved limit shows), else the Sheet. */
function desk2SafeLimits_() {
  var src = deskSrc_(), lim = {};
  if (src.db) try {
    deskSupaAll_(src.conf, 'stores?select=wz,safe_limit').forEach(function (o) { lim[o.wz] = Number(o.safe_limit) || 0; });
    return lim;
  } catch (e) {}
  var mapRows = ss_().getSheetByName(TABS.MAP).getDataRange().getValues(), h = mapRows[0].map(String), iW = h.indexOf('WZ Store ID'), iL = h.indexOf('Safe Limit');
  mapRows.slice(1).forEach(function (r) { var w = String(r[iW]).trim(); if (w && iL >= 0) lim[w] = Number(r[iL]) || 0; });
  return lim;
}

/* ---------- team access ---------- */
function deskUserFromRow_(email, name, role, scope, active, canReopen, canApprove) {
  if (!active) return null;
  role = DESK_ROLES.indexOf(String(role).trim()) >= 0 ? String(role).trim() : 'Store Viewer';
  return { email: email, name: String(name || email.split('@')[0]), role: role, scope: String(scope || '').trim(),
    canEdit: role === 'Admin' || role === 'Editor', isAdmin: role === 'Admin',
    canReopen: role === 'Admin' || (role === 'Editor' && !!canReopen), canApprove: role === 'Admin' || (role === 'Editor' && !!canApprove) };
}

/** Sign-in check: the database's users table when current (instant after an edit), else the Users tab. */
function deskFindUser_(email) {
  var src = deskSrc_();
  if (src.db) try {
    var got = supaReq_(src.conf, 'get', 'users?email=eq.' + encodeURIComponent(email) + '&select=*');
    if (got && got.length) { var o = got[0]; return deskUserFromRow_(email, o.name, o.role, o.scope, o.active, o.can_reopen, o.can_approve); }
    return null;
  } catch (e) { console.log('user lookup from DB failed: ' + e.message); }
  return deskFindUserSheet_(email);
}

function deskUsers_(me) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var src = deskSrc_(), users = null;
  if (src.db) try {
    users = deskSupaAll_(src.conf, 'users?select=email,name,role,scope,active,added&order=added.asc.nullsfirst').map(function (o) {
      return { email: deskEmail_(o.email), name: String(o.name || ''), role: String(o.role || ''), scope: String(o.scope || ''), active: !!o.active };
    });
  } catch (e) { users = null; }
  if (!users) return deskUsersSheet_(me);
  return { ok: true, roles: DESK_ROLES, users: users };
}

function deskSaveUser_(me, b) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var email = deskEmail_(b.email);
  if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(email)) return { ok: false, error: 'bad_email' };
  var role = DESK_ROLES.indexOf(b.role) >= 0 ? b.role : 'Store Viewer';
  if (email === me.email && (b.active === false || role !== 'Admin')) return { ok: false, error: 'cant_remove_self' };
  var src = deskSrc_();
  if (src.db) {
    try {
      var now = new Date().toISOString(), name = String(b.name || '').slice(0, 80), scope = String(b.scope || '').slice(0, 300), active = b.active !== false;
      var had = supaReq_(src.conf, 'get', 'users?email=eq.' + encodeURIComponent(email) + '&select=email,added');
      var row = { email: email, name: name, role: role, scope: scope, active: active, synced_at: now };
      if (!had.length) row.added = now;
      supaReq_(src.conf, 'post', 'users?on_conflict=email', [row], { Prefer: 'resolution=merge-duplicates,return=minimal' });
      supaReq_(src.conf, 'post', 'sheet_outbox', [{ kind: 'user_set', key: email, payload: { row: [email, name, role, scope, active, had.length ? null : now],
        activity: [now, me.name + ' <' + me.email + '>', '', '', '', had.length ? 'User updated' : 'User added', email + ' · ' + role] } }], { Prefer: 'return=minimal' });
      sheetOutboxKick_(); deskTabCacheClear_();
      return deskUsers_(me);
    } catch (e) { console.log('DB save user failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return deskSaveUserSheet_(me, b); });
}

/** Users tab: update columns A:E for the email (and F "Added" for a new row). */
function deskSheetUserSet_(row) {
  var sh = ss_().getSheetByName(DESK.USERS), v = sh.getDataRange().getValues(), firstEmpty = -1;
  for (var i = 1; i < v.length; i++) {
    if (deskEmail_(v[i][0]) === row[0]) { sh.getRange(i + 1, 1, 1, 5).setValues([row.slice(0, 5)]); return; }
    if (firstEmpty < 0 && !String(v[i][0]).trim()) firstEmpty = i + 1;
  }
  sh.getRange(firstEmpty > 0 ? firstEmpty : sh.getLastRow() + 1, 1, 1, 6).setValues([row.slice(0, 5).concat([row[5] ? new Date(row[5]) : new Date()])]);
}

/* ================= Phase 3, step 5: settings, access requests, last-run line ================= */

/** "Last recon run" for the dashboard header — kept by logRun in a Script property (no Run_Log read). */
function deskLastRun_() {
  try { var j = PropertiesService.getScriptProperties().getProperty('LAST_RUN'); if (j) { var o = JSON.parse(j); return [new Date(o.at), o.msg]; } } catch (e) {}
  var last = readTab_(TABS.RUN).slice(-1)[0];               // first time only: seed it from Run_Log
  try { if (last) PropertiesService.getScriptProperties().setProperty('LAST_RUN', JSON.stringify({ at: last[0] instanceof Date ? last[0].getTime() : Date.now(), msg: String(last[1]).slice(0, 300) })); } catch (e2) {}
  return last;
}

function desk2Settings_(me, b) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var src = deskSrc_(), vals = {};
  var t = Number(b.tolerance), l = Number(b.safeLimit);
  if (b.tolerance !== undefined && !isNaN(t) && t >= 0 && t <= 100) vals.TOLERANCE = String(t);
  if (b.safeLimit !== undefined && !isNaN(l) && l >= 0) vals.SAFE_LIMIT = String(l);
  if (src.db) {
    try {
      var now = new Date().toISOString(), keys = Object.keys(vals);
      if (keys.length) {
        supaReq_(src.conf, 'post', 'settings?on_conflict=key', keys.map(function (k) { return { key: k, value: vals[k], synced_at: now }; }),
          { Prefer: 'resolution=merge-duplicates,return=minimal' });
        var out = keys.map(function (k) { return { kind: 'cfg_set', key: k, payload: { key: k, value: vals[k] } }; });
        out[0].payload.activity = [now, me.name + ' <' + me.email + '>', '', '', '', 'Settings',
          'Tolerance $' + (b.tolerance == null ? '—' : b.tolerance) + ' · safe limit $' + (b.safeLimit == null ? '—' : b.safeLimit)];
        supaReq_(src.conf, 'post', 'sheet_outbox', out, { Prefer: 'return=minimal' });
        sheetOutboxKick_(); deskTabCacheClear_();
      }
      var c = getCfg_();
      return { ok: true, tolerance: Number(c.TOLERANCE) || 5, safeLimit: Number(c.SAFE_LIMIT) || 5000 };
    } catch (e) { console.log('DB settings failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { DESK_REQ_ = false; deskTabCacheClear_(); return desk2SettingsSheet_(me, b); });
}

function desk2Requests_(me) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var v = deskReadFast_(DESK2.REQ).filter(function (r) { return r[0]; });
  return { ok: true, requests: v.map(function (r) {
    return { email: deskEmail_(r[0]), name: String(r[1]), title: String(r[2]), wants: String(r[3]), reason: String(r[4]),
      at: r[5] instanceof Date ? r[5].getTime() : null, status: String(r[6]), by: String(r[7]) };
  }).reverse() };
}

function desk2Decide_(me, b) {
  if (!me.isAdmin) return { ok: false, error: 'admin_only' };
  var src = deskSrc_(), email = deskEmail_(b.email);
  if (src.db) {
    try {
      var got = supaReq_(src.conf, 'get', 'access_requests?email=eq.' + encodeURIComponent(email) + '&select=row_key,email,name,requested&order=requested.asc');
      if (!got || !got.length) throw new Error('request not in database');
      var r = got[0], now = new Date().toISOString();       // the Sheet path updates the first row for the email: same row
      var status = b.approve === true ? 'Approved' : b.approve === false ? 'Denied' : 'Pending';
      supaReq_(src.conf, 'patch', 'access_requests?row_key=eq.' + encodeURIComponent(r.row_key),
        { status: status, decided_by: me.name, decided_at: now, role: b.role || null, scope: b.scope || null, synced_at: now }, { Prefer: 'return=minimal' });
      supaReq_(src.conf, 'post', 'sheet_outbox', [{ kind: 'req_set', key: email, payload: { email: email, set: [status, me.name, now, b.role || '', b.scope || ''],
        activity: [now, me.name + ' <' + me.email + '>', '', '', '', 'Access ' + status.toLowerCase(), email + (b.role ? ' · ' + b.role : '')] } }],
        { Prefer: 'return=minimal' });
      sheetOutboxKick_();
      if (status === 'Approved') {
        deskSaveUser_(me, { email: email, name: r.name, role: b.role, scope: b.scope, active: true });
        sendMail_({ to: email, subject: 'You have access to ' + DESK.NAME,
          htmlBody: '<div style="font-family:-apple-system,Helvetica,Arial,sans-serif;font-size:15px"><p>Hi ' + String(r.name || '').split(' ')[0] + ',</p>' +
            '<p>Your access to ' + DESK.NAME + ' was approved (' + (b.role || 'Viewer') + ').</p><p><a href="' + DESK2.SITE + '">Sign in here</a> with this email. A code is emailed each time.</p></div>' });
      }
      return desk2Requests_(me);
    } catch (e) { console.log('DB decide request failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () { return desk2DecideSheet_(me, b); });
}

/* ================= Store-by-store day close, full-history store status ================= */

var DESK_SLOCK_TAB_ = 'Store_Day_Locks', DESK_SLOCK_H_ = ['Date', 'WZ', 'Closed By', 'Closed At'], DESK_SLOCKS_MEMO_ = null;

/** { 'date|wz': {by, at} } — single store-days that were closed (on top of whole-day closes in Day_Locks). */
function desk2StoreLocks_() {
  if (DESK_SLOCKS_MEMO_) return DESK_SLOCKS_MEMO_;
  var out = {}, rows;
  try { rows = deskReadFast_(DESK_SLOCK_TAB_); } catch (e) { rows = []; }
  rows.forEach(function (r) { if (r[0] && r[1]) out[normDate_(r[0]) + '|' + String(r[1])] = { by: String(r[2] || ''), at: r[3] instanceof Date ? r[3].getTime() : (r[3] ? new Date(r[3]).getTime() : null) }; });
  DESK_SLOCKS_MEMO_ = out;
  return out;
}

/** Locked for edits if the whole day is closed or that store's day is. */
function deskLockedFor_(date, wz) { return !!(desk2Locks_()[date] || (wz && desk2StoreLocks_()[date + '|' + wz])); }

function desk2StoreLock_(me, date, wz, lockIt) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !wz) return { ok: false, error: 'bad_date' };
  if (lockIt && !me.canEdit) return { ok: false, error: 'read_only' };
  if (!lockIt && !(me.isAdmin || me.canReopen)) return { ok: false, error: 'admin_only' };
  if (!deskScope_(me).allowed[wz]) return { ok: false, error: 'not_allowed' };
  if (!lockIt && desk2Locks_()[date]) return { ok: false, error: 'day_locked' };   // the whole day is closed: reopen the day first
  var src = deskSrc_(), now = new Date().toISOString();
  var act = [now, me.name + ' <' + me.email + '>', date, wz, '', lockIt ? 'Closed store-day' : 'Reopened store-day', ''];
  if (src.db) {
    try {
      var changed;
      if (lockIt) changed = supaReq_(src.conf, 'post', 'store_day_locks?on_conflict=date,wz', [{ date: date, wz: wz, closed_by: me.name, closed_at: now, synced_at: now }],
        { Prefer: 'resolution=ignore-duplicates,return=representation' });
      else changed = supaReq_(src.conf, 'delete', 'store_day_locks?date=eq.' + date + '&wz=eq.' + encodeURIComponent(wz), undefined, { Prefer: 'return=representation' });
      DESK_SLOCKS_MEMO_ = null;
      if (changed && changed.length) {
        supaReq_(src.conf, 'post', 'sheet_outbox', [{ kind: lockIt ? 'slock_add' : 'slock_del', key: date + '|' + wz,
          payload: { date: date, wz: wz, by: me.name, at: now, activity: act } }], { Prefer: 'return=minimal' });
        sheetOutboxKick_();
      }
      return { ok: true, storeLocks: desk2StoreLocks_() };
    } catch (e) { console.log('DB store lock failed, using Sheet: ' + e.message); }
  }
  return deskViaSheet_(function () {
    var sh = desk2Tab_(DESK_SLOCK_TAB_, DESK_SLOCK_H_), v = sh.getDataRange().getValues(), there = false;
    for (var i = v.length - 1; i >= 1; i--) if (normDate_(v[i][0]) === date && String(v[i][1]) === wz) { if (lockIt) there = true; else sh.deleteRow(i + 1); }
    if (lockIt && !there) sh.appendRow([date, wz, me.name, new Date()]);
    deskLog_(me, date, wz, '', act[5], '');
    DESK_SLOCKS_MEMO_ = null;
    return { ok: true, storeLocks: desk2StoreLocks_() };
  });
}

/** Every store's whole history: open (unreconciled) days, open $, oldest open day, last day on record. */
function desk2StoreHealth_(me) {
  var sc = deskScope_(me), out = {};
  deskLogRows_().map(deskRow_).forEach(function (r) {
    if (!sc.allowed[r.wz]) return;
    var o = out[r.wz] = out[r.wz] || { wz: r.wz, open: 0, openAmt: 0, oldest: '', newest: '', first: '', last: '', days: 0 };
    if (r.status === 'NO ACTIVITY' || r.status === 'NO SAFE') return;
    o.days++;
    if (!o.first || r.date < o.first) o.first = r.date;
    if (!o.last || r.date > o.last) o.last = r.date;
    if (!deskIsOpen_(r)) return;
    o.open++; o.openAmt = round2_(o.openAmt + Math.abs(r.finalDiff));
    if (!o.oldest || r.date < o.oldest) o.oldest = r.date;
    if (!o.newest || r.date > o.newest) o.newest = r.date;
  });
  return { ok: true, stores: out, asOf: Date.now() };
}
