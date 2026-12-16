/**
 * Cash Recon Desk — Reports tab (read-only; every role, limited to the stores the user can see).
 *   ach        ACH tie-out: Brinks ACH lines by Sent-To-ACH date, by company, by store
 *   missing    Missing deposits: open short/missing days from Daily_Log, by store with the dates
 *   compare    RQ vs Brinks vs ACH by company and by store, by business day
 *   newstores  New safes: first RQ vs first deposit, and cash since, for stores whose first deposit is on/after `since`
 * Route: desk2Route_ → case 'report'.
 */

function desk2Report_(me, b) {
  var kind = String(b.report || ''), from = String(b.from || ''), to = String(b.to || '');
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (kind !== 'newstores' && (!re.test(from) || !re.test(to) || from > to)) return { ok: false, error: 'bad_range' };
  var sc = deskScope_(me), all = me.role === 'Admin' || me.role === 'Editor' || me.role === 'Super Viewer';
  var since = re.test(String(b.since || '')) ? String(b.since) : '2026-11-18';
  // Same report for the same stores within 10 minutes comes from cache.
  var cache = CacheService.getScriptCache(), scopeKey = Object.keys(sc.allowed).sort().join(',') + (all ? '*' : '');
  var key = 'rep2:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    [kind, from, to, since, scopeKey].join('|'))).slice(0, 22);
  if (!b.fresh) { var hit = cache.get(key); if (hit) { var o = JSON.parse(hit); o.cachedAt = o.builtAt; return o; } }
  var tol = Number(getCfg_().TOLERANCE) || 5, out, src = repSource_();
  var run = function (s2) {
    switch (kind) {
      case 'ach':       return repAch_(s2, sc, all, from, to);
      case 'missing':   return repMissing_(s2, sc, from, to, tol);
      case 'compare':   return repCompare_(s2, sc, all, from, to);
      case 'newstores': return repNewStores_(s2, sc, since);
    }
    return { ok: false, error: 'unknown_report' };
  };
  try { out = run(src); }
  catch (e) {                                   // database trouble → same report from the Sheet
    if (!src.db) throw e;
    console.log('report from Supabase failed, using Sheet: ' + e.message);
    src = { db: false, why: 'database error' }; out = run(src);
  }
  if (!out.ok) return out;
  out.source = src.db ? 'database' : 'sheet'; out.asOf = src.asOf || Date.now(); out.sourceNote = src.why || '';
  out.builtAt = Date.now();
  try { var js = JSON.stringify(out); if (js.length < 95000) cache.put(key, js, 600); } catch (e2) {}
  return out;
}

/* ---------- where the data comes from ---------- */

/** Supabase when it's switched on and synced in the last 30 min; otherwise the Sheet. Config DASH_SOURCE = SHEET forces the Sheet. */
function repSource_() {
  if (String(getCfg_().DASH_SOURCE || '').toUpperCase() === 'SHEET') return { db: false, why: 'DASH_SOURCE = SHEET' };
  try {
    var conf = supaConf_();
    var last = supaReq_(conf, 'get', 'sync_log?select=at&ok=eq.true&order=at.desc&limit=1');
    var at = last && last[0] ? new Date(last[0].at).getTime() : 0;
    if (!at || Date.now() - at > 30 * 60 * 1000) return { db: false, why: 'database sync is behind' };
    return { db: true, conf: conf, asOf: at };
  } catch (e) { return { db: false, why: 'database unavailable' }; }
}

/** GET every row of a PostgREST query, 1000 at a time. */
function repSupaAll_(conf, path) {
  var out = [], page = 1000;
  for (var off = 0; off < 200000; off += page) {
    var got = supaReq_(conf, 'get', path + (path.indexOf('?') < 0 ? '?' : '&') + 'limit=' + page + '&offset=' + off);
    out = out.concat(got);
    if (got.length < page) break;
  }
  return out;
}

function repNl_(s) { return String(s || '').replace(/\s+/g, ' ').trim().toLowerCase(); }
function repAdd_(o, k, v) { o[k] = round2_((o[k] || 0) + v); }
function repEnc_(v) { return encodeURIComponent(v); }

/** Daily_Log rows between from and to (inclusive), for the user's stores, in deskRow_ shape. */
function repLogRange_(src, sc, from, to) {
  if (!src.db) return deskLogRows_().map(deskRow_).filter(function (r) { return sc.allowed[r.wz] && r.date >= from && r.date <= to; });
  return repSupaAll_(src.conf, 'daily_log?select=date,wz,store,company,dm,rq,brinks,diff,status,manual_adj,adj_reason,note,final_diff,final_status' +
    '&date=gte.' + from + '&date=lte.' + to + '&order=date,wz').filter(function (r) { return sc.allowed[r.wz]; }).map(function (r) {
    var diff = Number(r.diff) || 0;
    return { date: String(r.date), wz: String(r.wz), store: String(r.store || ''), company: String(r.company || ''), dm: String(r.dm || ''),
      rq: Number(r.rq) || 0, brinks: Number(r.brinks) || 0, diff: diff, status: String(r.status || ''),
      adj: r.manual_adj === null || r.manual_adj === undefined ? '' : Number(r.manual_adj) || 0, adjReason: String(r.adj_reason || ''),
      note: String(r.note || ''), finalDiff: r.final_diff === null || r.final_diff === undefined ? diff : Number(r.final_diff) || 0,
      finalStatus: String(r.final_status || r.status || '') };
  });
}

/** Per store: first RQ day, first and last Brinks deposit day (whole history). */
function repFirsts_(src, sc) {
  var out = {};
  if (!src.db) {
    deskLogRows_().map(deskRow_).forEach(function (r) {
      if (!sc.allowed[r.wz]) return;
      var o = out[r.wz] = out[r.wz] || { firstRq: '', firstDep: '', lastDep: '', store: r.store, company: r.company, dm: r.dm };
      if (r.rq > 0 && (!o.firstRq || r.date < o.firstRq)) o.firstRq = r.date;
      if (r.brinks > 0 && (!o.firstDep || r.date < o.firstDep)) o.firstDep = r.date;
      if (r.brinks > 0 && (!o.lastDep || r.date > o.lastDep)) o.lastDep = r.date;
    });
    return out;
  }
  supaReq_(src.conf, 'get', 'store_firsts?select=wz,first_rq,first_dep,last_dep&limit=5000').forEach(function (r) {
    if (!sc.allowed[r.wz]) return;
    var s = sc.map.byWZ[r.wz] || {};
    out[r.wz] = { firstRq: r.first_rq || '', firstDep: r.first_dep || '', lastDep: r.last_dep || '',
      store: String(s.name || r.wz), company: String(s.company || ''), dm: String(s.dm || '') };
  });
  return out;
}

/** ACH lines → {date (sent to ACH), bday, wz, company, store, activity, amount}. field/from/to filter on the DB side. */
function repAchRows_(src, sc, field, from, to) {
  var map = sc.map.byWZ, byLoc = {};
  Object.keys(map).forEach(function (w) {
    var s = map[w];
    if (s.location) byLoc[repNl_(s.location)] = w;
    if (s.brinksId) byLoc[repNl_('Verizon Wireless ' + s.brinksId)] = byLoc[repNl_('Verizon Wireless ' + s.brinksId)] || w;
  });
  var raw;
  if (!src.db) {
    raw = readTab_('ACH_Raw').filter(function (r) { return r[0]; }).map(function (r) {
      return { date: normDate_(r[8]), bday: normDate_(r[1]), customer: String(r[2] || ''), loc: String(r[3] || ''), activity: String(r[6] || ''), amount: Number(r[9]) || 0 };
    }).filter(function (r) { var v = field === 'sent_to_ach' ? r.date : r.bday; return v >= from && v <= to; });
  } else {
    raw = repSupaAll_(src.conf, 'ach_raw?select=business_day,customer,location_name,activity,sent_to_ach,amount&' +
      field + '=gte.' + from + '&' + field + '=lte.' + to + '&order=key').map(function (r) {
      return { date: String(r.sent_to_ach || ''), bday: String(r.business_day || ''), customer: String(r.customer || ''), loc: String(r.location_name || ''),
        activity: String(r.activity || ''), amount: Number(r.amount) || 0 };
    });
  }
  return raw.map(function (r) {
    var m = r.loc.match(/\bWZ\d{3,4}[A-Z]?\b/i), wz = m ? m[0].toUpperCase() : (byLoc[repNl_(r.loc)] || '');
    var s = map[wz] || {};
    return { date: r.date, bday: r.bday, wz: wz, company: String(s.company || r.customer || '').trim(),
      store: String(s.name || r.loc.replace(/^Verizon Wireless\s*/i, '')), activity: r.activity, amount: r.amount, loc: r.loc };
  });
}

/** First provisional ACH credit (business day) per store. */
function repAchFirst_(src, sc) {
  var out = {};
  if (!src.db) {
    repAchRows_(src, sc, 'business_day', '0000-01-01', '9999-12-31').forEach(function (r) {
      if (r.wz && /provisional/i.test(r.activity) && (!out[r.wz] || r.bday < out[r.wz])) out[r.wz] = r.bday;
    });
    return out;
  }
  var map = sc.map.byWZ, byLoc = {};
  Object.keys(map).forEach(function (w) { if (map[w].location) byLoc[repNl_(map[w].location)] = w; if (map[w].brinksId) byLoc[repNl_('Verizon Wireless ' + map[w].brinksId)] = byLoc[repNl_('Verizon Wireless ' + map[w].brinksId)] || w; });
  supaReq_(src.conf, 'get', 'ach_first_credit?select=location_name,first_bday&limit=5000').forEach(function (r) {
    var loc = String(r.location_name || ''), m = loc.match(/\bWZ\d{3,4}[A-Z]?\b/i), wz = m ? m[0].toUpperCase() : (byLoc[repNl_(loc)] || '');
    if (wz && (!out[wz] || r.first_bday < out[wz])) out[wz] = String(r.first_bday);
  });
  return out;
}

/* ---------- ACH tie-out ---------- */

function repAch_(src, sc, all, from, to) {
  var rows = repAchRows_(src, sc, 'sent_to_ach', from, to).filter(function (r) { return r.wz ? sc.allowed[r.wz] : all; });
  var byDate = {}, byCo = {}, byStore = {}, tot = { items: 0, credits: 0, variance: 0, total: 0 };
  rows.forEach(function (r) {
    var prov = /provisional/i.test(r.activity);
    [[byDate, r.date], [byCo, r.company || '(unknown)'], [byStore, r.wz || r.store]].forEach(function (p) {
      var o = p[0][p[1]] = p[0][p[1]] || { key: p[1], items: 0, credits: 0, variance: 0, total: 0 };
      if (p[0] === byStore) { o.store = r.store; o.wz = r.wz; o.company = r.company; }
      o.items++; repAdd_(o, prov ? 'credits' : 'variance', r.amount); repAdd_(o, 'total', r.amount);
    });
    tot.items++; repAdd_(tot, prov ? 'credits' : 'variance', r.amount); repAdd_(tot, 'total', r.amount);
  });
  var vals = function (o) { return Object.keys(o).map(function (k) { return o[k]; }); };
  return { ok: true, report: 'ach', from: from, to: to, total: tot,
    byDate: vals(byDate).sort(function (a, b) { return a.key < b.key ? -1 : 1; }),
    byCompany: vals(byCo).sort(function (a, b) { return b.total - a.total; }),
    byStore: vals(byStore).sort(function (a, b) { return b.total - a.total; }),
    unmatched: rows.filter(function (r) { return !r.wz; }).length };
}

/* ---------- Missing deposits ---------- */

function repMissing_(src, sc, from, to, tol) {
  var firsts = repFirsts_(src, sc), out = {};
  repLogRange_(src, sc, from, to).forEach(function (r) {
    if (!deskIsOpen_(r) || r.finalDiff > -tol) return;
    var o = out[r.wz] = out[r.wz] || { wz: r.wz, store: r.store, company: r.company, dm: r.dm, days: [], rq: 0, deposited: 0, gap: 0 };
    o.days.push({ date: r.date, rq: r.rq, brinks: r.brinks, adj: r.adj === '' ? 0 : r.adj, gap: r.finalDiff, status: r.finalStatus });
    repAdd_(o, 'rq', r.rq); repAdd_(o, 'deposited', r.brinks + (r.adj === '' ? 0 : r.adj)); repAdd_(o, 'gap', r.finalDiff);
  });
  var lastDep = {}; Object.keys(firsts).forEach(function (w) { lastDep[w] = firsts[w].lastDep; });
  var list = Object.keys(out).map(function (w) {
    var o = out[w];
    o.days.sort(function (a, b) { return a.date < b.date ? -1 : 1; });
    o.oldest = o.days[0].date; o.count = o.days.length; o.lastDeposit = lastDep[w] || '';
    o.never = !lastDep[w];
    return o;
  }).sort(function (a, b) { return a.gap - b.gap; });
  var total = list.reduce(function (s, o) { return round2_(s + o.gap); }, 0);
  return { ok: true, report: 'missing', from: from, to: to, stores: list, total: total,
    days: list.reduce(function (s, o) { return s + o.count; }, 0) };
}

/* ---------- RQ vs Brinks vs ACH ---------- */

function repCompare_(src, sc, all, from, to) {
  var byCo = {}, byStore = {};
  var get = function (bucket, key, seed) {
    if (!bucket[key]) { var o = { key: key, rq: 0, brinks: 0, adj: 0, ach: 0 }; Object.keys(seed || {}).forEach(function (k) { o[k] = seed[k]; }); bucket[key] = o; }
    return bucket[key];
  };
  repLogRange_(src, sc, from, to).forEach(function (r) {
    var adj = r.adj === '' ? 0 : r.adj;
    [get(byCo, r.company || '(unknown)'), get(byStore, r.wz, { wz: r.wz, store: r.store, company: r.company, dm: r.dm })].forEach(function (o) {
      repAdd_(o, 'rq', r.rq); repAdd_(o, 'brinks', r.brinks); repAdd_(o, 'adj', adj);
    });
  });
  repAchRows_(src, sc, 'business_day', from, to).forEach(function (r) {
    if (!(r.wz ? sc.allowed[r.wz] : all)) return;
    repAdd_(get(byCo, r.company || '(unknown)'), 'ach', r.amount);
    if (r.wz) repAdd_(get(byStore, r.wz, { wz: r.wz, store: r.store, company: r.company, dm: (sc.map.byWZ[r.wz] || {}).dm || '' }), 'ach', r.amount);
  });
  var fin = function (o) { o.depGap = round2_(o.brinks + o.adj - o.rq); o.achGap = round2_(o.ach - o.rq); return o; };
  var vals = function (o) { return Object.keys(o).map(function (k) { return fin(o[k]); }); };
  var cos = vals(byCo).sort(function (a, b) { return b.rq - a.rq; });
  var tot = cos.reduce(function (t, o) { ['rq', 'brinks', 'adj', 'ach'].forEach(function (k) { repAdd_(t, k, o[k]); }); return t; }, { rq: 0, brinks: 0, adj: 0, ach: 0 });
  return { ok: true, report: 'compare', from: from, to: to, total: fin(tot), byCompany: cos,
    byStore: vals(byStore).sort(function (a, b) { return a.achGap - b.achGap; }) };
}

/* ---------- New safes: install → first deposit ---------- */

function repNewStores_(src, sc, since) {
  var firsts = repFirsts_(src, sc), achFirst = repAchFirst_(src, sc), st = {};
  Object.keys(firsts).forEach(function (w) {
    var f = firsts[w];
    st[w] = { wz: w, store: f.store, company: f.company, dm: f.dm, firstRq: f.firstRq, firstDep: f.firstDep, firstAch: achFirst[w] || '',
      rqSince: 0, deposited: 0, ach: 0 };
  });
  var list = Object.keys(st).map(function (w) {
    var o = st[w];
    o.first = [o.firstDep, o.firstAch].filter(String).sort()[0] || '';
    return o;
  }).filter(function (o) { return !o.first || o.first >= since; });
  var inList = {}; list.forEach(function (o) { inList[o.wz] = o; });
  repLogRange_(src, sc, since, '9999-12-31').forEach(function (r) {
    var o = inList[r.wz]; if (!o) return;
    if (r.store) { o.store = r.store; o.company = r.company; o.dm = r.dm; }
    repAdd_(o, 'rqSince', r.rq); repAdd_(o, 'deposited', r.brinks + (r.adj === '' ? 0 : r.adj));
  });
  repAchRows_(src, sc, 'business_day', since, '9999-12-31').forEach(function (r) {
    var o = inList[r.wz]; if (o && /provisional/i.test(r.activity)) repAdd_(o, 'ach', r.amount);
  });
  var day = function (a, b) { return Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 864e5); };
  list.forEach(function (o) {
    o.waitDays = o.first ? day(since, o.first) : day(since, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
    o.gap = round2_(Math.max(o.deposited, o.ach) - o.rqSince);
  });
  list = list.filter(function (o) { return o.rqSince > 0 || o.first; })
    .sort(function (a, b) { return (a.first ? 1 : 0) - (b.first ? 1 : 0) || a.gap - b.gap; });
  return { ok: true, report: 'newstores', since: since, stores: list,
    never: list.filter(function (o) { return !o.first; }).length };
}
