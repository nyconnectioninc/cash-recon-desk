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
  // Same report for the same stores within 10 minutes comes from cache (Sheets reads take 10-30 s).
  var cache = CacheService.getScriptCache(), scopeKey = Object.keys(sc.allowed).sort().join(',') + (all ? '*' : '');
  var key = 'rep:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    [kind, from, to, since, scopeKey].join('|'))).slice(0, 22);
  if (!b.fresh) { var hit = cache.get(key); if (hit) { var o = JSON.parse(hit); o.cachedAt = o.builtAt; return o; } }
  var tol = Number(getCfg_().TOLERANCE) || 5, out;
  switch (kind) {
    case 'ach':       out = repAch_(sc, all, from, to); break;
    case 'missing':   out = repMissing_(sc, from, to, tol); break;
    case 'compare':   out = repCompare_(sc, all, from, to); break;
    case 'newstores': out = repNewStores_(sc, since); break;
    default:          return { ok: false, error: 'unknown_report' };
  }
  out.builtAt = Date.now();
  try { var js = JSON.stringify(out); if (js.length < 95000) cache.put(key, js, 600); } catch (e) {}
  return out;
}

/* ---------- shared ---------- */

function repNl_(s) { return String(s || '').replace(/\s+/g, ' ').trim().toLowerCase(); }

/** ACH_Raw rows → {date, bday, wz, company, store, activity, amount}. wz '' when the location matches no store. */
function repAchRows_(sc) {
  var map = sc.map.byWZ, byLoc = {};
  Object.keys(map).forEach(function (w) {
    var s = map[w];
    if (s.location) byLoc[repNl_(s.location)] = w;
    if (s.brinksId) byLoc[repNl_('Verizon Wireless ' + s.brinksId)] = byLoc[repNl_('Verizon Wireless ' + s.brinksId)] || w;
  });
  return readTab_('ACH_Raw').filter(function (r) { return r[0]; }).map(function (r) {
    var loc = String(r[3] || ''), m = loc.match(/\bWZ\d{3,4}[A-Z]?\b/i);
    var wz = m ? m[0].toUpperCase() : (byLoc[repNl_(loc)] || '');
    var s = map[wz] || {};
    return { date: normDate_(r[8]), bday: normDate_(r[1]), wz: wz, company: String(s.company || r[2] || '').trim(),
      store: String(s.name || loc.replace(/^Verizon Wireless\s*/i, '')), activity: String(r[6] || ''), amount: Number(r[9]) || 0 };
  });
}

function repLog_(sc) {
  return deskLogRows_().map(deskRow_).filter(function (r) { return sc.allowed[r.wz]; });
}

function repAdd_(o, k, v) { o[k] = round2_((o[k] || 0) + v); }

/* ---------- ACH tie-out ---------- */

function repAch_(sc, all, from, to) {
  var rows = repAchRows_(sc).filter(function (r) {
    return r.date >= from && r.date <= to && (r.wz ? sc.allowed[r.wz] : all);
  });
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

function repMissing_(sc, from, to, tol) {
  var log = repLog_(sc), lastDep = {}, out = {};
  log.forEach(function (r) { if (r.brinks > 0 && (!lastDep[r.wz] || r.date > lastDep[r.wz])) lastDep[r.wz] = r.date; });
  log.forEach(function (r) {
    if (r.date < from || r.date > to || !deskIsOpen_(r) || r.finalDiff > -tol) return;
    var o = out[r.wz] = out[r.wz] || { wz: r.wz, store: r.store, company: r.company, dm: r.dm, days: [], rq: 0, deposited: 0, gap: 0 };
    o.days.push({ date: r.date, rq: r.rq, brinks: r.brinks, adj: r.adj === '' ? 0 : r.adj, gap: r.finalDiff, status: r.finalStatus });
    repAdd_(o, 'rq', r.rq); repAdd_(o, 'deposited', r.brinks + (r.adj === '' ? 0 : r.adj)); repAdd_(o, 'gap', r.finalDiff);
  });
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

function repCompare_(sc, all, from, to) {
  var byCo = {}, byStore = {};
  var get = function (bucket, key, seed) {
    if (!bucket[key]) { var o = { key: key, rq: 0, brinks: 0, adj: 0, ach: 0 }; Object.keys(seed || {}).forEach(function (k) { o[k] = seed[k]; }); bucket[key] = o; }
    return bucket[key];
  };
  repLog_(sc).forEach(function (r) {
    if (r.date < from || r.date > to) return;
    var adj = r.adj === '' ? 0 : r.adj;
    [get(byCo, r.company || '(unknown)'), get(byStore, r.wz, { wz: r.wz, store: r.store, company: r.company, dm: r.dm })].forEach(function (o) {
      repAdd_(o, 'rq', r.rq); repAdd_(o, 'brinks', r.brinks); repAdd_(o, 'adj', adj);
    });
  });
  repAchRows_(sc).forEach(function (r) {
    if (r.bday < from || r.bday > to || !(r.wz ? sc.allowed[r.wz] : all)) return;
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

function repNewStores_(sc, since) {
  var log = repLog_(sc), st = {};
  var s = function (w, r) { return st[w] = st[w] || { wz: w, store: r.store, company: r.company, dm: r.dm, firstRq: '', firstDep: '', firstAch: '', rqSince: 0, deposited: 0, ach: 0 }; };
  log.forEach(function (r) {
    var o = s(r.wz, r);
    if (r.rq > 0 && (!o.firstRq || r.date < o.firstRq)) o.firstRq = r.date;
    if (r.brinks > 0 && (!o.firstDep || r.date < o.firstDep)) o.firstDep = r.date;
  });
  repAchRows_(sc).forEach(function (r) {
    if (!r.wz || !st[r.wz] || !/provisional/i.test(r.activity)) return;
    var o = st[r.wz];
    if (!o.firstAch || r.bday < o.firstAch) o.firstAch = r.bday;
    if (r.bday >= since) repAdd_(o, 'ach', r.amount);
  });
  var list = Object.keys(st).map(function (w) {
    var o = st[w];
    o.first = [o.firstDep, o.firstAch].filter(String).sort()[0] || '';
    return o;
  }).filter(function (o) { return !o.first || o.first >= since; });
  log.forEach(function (r) {
    var o = st[r.wz];
    if (!o || r.date < since || list.indexOf(o) < 0) return;
    repAdd_(o, 'rqSince', r.rq); repAdd_(o, 'deposited', r.brinks + (r.adj === '' ? 0 : r.adj));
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
