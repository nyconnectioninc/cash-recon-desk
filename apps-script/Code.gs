/**
 * Brinks Cash Recon — engine (Google Apps Script, bound to "Brinks Deposit Recon – Control Sheet")
 *
 * Daily flow (trigger every 15 min, 6:00–11:00 AM ET):
 *   1. ingestRQ()      — new RQ Cash Audit files in Drive "Brinks Recon/RQ Cash Audit" -> RQ_Raw
 *   2. ingestBrinks()  — new Brinks "Deposit Report" emails in Gmail -> Brinks_Raw (deduped by bag barcode)
 *   3. When BOTH yesterday's RQ file and a Brinks report dated today exist:
 *        reconcile yesterday + 2 prior days (late bags re-assign) -> Daily_Log
 *        send the alert for yesterday once (TEST_MODE: admin only)
 *   4. 10:45 AM: if anything is still missing, email the admin.
 *
 * Manual columns in Daily_Log (Manual Adj $, Adj Reason, Adj By, Note) are NEVER overwritten.
 */

// ───────────────────────── CONFIG ─────────────────────────
var SHEET_ID = '1GqU-YrYVZax1sH5p7qaTZgDWr3Nmnx4uWBHHgNOk1Oo';   // Brinks Deposit Recon – Control Sheet
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
var TABS = { MAP: 'Store Map', CFG: 'Config', RQ: 'RQ_Raw', BR: 'Brinks_Raw', LOG: 'Daily_Log', RUN: 'Run_Log' };
var DEFAULT_CFG = {
  TEST_MODE: 'TRUE',                 // TRUE = alerts go to ADMIN_EMAIL only
  ADMIN_EMAIL: '',                   // blank = the account running the script
  EXTRA_ALERT_TO: '',                // comma-separated, added when TEST_MODE is FALSE
  RECON_TEAM: '',                    // comma-separated, ALWAYS get the daily alert (back-office deposit matchers)
  SM_ALERTS: 'issues',               // store-manager emails: issues = only stores with a problem · all = every store daily · off
  TOLERANCE: '5',                    // $ — differences within this are reconciled as "MATCH (coins)"
  NEXT_MORNING_CUTOFF_HOUR: '11',    // bags created before this hour count for the PREVIOUS business day
  RQ_FOLDER_PATH: 'Brinks Recon/RQ Cash Audit',
  BRINKS_FOLDER_PATH: 'Brinks Recon/Brinks Deposits',
  BRINKS_QUERY: 'from:no-reply@brinksinc.com subject:"Deposit Report" has:attachment newer_than:10d',
  DEVICE_QUERY: 'from:no-reply@brinksinc.com subject:"Device Activity" has:attachment newer_than:10d',   // all safe types (bags + smart safes)
  BRINKS_IMPORT_PATH: 'Brinks Recon/Brinks Imports',   // drop a manual Device Activity / Deposit Report export here
  ACH_QUERY: 'from:brinksinc.com subject:ACH has:attachment newer_than:10d',   // Brinks ACH report (backup source for smart safes)
  ACH_FOLDER_PATH: 'Brinks Recon/ACH Reports',         // or drop an ACH report export here
  RECHECK_DAYS: '3',                 // re-reconcile this many recent days each run (late bags)
  MISSING_FILE_ALERT_HOUR: '11',     // after this hour, email admin if inputs still missing
  DEVICE_WAIT_HOUR: '15',            // hold the recon email for the Brinks Device Activity report until (this hour - 15 min), then send with a warning
  ALERT_SEND_HOUR: '12',             // daily recon email goes out at/after this hour (recon itself keeps refreshing from 6 AM)
  RUN_END_HOUR: '15',                // runDaily stops acting at this hour (checks every 15 min until then)
  MONTHLY_REPORTS_TO: '',            // monthly sales + checks emails (comma-separated)
  MAIL_VIA: 'outlook'                // outlook = send recon emails from the work account via the Zapier relay (falls back to Gmail) · gmail = Gmail only
};

var LOG_HEADERS = ['Date', 'WZ #', 'Store', 'Company', 'DM', 'RQ Deposit', 'Brinks Declared', 'Difference',
  'Status', 'Bags', 'Auto Notes', 'Manual Adj $', 'Adj Reason', 'Adj By', 'Note', 'Final Difference', 'Final Status', 'Updated'];
var MANUAL_COLS = [11, 12, 13, 14]; // 0-based: Manual Adj $, Adj Reason, Adj By, Note
var RQ_HEADERS = ['Business Date', 'WZ #', 'Location', 'Transaction #', 'Created On', 'Employee', 'Deposit', 'Entered', 'Expected', 'Float', 'Source File'];
var BR_HEADERS = ['Barcode', 'Business Day', 'Created At', 'Store ID', 'Location Name', 'Created By', 'Status', 'Declared',
  'Verified', 'Variance', 'Comments', 'Bag Received', 'Assigned Date', 'Assigned WZ', 'Assign Note', 'Report Date', 'Source Msg',
  'Location #', 'Deposit Type'];

// ───────────────────────── MENU / TRIGGERS ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Cash Recon')
    .addItem('Run now (ingest + recon + alert if ready)', 'runDaily')
    .addItem('Re-run recon for a date…', 'promptReconDate')
    .addItem('Ingest only (no alert)', 'ingestAll')
    .addItem('Load new files + re-run last 14 days', 'achCatchUp')
    .addSeparator()
    .addItem('Set up tabs', 'setupTabs')
    .addItem('Install daily triggers', 'installTriggers')
    .addSeparator()
    .addItem('Set Supabase key…', 'supaSetKey')
    .addToUi();
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runDaily') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runDaily').timeBased().everyMinutes(15).create();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'onOpen') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onOpen').forSpreadsheet(SHEET_ID).onOpen().create();   // adds the Cash Recon menu to the sheet
  logRun('Triggers installed (runDaily every 15 min; acts 6 AM until RUN_END_HOUR; email at ALERT_SEND_HOUR)');
}

function promptReconDate() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Re-run recon', 'Business date (YYYY-MM-DD):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var d = r.getResponseText().trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) { ui.alert('Use YYYY-MM-DD'); return; }
  ingestAll();
  reconcileAndWrite_(d);
  ui.alert('Recon updated for ' + d + ' — see Daily_Log.');
}

// ───────────────────────── MAIN ─────────────────────────
function runDaily() {
  if (!engineBegin_()) return;            // another engine run is still going
  try {
    try { sheetOutboxFlush_(); } catch (eOut) { console.log('outbox flush: ' + eOut.message); }   // dashboard edits into the Sheet before recon reads it
    var tz = Session.getScriptTimeZone();
    var now = new Date();
    var hour = Number(Utilities.formatDate(now, tz, 'H'));
    var cfg = getCfg_();
    var endHour = Number(cfg.RUN_END_HOUR) || 15, sendHour = Number(cfg.ALERT_SEND_HOUR) || 12;
    if (hour < 6 || hour >= endHour) return;                  // quiet outside the 6 AM – RUN_END_HOUR window

    try { ensureHealthTrigger_(); } catch (e) { logRun('Health trigger: ' + e.message); }
    try { ensureRelayCheckTrigger_(); } catch (e) { logRun('Relay-check trigger: ' + e.message); }
    // Config SEND_TO_DMS_NOW = yyyy-MM-dd → send that day's recon to the live list once (DMs only, no SM emails), even in TEST_MODE
    var dmRaw = String(cfg.SEND_TO_DMS_NOW || '').trim(), dmDay = /^\d{4}-\d{2}-\d{2}/.test(dmRaw) ? dmRaw.slice(0, 10)
      : (dmRaw && !isNaN(new Date(dmRaw)) ? Utilities.formatDate(new Date(dmRaw), tz, 'yyyy-MM-dd') : ''), p0 = PropertiesService.getScriptProperties();
    if (/^\d{4}-\d{2}-\d{2}$/.test(dmDay) && p0.getProperty('dm_sent_' + dmDay) !== '1') {
      p0.setProperty('dm_sent_' + dmDay, '1');
      sendAlert_(dmDay, { forceLive: true, skipStores: true });
    }
    setupTabs();
    var props = PropertiesService.getScriptProperties();
    var sig0 = dataSig_();
    ingestAll();
    var changed = dataSig_() !== sig0 || props.getProperty('recon_sig') !== dataSig_();
    var today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    var target = addDays_(today, -1);
    var haveRQ = rqDates_().indexOf(target) >= 0;
    var haveBR = brinksReportDates_().indexOf(today) >= 0;
    // Smart-safe drops are only on the Device Activity report. Without it every smart-safe store looks like a missing
    // deposit, so hold the email until it lands (or DEVICE_WAIT_HOUR, then send with a warning banner).
    var haveDev = !cfg.DEVICE_QUERY || props.getProperty('dev_report_' + today) === '1';
    var devWait = Number(cfg.DEVICE_WAIT_HOUR) || 15, devOk = haveDev || hour * 60 + Number(Utilities.formatDate(now, tz, 'm')) >= devWait * 60 - 15;
    if (haveRQ && haveBR && !haveDev && hour >= sendHour && props.getProperty('alert_sent_' + target) !== '1' && props.getProperty('dev_missing_sent_' + today) !== '1') {
      props.setProperty('dev_missing_sent_' + today, '1');
      adminMail_('⏸ Recon email on hold — Brinks Device Activity report not in yet',
        'The Brinks "Device Activity Report" (smart-safe drops) has not arrived today, so smart-safe stores would all show MISSING DEPOSIT.\n\n' +
        'The ' + target + ' recon email is on hold until it lands. If it is still missing at ' + (devWait - 1) + ':45, the email goes out with a warning banner.\n\n' +
        'To fix now: in the Brinks portal run the Device Activity Report for ' + target + ' and email it (as an attachment) to jonsanchez0009@gmail.com with "Device Activity" in the subject — it is picked up within 15 minutes.');
    }

    // Once yesterday's email is out, only re-run the (slow, lock-holding) recon when new data actually arrived,
    // so the dashboard's saves aren't blocked by a 6-minute run every 15 minutes.
    if (haveRQ && haveBR && props.getProperty('alert_sent_' + target) === '1' && !changed) return;
    if (haveRQ && haveBR) {
      // Yesterday first, so the email never waits on the older re-checks (each day takes ~1-3 min with ~100 stores
      // and a run is capped at 6 min). Older days are re-checked with whatever time is left; the next run continues.
      var t0 = now.getTime(), n = Number(cfg.RECHECK_DAYS) || 3, win = [target];
      var due = hour >= sendHour && devOk && props.getProperty('alert_sent_' + target) !== '1';
      var sendOpts = haveDev ? {} : { noDevice: true };
      // Send time and yesterday was already reconciled by an earlier run today: send FIRST, so a slow or
      // timed-out run can never hold the email back. The recon below still refreshes Daily_Log.
      var reconAt = Number(props.getProperty('reconciled_' + target)) || 0;
      if (due && reconAt && Utilities.formatDate(new Date(reconAt), tz, 'yyyy-MM-dd') === today) {
        sendAlert_(target, sendOpts); props.setProperty('alert_sent_' + target, '1'); due = false;
      }
      reconcileAndWrite_(target);
      props.setProperty('reconciled_' + target, String(Date.now()));
      if (due) netWindow_([target]);
      if (due) { sendAlert_(target, sendOpts); props.setProperty('alert_sent_' + target, '1'); }   // email waits for ALERT_SEND_HOUR
      for (var i = 1; i < n; i++) {
        if (Date.now() - t0 > 240000) { logRun('Re-check of older days deferred to the next run (time limit)'); break; }
        var d = addDays_(target, -i); reconcileAndWrite_(d); win.push(d);
      }
      if (win.length > 1) netWindow_(win);
      props.setProperty('recon_sig', dataSig_());   // this data is reconciled; next full run only when new rows land
    } else if (hour >= Number(cfg.MISSING_FILE_ALERT_HOUR) && props.getProperty('missing_sent_' + target) !== '1') {
      var miss = [];
      if (!haveRQ) miss.push('RQ Cash Audit file for ' + target + ' (check the Mac mini — ~/Library/Logs/rq-pull.log)');
      if (!haveBR) miss.push('Brinks Deposit Report email for ' + today);
      adminMail_( '⚠️ Cash Recon blocked — missing input for ' + target,
        'The recon for ' + target + ' could not run because these inputs are missing:\n\n• ' + miss.join('\n• ') +
        '\n\nIt will run automatically as soon as they arrive (checks every 15 min until ' + endHour + ':00; the recon email goes out at ' + sendHour + ':00 or as soon as inputs arrive after that), or use Cash Recon → Run now.');
      props.setProperty('missing_sent_' + target, '1');
      logRun('Missing inputs for ' + target + ': ' + miss.join(' | '));
    }
    PropertiesService.getScriptProperties().deleteProperty('transient_errs');   // clean run
  } catch (e) {
    logRun('ERROR ' + e.message + '\n' + e.stack);
    // Google-side hiccups (Sheets/Drive timed out, server error) clear on the next 15-min run: email only if 3 runs in a row fail.
    var transient = /Service \w+ (timed out|failed)|Server error|try again later|temporarily unavailable|Address unavailable|Internal Error|Backend Error|Rate Limit|Service unavailable|Exceeded maximum execution|API call to \w+\.\w+\.\w+ failed/i.test(e.message);
    var p2 = PropertiesService.getScriptProperties(), n = transient ? (Number(p2.getProperty('transient_errs')) || 0) + 1 : 0;
    if (transient) p2.setProperty('transient_errs', String(n));
    if (!transient || n === 3) adminMail_( '❌ Cash Recon error' + (transient ? ' (3 runs in a row)' : ''), e.message + '\n\n' + e.stack);
  } finally {
    engineEnd_();
  }
}

/** Manual catch-up: ingest everything, reconcile the last RECHECK_DAYS days ending yesterday, send yesterday's alert (ignores the morning window). */
function catchUp() {
  setupTabs();
  ingestAll();
  var tz = Session.getScriptTimeZone();
  var target = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  var n = Number(getCfg_().RECHECK_DAYS) || 3;
  var win = [];
      for (var i = n - 1; i >= 0; i--) { win.push(addDays_(target, -i)); reconcileAndWrite_(addDays_(target, -i)); }
      netWindow_(win);
  sendAlert_(target);
  PropertiesService.getScriptProperties().setProperty('alert_sent_' + target, '1');
}

/** Find a Gmail label case-insensitively; create it (or a safe fallback name) if missing. */
function gmailLabel_(name) {
  var all = GmailApp.getUserLabels();
  for (var i = 0; i < all.length; i++) if (all[i].getName().toLowerCase() === name.toLowerCase()) return all[i];
  try { return GmailApp.createLabel(name); }
  catch (e) {
    var alt = name.replace('/', ' - ');
    for (var j = 0; j < all.length; j++) if (all[j].getName().toLowerCase() === alt.toLowerCase()) return all[j];
    return GmailApp.createLabel(alt);
  }
}

/** Re-run recon + net matching for the window ending yesterday. Sends NO email. */
function reconOnly() {
  ingestAll();
  var tz = Session.getScriptTimeZone();
  var target = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  var n = Number(getCfg_().RECHECK_DAYS) || 3, win = [];
  for (var i = n - 1; i >= 0; i--) { win.push(addDays_(target, -i)); reconcileAndWrite_(addDays_(target, -i)); }
  netWindow_(win);
}

function ingestAll() {
  ingestRQ(); ingestBrinks();
  try { ingestACH(); } catch (e) { logRun('ACH ingest error: ' + e.message); }
  try { if (typeof ingestPickups === 'function') ingestPickups(); } catch (e) { logRun('Pickups ingest error: ' + e.message); }
}

// ───────────────────────── INGEST: RQ ─────────────────────────
function ingestRQ() {
  var cfg = getCfg_();
  var folder = folderByPath_(cfg.RQ_FOLDER_PATH, false);
  if (!folder) { logRun('RQ folder not found: ' + cfg.RQ_FOLDER_PATH); return; }
  var props = PropertiesService.getScriptProperties();
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    var m = f.getName().match(/^cash-audit-trail_(\d{4}-\d{2}-\d{2})\.xlsx$/);
    if (!m) continue;
    var key = 'rq_' + f.getId() + '_' + f.getLastUpdated().getTime();
    if (props.getProperty(key)) continue;
    var rows = xlsxToValues_(f.getBlob(), f.getName());
    if (rows.some(function (r) { return /No Results Found/i.test(r.join(' ')); })) {
      // Closed day (e.g. Thanksgiving): RQ returns "No Results Found". Record the day as received with 0 cashouts.
      replaceRowsByDate_(TABS.RQ, RQ_HEADERS, 0, m[1], []);
      var cl = rqClosedDays_(); if (cl.indexOf(m[1]) < 0) cl.push(m[1]);
      props.setProperty('rq_closed_days', JSON.stringify(cl.slice(-60)));
      props.setProperty(key, '1');
      props.setProperty('rq_recv_' + m[1], String(f.getDateCreated().getTime()));
      logRun('RQ ' + f.getName() + ': No Results Found — 0 cashouts (stores closed)');
      continue;
    }
    var parsed = parseRQRows(rows, m[1], f.getName());
    var bad = rqFileProblem_(parsed, m[1]);
    if (bad) {                                   // wrong / partial file: keep yesterday's good data, tell the admin once
      logRun('RQ file REJECTED ' + f.getName() + ': ' + bad);
      if (!props.getProperty('rqbad_' + key)) {
        props.setProperty('rqbad_' + key, '1');
        try {
          sendMail_({ to: adminEmail_(), subject: '⚠️ RQ file rejected — ' + f.getName(),
            htmlBody: '<p>The RQ Cash Audit file <b>' + f.getName() + '</b> was <b>not imported</b>: ' + bad + '.</p>' +
              '<p>Nothing was overwritten. Most likely a custom Cash Audit Trail run in Hub got picked up. Fix: in Hub re-run the ' +
              '"Yesterday · all stores · CASHOUT" report, export it, name it <code>' + f.getName() + '</code> and replace the file in ' +
              '<i>Brinks Recon › RQ Cash Audit</i>, then run catchUp (or wait for the next run).</p>' });
        } catch (e) { logRun('RQ reject email failed: ' + e.message); }
      }
      continue;
    }
    replaceRowsByDate_(TABS.RQ, RQ_HEADERS, 0, m[1], parsed);
    props.setProperty(key, '1');
    props.setProperty('rq_recv_' + m[1], String(f.getDateCreated().getTime()));
    logRun('RQ ingested ' + f.getName() + ': ' + parsed.length + ' cashouts');
  }
}

/** Sanity check before an RQ file replaces a day: right dates inside, and (close to) all stores. '' = OK. */
function rqFileProblem_(parsed, bizDate) {
  if (!parsed.length) return 'it has no cashout rows';
  var tz = Session.getScriptTimeZone(), next = Utilities.formatDate(new Date(new Date(bizDate + 'T12:00:00').getTime() + 864e5), tz, 'yyyy-MM-dd');
  var dOf = function (v) {
    if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    var s = String(v).trim(), a = s.match(/^(\d{4})-(\d{2})-(\d{2})/), b = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    return a ? a[0] : b ? b[3] + '-' + ('0' + b[1]).slice(-2) + '-' + ('0' + b[2]).slice(-2) : '';
  };
  var seen = {}, ok = 0, dated = 0, other = {};
  parsed.forEach(function (r) { var d = dOf(r[4]); if (r[1]) seen[r[1]] = 1; if (!d) return; dated++;
    if (d === bizDate || d === next) ok++; else other[d] = (other[d] || 0) + 1; });
  if (dated && ok / dated < 0.8) return 'only ' + ok + ' of ' + dated + ' cashouts are dated ' + bizDate + ' (file also has ' + Object.keys(other).sort().join(', ') + ')';
  var smap = loadStoreMap_(), active = Object.keys(smap.byWZ).filter(function (w) { return smap.byWZ[w].active; }).length;
  var n = Object.keys(seen).length, min = Math.max(5, Math.floor(active * 0.5));
  if (n < min) return 'it only covers ' + n + ' stores (expected about ' + active + ' — looks filtered)';
  return '';
}

/** Pure: Cash Audit Trail rows -> RQ_Raw rows. */
function parseRQRows(rows, bizDate, fileName) {
  var h = rows[0].map(function (x) { return String(x).trim(); });
  var c = function (name) { var i = h.indexOf(name); if (i < 0) throw new Error('RQ column missing: ' + name); return i; };
  var iLoc = c('Location'), iCre = c('Created On'), iTx = c('Transaction Number'), iEmp = c('Signed In Employee'),
      iDep = c('Deposit'), iEnt = c('EnteredAmount'), iExp = c('ExpectedAmount'), iFl = c('Float Retained'), iType = c('Transaction Type');
  var out = [];
  for (var r = 1; r < rows.length; r++) {
    var row = rows[r];
    if (!row[iLoc]) continue;
    if (row[iType] && String(row[iType]).toUpperCase() !== 'CASHOUT') continue;
    var m = String(row[iLoc]).match(/(WZ\d+[A-Z]?)\s*$/);
    out.push([bizDate, m ? m[1] : '', row[iLoc], row[iTx], row[iCre], row[iEmp],
      num_(row[iDep]), num_(row[iEnt]), num_(row[iExp]), num_(row[iFl]), fileName]);
  }
  return out;
}

// ───────────────────────── INGEST: BRINKS ─────────────────────────
function ingestBrinks(query) {
  var cfg = getCfg_();
  if (!query) {
    ingestBrinks(cfg.BRINKS_QUERY);
    if (cfg.DEVICE_QUERY) ingestBrinks(cfg.DEVICE_QUERY);
    ingestBrinksImports_();
    return;
  }
  var props = PropertiesService.getScriptProperties();
  var outFolder = folderByPath_(cfg.BRINKS_FOLDER_PATH, true);
  var label = gmailLabel_('Brinks/Processed');
  var threads = GmailApp.search(query || cfg.BRINKS_QUERY);
  threads.forEach(function (t) {
    t.getMessages().forEach(function (msg) {
      if (props.getProperty('br_' + msg.getId())) return;
      var reportDate = Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var count = 0;
      try {
        msg.getAttachments().forEach(function (att) {
          if (!/\.xlsx?$/i.test(att.getName())) return;
          var rows = xlsxToValues_(att.copyBlob(), att.getName());
          var parsed = parseBrinksRows(rows, reportDate, msg.getId());
          outFolder.createFile(att.copyBlob()).setName('Brinks_' + att.getName().replace(/\.xlsx?$/i, '').replace(/\W+/g, '_') + '_' + reportDate + '.xlsx');
          upsertBrinks_(parsed);
          activateNewInstalls_(parsed);
          count += parsed.length;
        });
      } catch (e) {
        if (/Deposit Barcode/.test(e.message)) { props.setProperty('br_' + msg.getId(), 'not-a-bag-report'); return; }   // other Brinks report (no barcodes)
        logRun('Brinks email ' + reportDate + ' skipped: ' + e.message); return;
      }
      props.setProperty('br_' + msg.getId(), reportDate);
      if (query === cfg.DEVICE_QUERY) props.setProperty('dev_report_' + reportDate, '1');
      addBrinksReportDate_(reportDate, msg.getDate());
      t.addLabel(label);
      logRun('Brinks ingested (email ' + reportDate + '): ' + count + ' bags');
    });
  });
}

/** Pure: Brinks Deposit Report rows -> Brinks_Raw rows (assignment columns blank). */
function parseBrinksRows(rows, reportDate, msgId) {
  var hr = -1;
  for (var r = 0; r < Math.min(rows.length, 30); r++) if (rows[r].map(function (v) { return String(v).trim(); }).indexOf('Business Day') >= 0) { hr = r; break; }
  if (hr < 0) throw new Error('Brinks header row not found');
  var h = rows[hr].map(function (x) { return String(x).trim(); });
  var c = function (name, re, optional) {
    var i = h.indexOf(name);
    if (i < 0 && re) for (var k = 0; k < h.length; k++) if (re.test(h[k])) { i = k; break; }
    if (i < 0 && !optional) throw new Error('Brinks column missing: ' + name + ' (headers: ' + h.filter(String).join(', ') + ')');
    return i;
  };
  var iBD = c('Business Day', /business/i), iCA = c('Created At', /created (at|on|date)|date created/i), iSID = c('Store ID', /store ?id|store ?#/i),
      iLN = c('Location Name', /location/i), iBC = c('Deposit Barcode', /barcode|^bag/i), iBy = c('Created By', /created by|user/i, true),
      iSt = c('Status', /status/i, true), iDec = c('Declared', /declared|transaction total|deposit amount/i), iVer = c('Verified', /verified/i, true), iVar = c('Variance', /variance/i, true),
      iCom = c('Comments', /comment/i, true), iRec = c('Bag Received Date', /received/i, true),
      iLoc = c('Location Number', /location (number|no|#)/i, true), iTyp = c('Deposit Type', /deposit type/i, true);
  var g = function (x, i) { return i < 0 ? '' : x[i]; };
  var out = [], lastBD = '';
  for (var r2 = hr + 1; r2 < rows.length; r2++) {
    var x = rows[r2];
    if (x[iBD] !== '' && x[iBD] != null) lastBD = x[iBD];      // Device Activity email lists Business Day once per group
    if (!x[iBC] || !x[iCA]) continue;
    x = x.slice(); x[iBD] = lastBD;
    var code = String(x[iBC]).trim(), type = String(g(x, iTyp) || '').trim(), loc = String(g(x, iLoc) || '').trim(), by = g(x, iBy),
        st = String(g(x, iSt) || 'ACH').trim(), amt = num_(x[iDec]);
    if (/safedeposit/i.test(type) || /\s/.test(code)) {          // smart safe (bill feeder): no bag barcode, "Created By" is the device #
      var t = x[iCA] instanceof Date ? x[iCA].getTime() : new Date(x[iCA]).getTime();
      code = 'SD-' + (loc || String(x[iSID]).trim()) + '-' + Math.floor(t / 1000) + '-' + amt;
      type = 'SafeDeposit (device ' + by + ')'; by = '';
      if (amt <= 1) st = 'Test';                                  // $1 install test deposits
    }
    out.push([code, x[iBD], x[iCA], String(x[iSID]).trim(), String(x[iLN]).trim(), by, st,
      amt, g(x, iVer) === '' ? '' : num_(x[iVer]), g(x, iVar) === '' ? '' : num_(x[iVar]), g(x, iCom) || '', g(x, iRec) || '',
      '', '', '', reportDate, msgId, loc, type]);
  }
  return out;
}

function upsertBrinks_(parsed) {
  var sh = sheet_(TABS.BR, BR_HEADERS);
  if (sh.getLastColumn() < BR_HEADERS.length) sh.getRange(1, 1, 1, BR_HEADERS.length).setValues([BR_HEADERS]).setFontWeight('bold');
  var data = sh.getDataRange().getValues();
  var idx = {};
  for (var i = 1; i < data.length; i++) idx[data[i][0]] = i + 1;
  var appends = [];
  parsed.forEach(function (row) {
    if (idx[row[0]]) {
      var rn = idx[row[0]];
      var old = sh.getRange(rn, 1, 1, BR_HEADERS.length).getValues()[0];
      row[12] = old[12]; row[13] = old[13]; row[14] = old[14];     // keep assignment columns
      [5, 8, 9, 10, 11, 17, 18].forEach(function (k) { if (row[k] === '' || row[k] == null) row[k] = old[k]; });   // one report fills what the other lacks
      sh.getRange(rn, 1, 1, row.length).setValues([row]);         // status/verified may change
    } else appends.push(row);
  });
  if (appends.length) sh.getRange(sh.getLastRow() + 1, 1, appends.length, appends[0].length).setValues(appends);
}

// ───────────────────────── RECON ─────────────────────────
function reconcileAndWrite_(bizDate) {
  var cfg = getCfg_();
  var map = loadStoreMap_();
  var rq = readTab_(TABS.RQ);
  var brSheet = sheet_(TABS.BR, BR_HEADERS);
  var br = brSheet.getDataRange().getValues().slice(1);
  var tz = Session.getScriptTimeZone();

  var result = reconcileCore(bizDate, rq, br, map, {
    tolerance: Number(cfg.TOLERANCE) || 5,
    cutoffHour: Number(cfg.NEXT_MORNING_CUTOFF_HOUR) || 11,
    fmt: function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); },
    hour: function (d) { return Number(Utilities.formatDate(d, tz, 'H')); }
  });

  // write assignments back to Brinks_Raw (only for bags assigned to this date)
  if (result.assignments.length) {
    var byCode = {};
    result.assignments.forEach(function (a) { byCode[a.barcode] = a; });
    var vals = brSheet.getRange(2, 1, br.length, 15).getValues(), lo = -1, hi = -1;
    for (var i = 0; i < vals.length; i++) {
      var a = byCode[vals[i][0]];
      if (a) { vals[i][12] = a.date; vals[i][13] = a.wz; vals[i][14] = a.note; if (lo < 0) lo = i; hi = i; }
    }
    if (lo >= 0) brSheet.getRange(lo + 2, 13, hi - lo + 1, 3).setValues(vals.slice(lo, hi + 1).map(function (r) { return [r[12], r[13], r[14]]; }));
  }
  upsertDailyLog_(bizDate, result.rows);
  logRun('Recon ' + bizDate + ': ' + JSON.stringify(result.summary));
  return result;
}

/**
 * Pure core. rqRows = RQ_Raw values (no header). brRows = Brinks_Raw values (no header).
 * map = { byWZ: {WZ: {name, company, dm, dmEmail, active, brinksId, location}}, byBrinksId: {id: [WZ...]} }
 */
function reconcileCore(bizDate, rqRows, brRows, map, opt) {
  // 1. RQ deposits per WZ for the date
  var rqBy = {};
  rqRows.forEach(function (r) {
    if (normDate_(r[0], opt) !== bizDate || !r[1]) return;
    rqBy[r[1]] = (rqBy[r[1]] || 0) + (Number(r[6]) || 0);
  });

  // 1a. Range deposits: a bag whose comment covers a date range ("1556 Cash 10/30 - 11/05") is split across those days
  var rng = rangeDeposits_(bizDate, rqRows, brRows, map, opt);
  brRows = brRows.filter(function (b) { return !rng.skip[String(b[0])]; });

  // 2. Brinks bags -> business date (+ candidate stores)
  var bags = [];
  // 1b. Strongest evidence: same employee + same amount as an RQ cashout (beats Brinks Store ID and created date)
  var empMatch = {}, usedTx = {};
  var nm = function (s) { return String(s || '').toLowerCase().replace(/[^a-z]/g, ''); };
  var outs = rqRows.filter(function (r) { return r[1] && r[5] && Number(r[6]) > 0 && map.byWZ[String(r[1])]; })
    .map(function (r) { return { date: normDate_(r[0], opt), wz: String(r[1]), emp: nm(r[5]), amt: Number(r[6]), tx: String(r[3]) }; });
  brRows.filter(function (b) { return b[0] && b[5] && !brSkip_(b); })
    .map(function (b) { return { b: b, t: b[2] instanceof Date ? b[2] : new Date(b[2]) }; })
    .sort(function (x, y) { return x.t - y.t; })
    .forEach(function (o) {
      var emp = nm(o.b[5]), amt = Number(o.b[7]) || 0, cd = opt.fmt(o.t), lo = addDays_(cd, -14);
      var hit = outs.filter(function (x) { return !usedTx[x.tx] && x.emp === emp && Math.abs(x.amt - amt) <= 1 && x.date <= cd && x.date >= lo; })
        .sort(function (x, y) { return x.date < y.date ? 1 : x.date > y.date ? -1 : 0; })[0];
      if (!hit) return;
      usedTx[hit.tx] = 1;
      var sid = String(o.b[3]).trim(), def = brCands_(o.b, map);
      var notes = [];
      if (def.length !== 1 || def[0] !== hit.wz) notes.push("Brinks ID '" + sid + "' \u2192 matched to " + o.b[5] + "'s cashout");
      if (hit.date !== bagDate_(o.b, opt).date) notes.push('late drop (cashout ' + hit.date + ')');
      empMatch[o.b[0]] = { date: hit.date, wz: hit.wz, note: notes.join('; ') };
    });
  // 1c. No employee match: exact amount (\u00b1$1) vs an unmatched cashout at the bag's store(s) in the prior 14 days (catches late drops)
  var rqMax = outs.reduce(function (m, x) { return x.date > m ? x.date : m; }, '');
  brRows.filter(function (b) {
    if (!b[0] || empMatch[b[0]] || brSkip_(b) || !(Number(b[7]) > 0)) return false;
    var n = brCands_(b, map).length;
    return n > 1 || (n === 1 && bagDate_(b, opt).date <= rqMax);   // single store: only once that day's RQ is in, so its own cashout gets first claim
  })
    .map(function (b) { return { b: b, t: b[2] instanceof Date ? b[2] : new Date(b[2]) }; })
    .sort(function (x, y) { return x.t - y.t; })
    .forEach(function (o) {
      var sid = String(o.b[3]).trim(), cands = brCands_(o.b, map), amt = Number(o.b[7]) || 0, cd = opt.fmt(o.t), lo = addDays_(cd, -14);
      var hit = outs.filter(function (x) { return !usedTx[x.tx] && cands.indexOf(x.wz) >= 0 && Math.abs(x.amt - amt) <= 1 && x.date <= cd && x.date >= lo; })
        .sort(function (x, y) { return x.date < y.date ? 1 : x.date > y.date ? -1 : 0; })[0];
      if (!hit) return;
      usedTx[hit.tx] = 1;
      var redir = map.redirect && map.redirect[String(cands[0]).toUpperCase()];
      var notes = cands.length > 1 ? [redir ? (hit.wz !== cands[0] ? 'Dropped in ' + cands[0] + ' safe \u2192 matched to ' + hit.wz + ' cashout by amount' : '')
        : "Brinks ID '" + sid + "' shared \u2192 matched to " + hit.wz + ' cashout by amount'].filter(String) : [];
      if (hit.date !== bagDate_(o.b, opt).date) notes.push('late drop (cashout ' + hit.date + ')');
      empMatch[o.b[0]] = { date: hit.date, wz: hit.wz, note: notes.join('; ') };
    });
  brRows.forEach(function (b) {
    if (!b[0] || brSkip_(b)) return;
    var sid = String(b[3]).trim(), em = empMatch[b[0]];
    var d = em ? { date: em.date, note: em.note } : bagDate_(b, opt);
    if (d.date !== bizDate) return;
    var cands = em ? [em.wz] : brCands_(b, map);
    if (cands.length > 1 && !(map.redirect && map.redirect[String(cands[0]).toUpperCase()])) {
      var byLoc = cands.filter(function (w) { return map.byWZ[w].location === String(b[4]).trim(); });
      if (byLoc.length === 1) cands = byLoc;
    }
    bags.push({ barcode: b[0], amount: Number(b[7]) || 0, status: String(b[6]), cands: cands, sid: sid, dateNote: d.note, comments: String(b[10] || '') });
  });

  rng.today.forEach(function (x) { bags.push(x); });
  var brBy = {}, bagsBy = {}, notesBy = {}, assignments = [], unmapped = [];
  var addNote = function (w, n) { (notesBy[w] = notesBy[w] || []).push(n); };
  var assign = function (bag, w, note) {
    brBy[w] = (brBy[w] || 0) + bag.amount;
    (bagsBy[w] = bagsBy[w] || []).push(bag);
    if (bag.status.toUpperCase() !== 'ACH') addNote(w, '$' + bag.amount + ' bag ' + bag.status);
    if (bag.dateNote) addNote(w, bag.dateNote);
    if (note) addNote(w, note);
    assignments.push({ barcode: bag.barcode, date: bizDate, wz: w, note: [bag.dateNote, note].filter(String).join('; ') });
  };
  // single-candidate bags first, then ambiguous ones by closest remaining amount
  bags.filter(function (b) { return b.cands.length === 1; }).forEach(function (b) { assign(b, b.cands[0], ''); });
  bags.filter(function (b) { return b.cands.length > 1; }).forEach(function (b) {
    var pick = b.cands.slice().sort(function (x, y) {
      return Math.abs((rqBy[x] || 0) - (brBy[x] || 0) - b.amount) - Math.abs((rqBy[y] || 0) - (brBy[y] || 0) - b.amount);
    })[0];
    assign(b, pick, "Brinks ID '" + b.sid + "' shared — matched by amount");
  });
  bags.filter(function (b) { return b.cands.length === 0; }).forEach(function (b) { unmapped.push(b); });

  // 3. Rows for every active store (+ any store with activity)
  var stores = Object.keys(map.byWZ).filter(function (w) { return map.byWZ[w].active || rqBy[w] !== undefined || brBy[w] !== undefined; });
  var rows = [], summary = {};
  stores.forEach(function (w) {
    var s = map.byWZ[w];
    if (s.pausedUntil && bizDate < s.pausedUntil) return;   // paused (Store Map 'Paused Until')
    var noSafe = !s.active && !brBy[w];          // no live Brinks safe: still log RQ cashouts (info only, not an exception)
    if (noSafe && rqBy[w] === undefined) return;
    var hasRQ = rqBy[w] !== undefined, r = round2_(rqBy[w] || 0), b = round2_(brBy[w] || 0), d = round2_(b - r);
    var st;
    if (noSafe) { st = 'NO SAFE'; d = 0; addNote(w, 'No active Brinks safe - cashout only'); }
    else if (!hasRQ && !b) st = 'NO ACTIVITY';
    else if (!hasRQ) st = 'BRINKS ONLY';
    else if (r > 0 && b === 0) st = 'MISSING DEPOSIT';
    else if (d === 0) st = r === 0 ? 'MATCH ($0 day)' : 'MATCH';
    else if (Math.abs(d) <= opt.tolerance) st = 'MATCH (coins)';   // within tolerance = reconciled, still reported
    else st = d < 0 ? 'SHORT' : 'OVER';
    summary[st] = (summary[st] || 0) + 1;
    rows.push({ date: bizDate, wz: w, store: s.name, company: s.company, dm: s.dm, dmEmail: s.dmEmail, rq: r, brinks: b, diff: d,
      status: st, bags: (bagsBy[w] || []).length, notes: (notesBy[w] || []).filter(function (n, i, x) { return x.indexOf(n) === i; }).join(' | ') });
  });
  return { rows: rows, summary: summary, assignments: assignments, unmapped: unmapped };
}

/** A bag's business date: explicit date in comments wins; else created date, minus 1 day if before cutoff hour. */
/** Stores a Brinks row can belong to: Location # (unique per store) first, then a WZ-style Store ID, then the (possibly shared) Brinks Store ID. */
function brCands_(b, map) {
  var loc = String(b[17] || '').trim(), sid = String(b[3]).trim();
  var base = loc && map.byLocNum && map.byLocNum[loc] ? [map.byLocNum[loc]] : /^WZ\d/i.test(sid) ? [sid.toUpperCase()] : (map.byBrinksId[sid] || []);
  // Store Map "Deposits At": another store's cash goes into this safe (e.g. 1556Flat drops at 5th St), so its bags can belong to either
  if (base.length === 1 && map.redirect && map.redirect[base[0].toUpperCase()]) return base.concat(map.redirect[base[0].toUpperCase()]);
  return base;
}
function brSkip_(b) { return /^(voided|test|superseded)$/i.test(String(b[6]).trim()); }

function bagDate_(b, opt) {
  var created = b[2] instanceof Date ? b[2] : new Date(b[2]);
  var cDate = opt.fmt(created);
  if (b[10] instanceof Date) {                                   // comment that is only a date gets stored as a Date by Sheets
    var cd0 = opt.fmt(b[10]), df = (new Date(cDate) - new Date(cd0)) / 864e5;
    if (df >= 0 && df <= 14) return { date: cd0, note: df > 0 ? 'late drop (comment says ' + cd0 + ')' : '' };
  }
  var com = String(b[10] || '');
  var m = com.match(/(?<![$\d.])\b(1[0-2]|0?[1-9])[.\/-](3[01]|[12]\d|0?[1-9])(?:[.\/-](\d{2,4}))?\b/);
  if (m) {
    var y = m[3] ? (m[3].length === 2 ? '20' + m[3] : m[3]) : cDate.slice(0, 4);
    var d = y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
    var diff = (new Date(cDate) - new Date(d)) / 864e5;
    if (diff >= 0 && diff <= 14) return { date: d, note: diff > 0 ? 'late drop (comment says ' + d + ')' : '' };
  }
  if (opt.hour(created) < opt.cutoffHour) return { date: addDays_(cDate, -1), note: 'next-morning drop' };
  return { date: cDate, note: '' };
}

// ───────────────────────── DAILY LOG ─────────────────────────
function upsertDailyLog_(bizDate, rows) {
  var sh = sheet_(TABS.LOG, LOG_HEADERS), tol = Number(getCfg_().TOLERANCE) || 5;
  withSheetLock_(function () {
    // Re-read inside the lock so a dashboard edit made while the recon was computing is kept, never overwritten.
    var data = sh.getDataRange().getValues(), idx = {};
    for (var i = 1; i < data.length; i++) idx[normDate_(data[i][0]) + '|' + data[i][1]] = i;
    var now = new Date(), appends = [], touched = [];
    rows.forEach(function (r) {
      var key = bizDate + '|' + r.wz, at = idx[key], existing = at !== undefined ? data[at] : null;
      var manual = existing ? MANUAL_COLS.map(function (c) { return existing[c]; }) : ['', '', '', ''];
      var adj = Number(manual[0]) || 0, fd = round2_(r.diff + adj);
      var fs = adj ? (Math.abs(fd) <= tol ? 'RESOLVED (manual)' : r.status + ' (adj)') : r.status;
      var row = [bizDate, r.wz, r.store, r.company, r.dm, r.rq, r.brinks, r.diff, r.status, r.bags, r.notes]
        .concat(manual).concat([fd, fs, now]);
      if (existing) { data[at] = row; touched.push(at); } else appends.push(row);
    });
    if (touched.length) {
      var lo = Math.min.apply(null, touched), hi = Math.max.apply(null, touched);
      if (hi - lo + 1 <= touched.length * 3) sh.getRange(lo + 1, 1, hi - lo + 1, LOG_HEADERS.length).setValues(data.slice(lo, hi + 1).map(function (r) { return r.slice(0, LOG_HEADERS.length); }));
      else touched.forEach(function (k) { sh.getRange(k + 1, 1, 1, LOG_HEADERS.length).setValues([data[k].slice(0, LOG_HEADERS.length)]); });
    }
    if (appends.length) sh.getRange(sh.getLastRow() + 1, 1, appends.length, appends[0].length).setValues(appends);
  });
}

/* ───── Locking: the dashboard and the engine share the script lock, but the engine only holds it for the
   few seconds it writes Daily_Log. A separate "engine running" flag keeps two engine runs from overlapping. ───── */
function withSheetLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('Daily_Log busy for 60 s (dashboard save in progress?)');
  try { return fn(); } finally { lock.releaseLock(); }
}
function engineBegin_() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return false;
  try {
    var p = PropertiesService.getScriptProperties(), t = Number(p.getProperty('engine_busy')) || 0;
    if (t && Date.now() - t < 7 * 60 * 1000) return false;          // a run started < 7 min ago is still going
    p.setProperty('engine_busy', String(Date.now()));
    p.setProperty('engine_started', String(Date.now()));
    return true;
  } finally { lock.releaseLock(); }
}
/** Daily 3:30 PM admin-only health check (installs itself on the first runDaily). Silent when all is well. */
function ensureHealthTrigger_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('health_trigger') === '1') return;
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'healthCheck') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('healthCheck').timeBased().everyDays(1).atHour(15).nearMinute(30).create();
  p.setProperty('health_trigger', '1');
}
function healthCheck() {
  var p = PropertiesService.getScriptProperties(), tz = Session.getScriptTimeZone(), since = Date.now() - 24 * 3600 * 1000, issues = [];
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), target = addDays_(today, -1);
  if (p.getProperty('alert_sent_' + target) !== '1') issues.push('The recon email for ' + target + ' has NOT gone out today. Check Run_Log, or run Cash Recon → Run now.');
  var slow = JSON.parse(p.getProperty('engine_secs') || '[]').filter(function (x) { return x[0] >= since && x[1] > 240; });
  if (slow.length) issues.push(slow.length + ' engine run(s) took over 4 minutes (longest ' + Math.max.apply(null, slow.map(function (x) { return x[1]; })) +
    ' s). Close to the 6-minute limit: consider lowering RECHECK_DAYS.');
  var fbs = JSON.parse(p.getProperty('relay_fallbacks') || '[]').filter(function (t) { return t >= since; });
  if (fbs.length) issues.push(fbs.length + ' email(s) in the last 24 h did not arrive through the Outlook relay (Zapier) and were re-sent via Gmail.');
  var busy = JSON.parse(p.getProperty('busy_log') || '[]').filter(function (t) { return t >= since; }), perHour = {};
  busy.forEach(function (t) { var h = Utilities.formatDate(new Date(t), tz, 'h a'); perHour[h] = (perHour[h] || 0) + 1; });
  var bad = Object.keys(perHour).filter(function (h) { return perHour[h] > 3; });
  if (bad.length) issues.push('Dashboard saves had to wait/retry more than 3 times in an hour (' + bad.map(function (h) { return h + ': ' + perHour[h]; }).join(', ') +
    '). Users may have seen "recon is updating".');
  var pend = (typeof deskPending_ === 'function') ? deskPending_() : [];
  if (pend.length) issues.push(pend.length + ' adjustment(s) over $1,000 are waiting for your approval in the Cash Recon Desk: ' +
    pend.map(function (x) { return x.store + ' ' + x.date + ' ' + money_(x.adj) + ' (' + x.by + ')'; }).join('; '));
  if (!issues.length) { logRun('Health check: all good'); return; }
  logRun('Health check: ' + issues.length + ' issue(s)');
  adminMail_( '🩺 Cash Recon health: ' + issues.length + ' issue(s)', issues.map(function (x) { return '• ' + x; }).join('\n\n'));
}
function engineEnd_() {
  var p = PropertiesService.getScriptProperties(), t0 = Number(p.getProperty('engine_started')) || Date.now();
  p.deleteProperty('engine_busy');
  var secs = Math.round((Date.now() - t0) / 1000), hist = JSON.parse(p.getProperty('engine_secs') || '[]');
  hist.push([Date.now(), secs]); p.setProperty('engine_secs', JSON.stringify(hist.slice(-200)));
}

// ───────────────────────── ALERT ─────────────────────────
var EMAIL_LOGO = 'https://nyconnectioninc.github.io/cash-recon-desk/email-logo.png';
var DESK_SITE_ = 'https://nyconnectioninc.github.io/cash-recon-desk/';
/** When the Brinks reports and the RQ file behind a recon day arrived (falls back to Run_Log load times). */
function reportTimes_(bizDate) {
  var p = PropertiesService.getScriptProperties(), tz = Session.getScriptTimeZone(), rd = addDays_(bizDate, 1);
  var br = Number(p.getProperty('br_recv_' + rd)) || 0, rq = Number(p.getProperty('rq_recv_' + bizDate)) || 0;
  var tail = function () {   // only the newest ~1,500 Run_Log rows (the full tab is too large to read in one call)
    var sh = ss_().getSheetByName(TABS.RUN); if (!sh) return [];
    var last = sh.getLastRow(), n = Math.min(1500, last - 1);
    return n > 0 ? sh.getRange(last - n + 1, 1, n, 2).getValues() : [];
  };
  if (!br || !rq) tail().forEach(function (r) {
    var t = r[0] instanceof Date ? r[0].getTime() : 0, m = String(r[1]);
    if (!t) return;
    if (!br && m.indexOf('Brinks ingested (email ' + rd + ')') === 0 && t > br) br = t;
    if (!rq && m.indexOf('RQ ingested cash-audit-trail_' + bizDate) === 0) rq = t;
  });
  var f = function (t, withDay) { return t ? Utilities.formatDate(new Date(t), tz, withDay ? 'EEE M/d h:mm a' : 'h:mm a') : ''; };
  return { br: f(br, true), rq: f(rq, false) };
}
/** Branded header bar (Option A) + optional late-deposit note, shared by the recon and store-manager emails. */
function emailHeader_(subtitle, times) {
  var line = [times.br ? 'Brinks reports received ' + times.br : '', times.rq ? 'RQ cash audit ' + times.rq : ''].filter(String).join(' · ');
  return '<table width="100%" cellpadding="0" cellspacing="0" style="background:#102542;border-radius:6px 6px 0 0"><tr>' +
    '<td style="padding:14px 18px;width:120px" width="120"><img src="' + EMAIL_LOGO + '" width="120" alt="NY Connection" style="display:block;border:0"></td>' +
    '<td style="padding:14px 18px 14px 0"><div style="padding-left:16px;border-left:1px solid #3b4f6e">' +
    '<div style="color:#ffffff;font:bold 20px Arial">Brinks Reconciliation Report</div>' +
    '<div style="color:#c9d3e3;font:13px Arial;margin-top:3px">' + subtitle + '</div>' +
    (line ? '<div style="color:#c9d3e3;font:12px Arial;margin-top:4px">🕐 ' + line + '</div>' : '') +
    '</div></td></tr></table>' +
    (times.br ? '<p style="margin:14px 0 12px;padding:8px 10px;background:#fef7e0;border-left:3px solid #f9ab00;font:13px Arial;color:#202124">' +
      'Deposits Brinks recorded <b>after ' + times.br + '</b> are not in this report. Late bags are matched to the right day automatically, ' +
      'and the store clears on a later report.</p>' : '');
}
function sendAlert_(bizDate, opts) {
  opts = opts || {};
  var cfg = getCfg_(), test = isTest_(cfg) && !opts.forceLive;
  var log = readTab_(TABS.LOG).filter(function (r) { return normDate_(r[0]) === bizDate; });
  var groups = { 'MISSING DEPOSIT': [], 'SHORT': [], 'OVER': [], 'BRINKS ONLY': [], 'MINOR': [], 'NETTED': [] };
  var matched = 0, total = 0;
  log.forEach(function (r) {
    var st = String(r[16] || r[8]);
    if (/RESOLVED/.test(st)) { matched++; total++; if (/late drop/.test(st)) groups.NETTED.push(r); return; }
    var base = String(r[8]);
    if (base === 'NO ACTIVITY' || base === 'NO SAFE') return;
    total++;
    if (base === 'MINOR' || /coins/.test(base)) { matched++; groups.MINOR.push(r); }   // within tolerance: reconciled, listed for info
    else if (/^MATCH/.test(base)) matched++;
    else if (groups[base]) groups[base].push(r);
  });
  var money = function (n) { return (n < 0 ? '-$' : '$') + Math.abs(Number(n)).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  var table = function (title, color, rows) {
    if (!rows.length) return '';
    var h = '<h3 style="color:' + color + ';margin:18px 0 6px">' + title + ' (' + rows.length + ')</h3>' +
      '<table cellpadding="6" style="border-collapse:collapse;font:13px Arial">' +
      '<tr style="background:#f1f3f4"><th align="left">Store</th><th align="left">DM</th><th align="right">RQ</th><th align="right">Brinks</th><th align="right">Diff</th><th align="left">Notes</th></tr>';
    rows.sort(function (a, b) { return Math.abs(b[7]) - Math.abs(a[7]); }).forEach(function (r) {
      var link = DESK_SITE_ + '#sd/' + bizDate + '/' + encodeURIComponent(r[1]);   // opens this store-day in the Cash Recon Desk
      h += '<tr style="border-top:1px solid #e0e0e0"><td><a href="' + link + '" style="color:#1a56db;text-decoration:none;font-weight:bold">' + r[2] + '</a> <span style="color:#888">' + r[1] + '</span></td><td>' + r[4] +
        '</td><td align="right">' + money(r[5]) + '</td><td align="right">' + money(r[6]) + '</td><td align="right"><b>' + money(r[7]) +
        '</b></td><td style="color:#666">' + (r[10] || '') + '</td></tr>';
    });
    return h + '</table>';
  };
  var day = Utilities.formatDate(new Date(bizDate + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE M/d');
  var subj = '💰 Cash Recon ' + day + ' — ' + groups['MISSING DEPOSIT'].length + ' missing · ' +
    (groups.SHORT.length + groups.OVER.length) + ' variance · ' + matched + '/' + total + ' matched';
  var times = reportTimes_(bizDate);
  var html = '<div style="font:14px Arial;color:#202124;max-width:820px">' +
    emailHeader_(day + ' · ' + matched + ' of ' + total + ' stores matched', times) +
    (test ? '<p style="background:#fff3cd;padding:8px">TEST MODE — this alert went to the admin only.</p>' : '') +
    (opts.noDevice ? '<p style="padding:8px 10px;background:#fce8e6;border-left:3px solid #c5221f"><b>Brinks did not send the Device Activity report today.</b> Smart-safe drops are only on that report, so smart-safe stores below may show <b>Missing deposit</b> even though they dropped. They will update automatically once Brinks sends it.</p>' : '') +
    (rqClosedDays_().indexOf(bizDate) >= 0 ? '<p style="padding:8px 10px;background:#e8f0fe;border-left:3px solid #1a73e8"><b>RQ shows no cashouts for ' + day + ' (stores closed).</b> Any Brinks bags below were dropped that day; they will be matched to the surrounding days automatically.</p>' : '') +
    '<p><b>' + matched + ' of ' + total + '</b> stores matched for <b>' + day + '</b>. Bags dropped the next morning are counted for the prior day; late bags update this log automatically.</p>' +
    table('❌ Missing deposit', '#c5221f', groups['MISSING DEPOSIT']) +
    table('⚠️ Short', '#e37400', groups.SHORT) +
    table('⚠️ Over', '#e37400', groups.OVER) +
    table('🔵 Brinks bag, no RQ cashout', '#1a73e8', groups['BRINKS ONLY']) +
    table('🟡 Reconciled within $' + cfg.TOLERANCE + ' (coins, FYI — counted as matched)', '#9aa0a6', groups.MINOR) +
    table('✅ Resolved — late drop nets out', '#188038', groups.NETTED) +
    '<p style="color:#888;font-size:12px;margin-top:20px">Tap a store name to open that store-day in the <a href="' + DESK_SITE_ + '" style="color:#1a56db">Cash Recon Desk</a> and resolve it there.</p></div>';
  var uniq = function (l) { return l.join(',').split(/[,;\s]+/).map(function (e) { return e.trim().toLowerCase(); }).filter(function (e, i, a) { return /@/.test(e) && a.indexOf(e) === i; }); };
  var smap = loadStoreMap_(), dms = [];
  log.forEach(function (r) { var s = smap.byWZ[r[1]]; if (s && s.dmEmail) dms.push(s.dmEmail); });
  var live = uniq([adminEmail_(), cfg.RECON_TEAM || ''].concat(dms, [cfg.EXTRA_ALERT_TO || '']));
  var to = opts.to ? uniq([opts.to]) : test ? uniq([adminEmail_(), cfg.RECON_TEAM || '']) : live;
  if (test) html = html.replace('TEST MODE — this alert went to the admin only.</p>',
    'TEST MODE — this alert went to the admin only.<br><span style="font-size:12px">When live it goes to ' + live.length + ' people: ' + live.join(', ') + '</span></p>');
  var via = sendMail_({ to: to.join(','), subject: subj, htmlBody: html, replyTo: test ? '' : replyTo_(cfg) });
  logRun('Alert sent for ' + bizDate + ' via ' + via + ' to ' + to.join(',') + (opts.forceLive ? ' (manual DM send)' : ''));
  if (opts.skipStores) return;
  try { sendStoreAlerts_(bizDate, log, cfg, day, money); } catch (e) { logRun('Store-manager alerts failed: ' + e); }
}

// ───────────────────────── STORE-MANAGER ALERTS ─────────────────────────
/** One email per store, to that store's SM (cc its DM). Only their own store.
 *  SM_ALERTS: issues (default) = stores with an open problem · all = every store with activity · off.
 *  TEST_MODE: nothing goes to SMs/DMs — the admin gets ONE preview email with every message that would have gone out. */
var SM_ACTION = {
  'MISSING DEPOSIT': 'RQ shows cash for this day but no Brinks bag was found. Drop the deposit today and reply with the bag # (or the reason it was not dropped).',
  'SHORT': 'Your Brinks bag is LESS than the RQ cashout. Recount the drawer/safe and reply with the reason (approved skim? who approved it?).',
  'OVER': 'Your Brinks bag is MORE than the RQ cashout. Check whether cash from another day was included and reply with the explanation.',
  'BRINKS ONLY': 'A Brinks bag was received but there is no RQ cashout for this day. Make sure the cash audit was completed in RQ and reply with the details.'
};
function sendStoreAlerts_(bizDate, log, cfg, day, money, only, previewTo) {
  if (only) log = log.filter(function (r) { return only.indexOf(String(r[1]).toUpperCase()) >= 0; });
  var mode = String(cfg.SM_ALERTS || 'issues').trim().toLowerCase();
  if (mode === 'off') return;
  var map = loadStoreMap_(), test = isTest_(cfg), out = [], noSM = [], times = reportTimes_(bizDate);
  log.forEach(function (r) {
    var fs = String(r[16] || r[8]), base = fs.replace(/ \(adj\)$/, '');
    if (/NO ACTIVITY|NO SAFE/.test(base)) return;
    var open = !/RESOLVED/.test(fs) && !!SM_ACTION[base];
    if (!open && mode !== 'all') return;
    var s = map.byWZ[r[1]] || {};
    if (!s.smEmail) { if (open) noSM.push(r[2] + ' (' + r[1] + ')'); return; }
    var coins = base === 'MINOR' || /coins/.test(base);
    var label = open ? ({ 'MISSING DEPOSIT': 'Missing deposit', 'SHORT': 'Short', 'OVER': 'Over', 'BRINKS ONLY': 'Bag, no RQ cashout' })[base]
                     : coins ? 'Reconciled (within $' + cfg.TOLERANCE + ')' : 'Reconciled';
    var color = open ? (base === 'MISSING DEPOSIT' ? '#c5221f' : '#e37400') : '#188038';
    var diff = Number(r[15] !== '' && r[15] != null ? r[15] : r[7]) || 0;
    var subj = (open ? '⚠️ ' : '✅ ') + r[2] + ' — ' + label + ' for ' + day + (open ? ' (' + money(diff) + ')' : '');
    var html = '<div style="font:14px Arial;color:#202124;max-width:640px">' +
      emailHeader_(r[2] + ' (' + r[1] + ') · ' + day, times) +
      '<p>Hi ' + (String(s.sm).split(/[ ,&]/)[0] || 'team') + ',</p>' +
      '<p>Here is the cash deposit check for <b>' + r[2] + '</b> (' + r[1] + ') for <b>' + day + '</b>:</p>' +
      '<table cellpadding="7" style="border-collapse:collapse;font:14px Arial;border:1px solid #e0e0e0">' +
      '<tr><td style="color:#666">Status</td><td><b style="color:' + color + '">' + label + '</b></td></tr>' +
      '<tr style="border-top:1px solid #eee"><td style="color:#666">RQ cash deposit</td><td>' + money(r[5]) + '</td></tr>' +
      '<tr style="border-top:1px solid #eee"><td style="color:#666">Brinks bag(s)</td><td>' + money(r[6]) + (r[9] ? ' · ' + r[9] + ' bag' + (r[9] == 1 ? '' : 's') : '') + '</td></tr>' +
      '<tr style="border-top:1px solid #eee"><td style="color:#666">Difference</td><td><b>' + money(diff) + '</b></td></tr>' +
      (r[10] ? '<tr style="border-top:1px solid #eee"><td style="color:#666">Notes</td><td style="color:#555">' + r[10] + '</td></tr>' : '') +
      '</table>' +
      (open ? '<p style="margin-top:14px"><b>What to do:</b> ' + SM_ACTION[base] + '</p><p>Reply to this email so your DM and the recon team can close it out.</p>'
            : '<p style="margin-top:14px">No action needed — thanks for keeping deposits on time.</p>') +
      '<p style="color:#888;font-size:12px;margin-top:18px">Automated from the Cash Recon system. Bags dropped the next morning are credited to the prior day automatically.</p></div>';
    out.push({ to: s.smEmail, cc: s.dmEmail, subj: subj, html: html });
  });
  if (!out.length && !noSM.length) return;
  if (previewTo) {   // sample only: send these store emails to one address, nobody else
    out.forEach(function (m) { sendMail_({ to: previewTo, subject: '[SAMPLE → ' + m.to + '] ' + m.subj, htmlBody: m.html }); });
    logRun('SM sample for ' + bizDate + ': ' + out.length + ' email(s) to ' + previewTo);
    return;
  }
  if (test) {
    var prev = '<div style="font:14px Arial"><p style="background:#fff3cd;padding:8px">TEST MODE — preview of the ' + out.length +
      ' store-manager email(s) that WOULD go out for ' + day + '. Nothing was sent to stores.</p>' +
      (noSM.length ? '<p><b>Open issues with no SM email on the Store Map (' + noSM.length + '):</b> ' + noSM.join(', ') + '</p>' : '') +
      out.map(function (m) {
        return '<hr><p style="color:#666;font-size:12px">To: ' + m.to + (m.cc ? ' · Cc: ' + m.cc : '') + '<br>Subject: <b>' + m.subj + '</b></p>' + m.html;
      }).join('') + '</div>';
    sendMail_({ to: adminEmail_(), subject: '🧪 SM alert preview ' + day + ' — ' + out.length + ' store email(s)', htmlBody: prev });
    logRun('SM alert preview for ' + bizDate + ': ' + out.length + ' email(s), ' + noSM.length + ' open with no SM');
    return;
  }
  var sent = 0, skipped = 0;
  out.forEach(function (m) {
    var need = (m.to + (m.cc ? ',' + m.cc : '')).split(',').length;
    if (!mailRelay_() && MailApp.getRemainingDailyQuota() < need + 5) { skipped++; return; }   // Gmail only: keep headroom for the admin alert tomorrow
    sendMail_({ to: m.to, cc: m.cc || '', subject: m.subj, htmlBody: m.html, replyTo: [m.cc, replyTo_(getCfg_())].filter(String).join(',') });
    sent++;
  });
  logRun('SM alerts for ' + bizDate + ': ' + sent + ' sent' + (skipped ? ', ' + skipped + ' skipped (daily email quota)' : '') +
    (noSM.length ? ', no SM email: ' + noSM.join(', ') : ''));
}

// ───────────────────────── SETUP / HELPERS ─────────────────────────
function setupTabs() {
  var ss = ss_();
  if (!ss.getSheetByName(TABS.MAP) && ss.getSheetByName('Untitled')) ss.getSheetByName('Untitled').setName(TABS.MAP);
  var cfgSh = sheet_(TABS.CFG, ['Key', 'Value', 'What it does']);
  var have = cfgSh.getDataRange().getValues().map(function (r) { return r[0]; });
  var help = {
    TEST_MODE: 'TRUE = alerts only to ADMIN_EMAIL. Set FALSE to send to each store\'s DM.',
    ADMIN_EMAIL: 'Blank = the Google account running the script', EXTRA_ALERT_TO: 'Extra recipients (comma-separated), live mode only',
    SM_ALERTS: 'Store-manager emails: issues / all / off', TOLERANCE: '$ difference treated as coins/minor', NEXT_MORNING_CUTOFF_HOUR: 'Bags created before this hour count for the previous day',
    RQ_FOLDER_PATH: 'Drive folder the Mac mini saves RQ files to', BRINKS_FOLDER_PATH: 'Drive folder for saved Brinks attachments',
    RECON_TEAM: 'Back-office team \u2014 always gets the daily alert (comma-separated emails)',
    BRINKS_QUERY: 'Gmail search for the Brinks Deposit Report', DEVICE_QUERY: 'Gmail search for the Brinks Device Activity report (all safe types)',
    BRINKS_IMPORT_PATH: 'Drive folder for manual Brinks exports (loaded automatically)', RECHECK_DAYS: 'Recent days re-reconciled each run (late bags)',
    MISSING_FILE_ALERT_HOUR: 'Hour after which a missing-input email is sent',
    ALERT_SEND_HOUR: 'Hour the daily recon email goes out (24h clock; 12 = noon). Recon still refreshes from 6 AM.',
    RUN_END_HOUR: 'Hour the 15-min checks stop for the day (24h clock)',
    MAIL_VIA: 'outlook = recon emails go out from the work Outlook account (via Zapier, falls back to Gmail) · gmail = Gmail only',
    ACH_QUERY: 'Gmail search for the Brinks ACH report (backup for safe drops missing from Device Activity)',
    ACH_FOLDER_PATH: 'Drive folder for manual ACH report exports (loaded automatically)'
  };
  Object.keys(DEFAULT_CFG).forEach(function (k) { if (have.indexOf(k) < 0) cfgSh.appendRow([k, DEFAULT_CFG[k], help[k] || '']); });
  sheet_(TABS.RQ, RQ_HEADERS); sheet_(TABS.BR, BR_HEADERS); sheet_(TABS.LOG, LOG_HEADERS); sheet_(TABS.RUN, ['Time', 'Message']);
}

function sheet_(name, headers) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
  }
  return sh;
}
function readTab_(name) { if (DESK_REQ_ && deskCacheable_(name)) { var cv = deskTabValues_(name); return cv ? cv.slice(1) : []; } var sh = ss_().getSheetByName(name); return sh ? sh.getDataRange().getValues().slice(1) : []; }

function getCfg_() {
  var out = JSON.parse(JSON.stringify(DEFAULT_CFG));
  readTab_(TABS.CFG).forEach(function (r) { if (r[0]) out[String(r[0]).trim()] = String(r[1]).trim(); });
  return out;
}
/** TEST_MODE is ON unless explicitly FALSE/NO/OFF/0 — fails safe (admin-only) on any odd value. */
function isTest_(cfg) { return !/^(false|no|off|0)$/i.test(String(cfg.TEST_MODE).trim()); }
/** Admin alert (plain text) through the same Outlook relay as the recon email; Gmail if the relay is down. */
function adminMail_(subject, text) {
  var esc = String(text || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return sendMail_({ to: adminEmail_(), subject: subject, body: String(text || ''),
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;white-space:pre-wrap">' + esc + '</div>' });
}
/** Who replies to the recon / store-manager emails go to (Config REPLY_TO, comma-separated; default the admin). */
function replyTo_(cfg) { return String((cfg && cfg.REPLY_TO) || '').trim() || adminEmail_(); }
function adminEmail_() { return getCfg_().ADMIN_EMAIL || Session.getEffectiveUser().getEmail(); }

function loadStoreMap_() {
  var rows = DESK_REQ_ ? deskTabValues_(TABS.MAP) : ss_().getSheetByName(TABS.MAP).getDataRange().getValues();   // dashboard reads: 2-min cache
  var h = rows[0].map(String), c = function (n) { return h.indexOf(n); };
  var iN = c('Store Name'), iCo = c('Brand'), iDM = c('DM'), iDE = c('DM Email'), iA = c('Active'), iB = c('Brinks Store ID'),
      iL = c('Brinks Location Name'), iW = c('WZ Store ID'), iLN = c('Brinks ID'), iDA = c('Deposits At'),
      iSM = c('Store Manager'), iSE = c('SM Email'), iPU = c('Paused Until');
  var byWZ = {}, byBrinksId = {}, byLocNum = {}, redirect = {};
  rows.slice(1).forEach(function (r) {
    var w = String(r[iW]).trim(); if (!w) return;
    byWZ[w] = { name: r[iN], company: r[iCo], dm: String(r[iDM]).trim(), dmEmail: String(r[iDE]).trim(), active: String(r[iA]).trim().toUpperCase() === 'Y',
      brinksId: String(r[iB]).trim(), location: String(r[iL]).trim(),
      sm: iSM >= 0 ? String(r[iSM]).trim() : '', smEmail: iSE >= 0 ? String(r[iSE]).trim() : '',
      pausedUntil: iPU >= 0 && r[iPU] ? normDate_(r[iPU]) : '' };   // store left out of recon, alerts and the dashboard for business days before this date
    if (byWZ[w].brinksId) (byBrinksId[byWZ[w].brinksId] = byBrinksId[byWZ[w].brinksId] || []).push(w);
    var ln = iLN >= 0 ? String(r[iLN]).trim() : '';
    if (/^\d+$/.test(ln)) byLocNum[ln] = w;
    var da = iDA >= 0 ? String(r[iDA]).trim().toUpperCase() : '';   // store whose cash is dropped in another store's safe
    if (da && da !== w.toUpperCase() && String(r[iA]).trim().toUpperCase() === 'Y') (redirect[da] = redirect[da] || []).push(w);
  });
  return { byWZ: byWZ, byBrinksId: byBrinksId, byLocNum: byLocNum, redirect: redirect };
}

function replaceRowsByDate_(tab, headers, dateCol, date, newRows) {
  var sh = sheet_(tab, headers);
  var data = sh.getDataRange().getValues();
  var keep = [data[0]].concat(data.slice(1).filter(function (r) { return normDate_(r[dateCol]) !== date; }));
  var all = keep.concat(newRows);
  sh.clearContents();
  sh.getRange(1, 1, all.length, headers.length).setValues(all.map(function (r) { return r.slice(0, headers.length); }));
}

/** Cheap fingerprint of the recon inputs (row counts); changes when new RQ / Brinks / ACH rows land. */
function dataSig_() {
  var ss = ss_();
  return ['RQ', 'BR'].map(function (k) { var sh = ss.getSheetByName(TABS[k]); return sh ? sh.getLastRow() : 0; }).join('|') +
    '|' + (PropertiesService.getScriptProperties().getProperty('brinks_report_dates') || '').length;
}
function rqClosedDays_() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('rq_closed_days') || '[]'); }
function rqDates_() { return readTab_(TABS.RQ).map(function (r) { return normDate_(r[0]); }).concat(rqClosedDays_()).filter(function (d, i, a) { return a.indexOf(d) === i; }); }
function brinksReportDates_() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('brinks_report_dates') || '[]'); }
function addBrinksReportDate_(d, when) {
  var a = brinksReportDates_(), p = PropertiesService.getScriptProperties(); if (a.indexOf(d) < 0) a.push(d);
  p.setProperty('brinks_report_dates', JSON.stringify(a.slice(-60)));
  if (when) { var t = when.getTime(), k = 'br_recv_' + d; if (t > (Number(p.getProperty(k)) || 0)) p.setProperty(k, String(t)); }
}

/** xlsx blob -> 2D values, via a temporary Google Sheets conversion (Advanced Drive service). */
function xlsxToValues_(blob, name) {
  var file = Drive.Files.create({ name: 'tmp_' + name, mimeType: MimeType.GOOGLE_SHEETS }, blob);
  try {
    var ss = SpreadsheetApp.openById(file.id);
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());   // read Brinks/RQ wall-clock times as Eastern, not the Drive default
    return ss.getSheets()[0].getDataRange().getValues();
  } finally {
    Drive.Files.remove(file.id);
  }
}

function folderByPath_(path, create) {
  var f = DriveApp.getRootFolder();
  var parts = path.split('/');
  for (var i = 0; i < parts.length; i++) {
    var it = f.getFoldersByName(parts[i]);
    if (it.hasNext()) f = it.next();
    else if (create) f = f.createFolder(parts[i]);
    else return null;
  }
  return f;
}

function logRun(msg) { try { sheet_(TABS.RUN, ['Time', 'Message']).appendRow([new Date(), String(msg).slice(0, 5000)]); } catch (e) {} try { PropertiesService.getScriptProperties().setProperty('LAST_RUN', JSON.stringify({ at: Date.now(), msg: String(msg).slice(0, 300) })); } catch (e2) {} console.log(msg); }
function num_(v) { var n = Number(String(v).replace(/[$,]/g, '')); return isNaN(n) ? 0 : n; }
function round2_(n) { return Math.round(n * 100) / 100; }
function addDays_(ymd, n) { var d = new Date(ymd + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function normDate_(v, opt) {
  if (v instanceof Date) return opt ? opt.fmt(v) : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

// ───────────────────────── NET MATCHING ─────────────────────────
/** Rolling net matching across the recheck window (pure core + sheet wrapper). */
// Pure: items = [{key, wz, date, diff, adj}] -> [{wz, date, status, note, finalDiff}] for rows that change
function money_(n) { return (n < 0 ? '-$' : '$') + Math.abs(n).toFixed(2).replace(/\.00$/, ''); }
function netCore(items, tol) {
  var out = [], groups = {};
  items.forEach(function (it) { (groups[it.key] = groups[it.key] || []).push(it); });
  Object.keys(groups).forEach(function (k) {
    var rows = groups[k];
    var dates = rows.map(function (r) { return r.date; }).filter(function (d, i, a) { return a.indexOf(d) === i; }).sort();
    var byDate = dates.map(function (d) {
      var rs = rows.filter(function (r) { return r.date === d; });
      return { date: d, rows: rs, diff: Math.round(rs.reduce(function (s, r) { return s + r.diff; }, 0) * 100) / 100,
               adj: rs.some(function (r) { return r.adj; }) };
    });
    var used = {};
    for (var a = 0; a < byDate.length; a++) {
      if (used[a] || byDate[a].adj || Math.abs(byDate[a].diff) <= tol) continue;
      var sum = byDate[a].diff, best = null;
      for (var b = a + 1; b < byDate.length; b++) {
        if (byDate[b].adj) break;
        sum = Math.round((sum + byDate[b].diff) * 100) / 100;
        if (Math.abs(byDate[b].diff) <= tol) continue;
        var opposite = (byDate[a].diff < 0) !== (byDate[b].diff < 0);
        if (!opposite) continue;
        if (Math.abs(sum) <= tol) { best = { b: b, sum: sum, full: true }; break; }
        // partial: the pair cancels most of the smaller side
        var small = Math.min(Math.abs(byDate[a].diff), Math.abs(byDate[b].diff));
        if (!best && Math.abs(sum) < 0.5 * Math.max(Math.abs(byDate[a].diff), Math.abs(byDate[b].diff)) && small > tol)
          best = { b: b, sum: sum, full: false };
      }
      if (!best) continue;
      var run = byDate.slice(a, best.b + 1);
      var label = run.map(function (x) { return x.date.slice(5).replace('-', '/'); }).join(' + ');
      run.forEach(function (x, i) {
        if (best.full) used[a + i] = 1;
        x.rows.forEach(function (r) {
          if (Math.abs(r.diff) <= tol) return;
          out.push(best.full
            ? { wz: r.wz, date: r.date, status: 'RESOLVED (late drop)', finalDiff: best.sum,
                note: 'nets to ' + money_(best.sum) + ' across ' + label + (k !== r.wz ? ' (shared Brinks ID)' : '') }
            : { wz: r.wz, date: r.date, status: null, finalDiff: null,
                note: 'likely late drop across ' + label + ' — residual ' + money_(best.sum) });
        });
      });
      if (best.full) a = best.b;
    }
  });
  return out;
}

function netWindow_(dates) {
  var tol = Number(getCfg_().TOLERANCE) || 5;
  var map = loadStoreMap_();
  var sh = sheet_(TABS.LOG, LOG_HEADERS);
  withSheetLock_(function () { netWindowLocked_(dates, tol, map, sh); });
}
function netWindowLocked_(dates, tol, map, sh) {
  var data = sh.getDataRange().getValues();
  var items = [], rowOf = {};
  for (var i = 1; i < data.length; i++) {
    var d = normDate_(data[i][0]);
    if (dates.indexOf(d) < 0) continue;
    var wz = data[i][1], s = map.byWZ[wz] || {};
    var shared = s.brinksId && (map.byBrinksId[s.brinksId] || []).length > 1;
    items.push({ key: shared ? 'BID:' + s.brinksId : wz, wz: wz, date: d, diff: Number(data[i][7]) || 0, adj: Number(data[i][11]) || 0 });
    rowOf[d + '|' + wz] = i;
  }
  var changes = netCore(items, tol), n = 0;
  changes.forEach(function (c) {
    var r = rowOf[c.date + '|' + c.wz]; if (r === undefined) return;
    data[r][10] = (data[r][10] ? data[r][10] + ' | ' : '') + c.note;
    if (c.status) { data[r][15] = c.finalDiff; data[r][16] = c.status; n++; }
    sh.getRange(r + 1, 11, 1, 1).setValues([[data[r][10]]]);
    sh.getRange(r + 1, 16, 1, 2).setValues([[data[r][15], data[r][16]]]);
  });
  logRun('Net matching ' + dates.join(',') + ': ' + n + ' rows resolved, ' + (changes.length - n) + ' partial notes');
}


// ───────────────────────── BRINKS: manual imports, new installs, catch-up ─────────────────────────
/** Any .xlsx dropped in Brinks Recon/Brinks Imports is loaded once (Device Activity or Deposit Report export). */
function ingestBrinksImports_() {
  var cfg = getCfg_(), props = PropertiesService.getScriptProperties();
  var folder = folderByPath_(cfg.BRINKS_IMPORT_PATH || 'Brinks Recon/Brinks Imports', true), files = folder.getFiles();
  var tz = Session.getScriptTimeZone();
  while (files.hasNext()) {
    var f = files.next();
    var gs = f.getMimeType() === MimeType.GOOGLE_SHEETS;
    if (!gs && !/\.xlsx?$/i.test(f.getName())) continue;
    var key = 'bi_' + f.getId() + '_' + f.getLastUpdated().getTime();
    if (props.getProperty(key)) continue;
    try {
      var rd = Utilities.formatDate(f.getDateCreated(), tz, 'yyyy-MM-dd'), vals;
      if (gs) { var s2 = SpreadsheetApp.openById(f.getId()); if (s2.getSpreadsheetTimeZone() !== tz) s2.setSpreadsheetTimeZone(tz); vals = s2.getSheets()[0].getDataRange().getValues(); }
      else vals = xlsxToValues_(f.getBlob(), f.getName());
      var parsed = parseBrinksRows(vals, rd, 'import:' + f.getName());
      upsertBrinks_(parsed);
      activateNewInstalls_(parsed);
      props.setProperty(key, '1');
      addBrinksReportDate_(rd);
      logRun('Brinks import ' + f.getName() + ': ' + parsed.length + ' rows');
    } catch (e) { logRun('Brinks import ' + f.getName() + ' skipped: ' + e.message); }
  }
}

/** A deposit under a WZ#### Store ID turns on the matching pending Store Map row (Brinks ID = Location #, Active = Y). */
function activateNewInstalls_(parsed) {
  var seen = {};
  parsed.forEach(function (r) { if (/^WZ\d+/i.test(r[3]) && /^\d+$/.test(String(r[17]))) seen[r[3].toUpperCase()] = r; });
  var wzs = Object.keys(seen); if (!wzs.length) return;
  var sh = ss_().getSheetByName(TABS.MAP), data = sh.getDataRange().getValues(), h = data[0].map(String);
  var c = function (n) { return h.indexOf(n); }, iW = c('WZ Store ID'), iB = c('Brinks ID'), iS = c('Brinks Store ID'), iL = c('Brinks Location Name'),
      iA = c('Active'), iN = c('Notes'), iName = c('Store Name');
  var tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, 'M/d/yyyy'), done = [];
  for (var i = 1; i < data.length; i++) {
    var w = String(data[i][iW]).trim().toUpperCase(), r = seen[w];
    if (!r || String(data[i][iB]).trim()) continue;
    var row = i + 1;
    sh.getRange(row, iB + 1).setValue(String(r[17]));
    if (iS >= 0 && !String(data[i][iS]).trim()) sh.getRange(row, iS + 1).setValue(r[3]);
    if (iL >= 0 && !String(data[i][iL]).trim()) sh.getRange(row, iL + 1).setValue(r[4]);
    sh.getRange(row, iA + 1).setValue('Y');
    if (iN >= 0) sh.getRange(row, iN + 1).setValue('Auto-activated ' + today + ': first Brinks deposit (Location # ' + r[17] + ')');
    done.push(w + ' ' + data[i][iName] + ' → Location # ' + r[17]);
  }
  if (!done.length) return;
  logRun('New Brinks installs activated: ' + done.join(', '));
  try {
    adminMail_( 'Cash Recon: ' + done.length + ' new Brinks install(s) activated',
      'These stores made their first Brinks deposit and are now in the daily recon:\n\n' + done.join('\n') +
      '\n\nFill in DM / Store Manager on the Store Map so they get the right alerts.');
  } catch (e) { logRun('Install email failed: ' + e.message); }
}

/** Manual: load everything new (incl. Brinks Imports), then re-run recon + netting for the last N days.
 *  Reconciling ~100 stores takes ~35 s/day, so long windows continue in a follow-up run (1 min later) instead of hitting the 6-min limit. */
function brinksCatchUp(days) {
  var t0 = Date.now(), n = Number(days) || 7, tz = Session.getScriptTimeZone();
  var hdr = ss_().getSheetByName(TABS.BR);
  if (hdr && hdr.getLastColumn() < BR_HEADERS.length) hdr.getRange(1, 1, 1, BR_HEADERS.length).setValues([BR_HEADERS]).setFontWeight('bold');
  ingestRQ();
  ingestBrinks();
  try { ingestACH(); } catch (e) { logRun('ACH ingest error: ' + e.message); }
  var target = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), win = [];
  for (var i = n - 1; i >= 0; i--) win.push(addDays_(target, -i));
  PropertiesService.getScriptProperties().setProperty('catchup_queue', JSON.stringify({ todo: win, all: win }));
  catchUpContinue(t0);
}

/** Works through the catch-up queue; re-schedules itself if it runs low on time, nets the whole window at the end. */
function catchUpContinue(t0) {
  t0 = typeof t0 === 'number' ? t0 : Date.now();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'catchUpContinue') ScriptApp.deleteTrigger(t); });
  var props = PropertiesService.getScriptProperties(), q = JSON.parse(props.getProperty('catchup_queue') || 'null');
  if (!q) return;
  while (q.todo.length) {
    if (Date.now() - t0 > 270000) {
      props.setProperty('catchup_queue', JSON.stringify(q));
      ScriptApp.newTrigger('catchUpContinue').timeBased().after(60 * 1000).create();
      logRun('Catch-up paused (time limit) — continuing ' + q.todo[0] + ' → ' + q.todo[q.todo.length - 1] + ' in ~1 min');
      return;
    }
    reconcileAndWrite_(q.todo.shift());
    props.setProperty('catchup_queue', JSON.stringify(q));
  }
  netWindow_(q.all);
  props.deleteProperty('catchup_queue');
  logRun('Catch-up done: ' + q.all[0] + ' → ' + q.all[q.all.length - 1]);
}


/** Bags whose comment names a date range ("10/30 - 11/05") are pooled per store + range and spread over those days:
 *  each day gets up to its RQ cash (oldest first); what's left goes to the first day in the range with no RQ file (cash from
 *  before the RQ pull started), else to the last day. The store is the bag's own, or — when several stores can use the safe
 *  (shared ID / "Deposits At") — the one the comment names ("1556", "WZ1370", "1556Flat"). Returns today's share + bags to skip. */
function rangeDeposits_(bizDate, rqRows, brRows, map, opt) {
  var re = /(?<![$\d.])(1[0-2]|0?[1-9])[\/.](3[01]|[12]\d|0?[1-9])(?:[\/.]\d{2,4})?\s*(?:-|–|to|thru|through)\s*(1[0-2]|0?[1-9])[\/.](3[01]|[12]\d|0?[1-9])\b/i;
  var groups = {}, skip = {}, today = [];
  var tokens = function (w) {
    var s = map.byWZ[w] || {}, nm = String(s.name || '').toLowerCase(), t = [w.toLowerCase(), nm.replace(/\s+/g, '')];
    var d = w.replace(/\D/g, ''); if (d.length >= 3) t.push(d);
    var lead = (nm.match(/^\d{3,}/) || [])[0]; if (lead) t.push(lead);
    return t.filter(String);
  };
  var names = function (com, w) {
    return tokens(w).some(function (t) { return /^\d+$/.test(t) ? new RegExp('(^|\\D)' + t + '(\\D|$)').test(com) : com.indexOf(t) >= 0; });
  };
  brRows.forEach(function (b) {
    if (!b[0] || brSkip_(b)) return;
    var com = String(b[10] || ''), m = com.match(re); if (!m) return;
    var cands = brCands_(b, map), lc = com.toLowerCase(), target = null;
    if (cands.length === 1) target = cands[0];
    else { var hit = cands.filter(function (w) { return names(lc, w); }); if (hit.length === 1) target = hit[0]; }
    if (!target) return;
    var created = b[2] instanceof Date ? b[2] : new Date(b[2]), cd = opt.fmt(created), y = +cd.slice(0, 4);
    var mk = function (mo, da) { var yy = +mo > +cd.slice(5, 7) ? y - 1 : y; return yy + '-' + ('0' + mo).slice(-2) + '-' + ('0' + da).slice(-2); };
    var a = mk(m[1], m[2]), z = mk(m[3], m[4]);
    if (z < a || z > cd || (new Date(z) - new Date(a)) / 864e5 > 31) return;     // nonsense range: leave the bag alone
    var k = target + '|' + a + '|' + z, g = groups[k] = groups[k] || { wz: target, from: a, to: z, amt: 0, codes: [] };
    g.amt += Number(b[7]) || 0; g.codes.push(String(b[0])); skip[String(b[0])] = 1;
  });
  var rqDay = {}, rqHas = {};
  rqRows.forEach(function (r) { var d = normDate_(r[0], opt); rqHas[d] = 1; if (r[1]) rqDay[r[1] + '|' + d] = (rqDay[r[1] + '|' + d] || 0) + (Number(r[6]) || 0); });
  var used = {};   // overlapping ranges for the same store ("1 of 2" 10/30-11/05, "2 of 2" 10/30-11/04) share each day's cash
  Object.keys(groups).sort(function (x, y) { var gx = groups[x], gy = groups[y]; return gx.from < gy.from ? -1 : gx.from > gy.from ? 1 : gx.to < gy.to ? -1 : gx.to > gy.to ? 1 : 0; }).forEach(function (k) {
    var g = groups[k], days = [], d = g.from;
    while (d <= g.to) { days.push(d); d = addDays_(d, 1); }
    var share = {}, rem = round2_(g.amt);
    days.forEach(function (x) { var key = g.wz + '|' + x, need = round2_((rqDay[key] || 0) - (used[key] || 0)); var take = round2_(Math.min(rem, need));
      if (take > 0) { share[x] = take; used[key] = round2_((used[key] || 0) + take); rem = round2_(rem - take); } });
    if (rem > 0.004) { var spot = days.filter(function (x) { return !rqHas[x]; })[0] || g.to; share[spot] = round2_((share[spot] || 0) + rem); }
    if (share[bizDate]) today.push({ barcode: 'RANGE:' + g.codes.join('+'), amount: share[bizDate], status: 'ACH', cands: [g.wz], sid: '', comments: '',
      dateNote: 'Range deposit ' + g.from.slice(5).replace('-', '/') + '–' + g.to.slice(5).replace('-', '/') + ' (' + g.codes.length + ' bag' + (g.codes.length > 1 ? 's' : '') + ', $' + round2_(g.amt) + ') → $' + share[bizDate] + ' for this day' });
  });
  return { skip: skip, today: today };
}

// ───────────────────────── INGEST: ACH REPORT (backup source) ─────────────────────────
// The Brinks ACH report lists every credit Brinks sends to the bank, per bag (bag safes) or per drop (smart safes, "Bag Number" = device UUID).
// Every row is kept on ACH_Raw. Bag safes already come through the Deposit Report, so ACH only backs up SMART SAFES:
// per location + business day, if ACH credits exceed the Device Activity drops on Brinks_Raw, the gap is added as one
// "ACHB-<store>-<date>" row. It is recalculated every run, so when the missing drops arrive later the backup row drops to $0 ("Superseded").
var ACH_TAB = 'ACH_Raw';
var ACH_HEADERS = ['Key', 'Business Day', 'Customer', 'Location Name', 'Bag / Device', 'Created By', 'Activity', 'Process Date', 'Sent To ACH', 'Amount', 'Source', 'Loaded'];

function ingestACH() {
  var cfg = getCfg_(), props = PropertiesService.getScriptProperties(), tz = Session.getScriptTimeZone(), got = 0;
  var take = function (vals, src, d) { var p = parseACHRows_(vals, src); got += upsertACH_(p); if (p.length && d) addBrinksReportDate_(d); logRun('ACH report ' + src + ': ' + p.length + ' rows'); };
  if (cfg.ACH_QUERY) GmailApp.search(cfg.ACH_QUERY).forEach(function (t) {
    t.getMessages().forEach(function (msg) {
      if (props.getProperty('ach_' + msg.getId())) return;
      try {
        msg.getAttachments().forEach(function (att) {
          if (/\.xlsx?$/i.test(att.getName())) take(xlsxToValues_(att.copyBlob(), att.getName()), 'email ' + Utilities.formatDate(msg.getDate(), tz, 'yyyy-MM-dd') + ' ' + att.getName(),
            Utilities.formatDate(msg.getDate(), tz, 'yyyy-MM-dd'));
        });
        props.setProperty('ach_' + msg.getId(), '1');
      } catch (e) {
        if (/ACH header/.test(e.message)) props.setProperty('ach_' + msg.getId(), 'not-ach');
        logRun('ACH email skipped: ' + e.message);
      }
    });
  });
  var folder = folderByPath_(cfg.ACH_FOLDER_PATH || 'Brinks Recon/ACH Reports', true), files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next(), gs = f.getMimeType() === MimeType.GOOGLE_SHEETS;
    if (!gs && !/\.xlsx?$/i.test(f.getName())) continue;
    var key = 'achf_' + f.getId() + '_' + f.getLastUpdated().getTime();
    if (props.getProperty(key)) continue;
    try {
      var vals;
      if (gs) { var s2 = SpreadsheetApp.openById(f.getId()); if (s2.getSpreadsheetTimeZone() !== tz) s2.setSpreadsheetTimeZone(tz); vals = s2.getSheets()[0].getDataRange().getValues(); }
      else vals = xlsxToValues_(f.getBlob(), f.getName());
      take(vals, f.getName(), Utilities.formatDate(f.getDateCreated(), tz, 'yyyy-MM-dd'));
      props.setProperty(key, '1');
    } catch (e) { logRun('ACH file ' + f.getName() + ' skipped: ' + e.message); }
  }
  achBackfill_();
  return got;
}

/** Pure: ACH report rows (either export layout) -> ACH_Raw rows. Identical rows in one file get #1, #2… so re-loads dedupe. */
function parseACHRows_(rows, src) {
  var hr = -1;
  for (var r = 0; r < Math.min(rows.length, 30); r++) {
    var hh = rows[r].map(function (x) { return String(x).trim(); });
    if (hh.indexOf('Bag Number') >= 0 && hh.indexOf('Business Day') >= 0) { hr = r; break; }
  }
  if (hr < 0) throw new Error('ACH header row not found');
  var h = rows[hr].map(function (x) { return String(x).trim(); }), c = function (n) { return h.indexOf(n); };
  var iBD = c('Business Day'), iCu = c('Customer Name'), iL = c('Location Name'), iB = c('Bag Number'), iBy = c('Created By'),
      iA = c('Activity'), iP = c('Process Date'), iS = c('Sent To ACH Date'), iAm = c('Amount');
  if ([iBD, iL, iB, iA, iAm].some(function (i) { return i < 0; })) throw new Error('ACH column missing (headers: ' + h.filter(String).join(', ') + ')');
  var g = function (x, i) { return i < 0 ? '' : x[i]; }, out = [], seen = {}, now = new Date();
  for (var r2 = hr + 1; r2 < rows.length; r2++) {
    var x = rows[r2], bag = String(x[iB] || '').trim(), bd = ymd_(x[iBD]);
    if (!bag || !bd) continue;
    var amt = round2_(num_(x[iAm])), act = String(x[iA]).trim(), base = bag + '|' + bd + '|' + act + '|' + amt.toFixed(2);
    seen[base] = (seen[base] || 0) + 1;
    out.push([base + '#' + seen[base], bd, String(g(x, iCu)).trim(), String(x[iL]).replace(/\s+/g, ' ').trim(), bag, String(g(x, iBy)).trim(),
      act, ymd_(g(x, iP)), ymd_(g(x, iS)), amt, src, now]);
  }
  return out;
}

function upsertACH_(parsed) {
  var sh = sheet_(ACH_TAB, ACH_HEADERS), have = {};
  sh.getDataRange().getValues().slice(1).forEach(function (r) { have[r[0]] = 1; });
  var add = parsed.filter(function (r) { return !have[r[0]] && (have[r[0]] = 1); });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, ACH_HEADERS.length).setValues(add);
  return add.length;
}

/** Pure: ACH_Raw + Brinks_Raw -> backup rows for smart-safe credits missing from Device Activity (+ stores to activate). */
function achBackupRows_(ach, br, map, today, tz) {
  var nl = function (s) { return String(s || '').replace(/\s+/g, ' ').trim().toLowerCase(); };
  var isDev = function (s) { return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-/i.test(String(s).trim()); };
  var T = {}, locOf = {};
  ach.forEach(function (r) {
    var amt = Number(r[9]) || 0, act = String(r[6]);
    if (!isDev(r[4]) || /variance/i.test(act) || !/credit/i.test(act) || amt <= 1) return;   // smart-safe credits only; $1 = install test
    var k = nl(r[3]) + '|' + ymd_(r[1]);
    T[k] = round2_((T[k] || 0) + amt); locOf[k] = String(r[3]).replace(/\s+/g, ' ').trim();
  });
  var S = {}, have = {};
  br.forEach(function (b) {
    var code = String(b[0]);
    if (/^ACHB-/.test(code)) { have[code] = 1; return; }
    if (!/^SD-/.test(code) || brSkip_(b)) return;
    var k = nl(b[4]) + '|' + ymd_(b[1]);
    S[k] = round2_((S[k] || 0) + (Number(b[7]) || 0));
  });
  var byLoc = {};
  Object.keys(map.byWZ).forEach(function (w) { var l = nl(map.byWZ[w].location); if (l) byLoc[l] = w; });
  var rows = [], activate = {};
  Object.keys(T).sort().forEach(function (k) {
    var loc = locOf[k], d = k.split('|')[1], gap = round2_(T[k] - (S[k] || 0));
    var m = loc.match(/\bWZ\d{3,4}[A-Z]?\b/i), wz = m ? m[0].toUpperCase() : (byLoc[nl(loc)] || '');
    var sid = m ? wz : (wz && map.byWZ[wz] && map.byWZ[wz].brinksId) || loc.replace(/^Verizon Wireless\s*/i, '');
    var code = 'ACHB-' + (wz || sid) + '-' + d, live = gap > 0.01;
    if (!live && !have[code]) return;
    rows.push([code, d, Utilities.parseDate(d + ' 12:00', tz, 'yyyy-MM-dd HH:mm'), sid, loc, '', live ? 'ACH' : 'Superseded', live ? gap : 0,
      '', '', '', '', '', '', '', today, 'ach-backup', '',
      'ACH backup (smart safe): ACH $' + T[k] + ' vs Device Activity $' + (S[k] || 0)]);
    if (live && wz) activate[wz] = loc;
  });
  // Bags (physical drops) that are on the ACH report but on neither the Device Activity nor the Deposit Report
  var haveCode = {}; br.forEach(function (b) { haveCode[String(b[0]).trim()] = 1; });
  var locNumOf = {}; Object.keys(map.byLocNum || {}).forEach(function (n) { locNumOf[map.byLocNum[n]] = n; });
  var bags = {};
  ach.forEach(function (r) {
    var bag = String(r[4]).trim(), amt = Number(r[9]) || 0, act = String(r[6]);
    if (!bag || isDev(bag) || /variance/i.test(act) || !/credit/i.test(act) || amt <= 0) return;
    if (haveCode[bag] && !bags[bag]) return;                                     // already on Device Activity / Deposit Report
    var b0 = bags[bag] = bags[bag] || { bag: bag, d: ymd_(r[1]), loc: String(r[3]).replace(/\s+/g, ' ').trim(), by: String(r[5]).trim(), amt: 0 };
    b0.amt = round2_(b0.amt + amt);
  });
  var achBags = 0;
  Object.keys(bags).forEach(function (k) {
    var b = bags[k];
    if (haveCode[b.bag]) return;
    var m = b.loc.match(/\bWZ\d{3,4}[A-Z]?\b/i), hits = Object.keys(map.byWZ).filter(function (w) { return nl(map.byWZ[w].location) === nl(b.loc); });
    var wz = m ? m[0].toUpperCase() : hits.length === 1 ? hits[0] : '';
    var sid = m ? wz : hits.length ? map.byWZ[hits[0]].brinksId : b.loc.replace(/^Verizon Wireless\s*/i, '');
    var locNum = wz && !m ? (locNumOf[wz] || '') : '';
    rows.push([b.bag, b.d, Utilities.parseDate(b.d + ' 12:00', tz, 'yyyy-MM-dd HH:mm'), sid, b.loc, b.by, 'ACH', b.amt,
      '', '', '', '', '', '', '', today, 'ach-bag', locNum, 'Bag (ACH report only)']);
    achBags++;
  });
  return { rows: rows, activate: activate, achBags: achBags };
}

function achBackfill_() {
  var ach = readTab_(ACH_TAB); if (!ach.length) return;
  var tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var res = achBackupRows_(ach, readTab_(TABS.BR), loadStoreMap_(), today, tz);
  if (res.rows.length) upsertBrinks_(res.rows);
  var live = res.rows.filter(function (r) { return r[6] === 'ACH' && r[16] === 'ach-backup'; });
  logRun('ACH backup: ' + live.length + ' smart-safe store-days, $' + round2_(live.reduce(function (s, r) { return s + r[7]; }, 0)) + ' not on Device Activity; ' +
    (res.achBags || 0) + ' bag(s) only on the ACH report added');
  activateFromACH_(res.activate);
}

/** Pending Store Map rows with real ACH safe credits go live (Store ID = WZ#; Location # is filled in later by activateNewInstalls_). */
function activateFromACH_(activate) {
  var wzs = Object.keys(activate); if (!wzs.length) return;
  var sh = ss_().getSheetByName(TABS.MAP), data = sh.getDataRange().getValues(), h = data[0].map(String);
  var c = function (n) { return h.indexOf(n); }, iW = c('WZ Store ID'), iS = c('Brinks Store ID'), iL = c('Brinks Location Name'), iA = c('Active'), iN = c('Notes'), iName = c('Store Name');
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yyyy'), done = [];
  for (var i = 1; i < data.length; i++) {
    var w = String(data[i][iW]).trim().toUpperCase();
    if (!activate[w] || String(data[i][iA]).trim().toUpperCase() === 'Y') continue;
    var row = i + 1;
    if (iS >= 0 && !String(data[i][iS]).trim()) sh.getRange(row, iS + 1).setValue(w);
    if (iL >= 0 && !String(data[i][iL]).trim()) sh.getRange(row, iL + 1).setValue(activate[w]);
    sh.getRange(row, iA + 1).setValue('Y');
    if (iN >= 0) sh.getRange(row, iN + 1).setValue('Auto-activated ' + today + ' from ACH report (not on scheduled Brinks report yet; Location # pending)');
    done.push(w + ' ' + data[i][iName]);
  }
  if (!done.length) return;
  logRun('Stores activated from ACH report: ' + done.join(', '));
  try {
    adminMail_( 'Cash Recon: ' + done.length + ' store(s) activated from the ACH report',
      'These stores have smart-safe credits on the Brinks ACH report but are not on the scheduled Brinks report yet. They are now in the daily recon using ACH data:\n\n' +
      done.join('\n') + '\n\nAsk Brinks to add them to the scheduled Device Activity report.');
  } catch (e) { logRun('ACH activation email failed: ' + e.message); }
}

/** Manual: load new RQ / Brinks / ACH files, then re-run recon + netting for the last 14 days (continues automatically if it runs long). */
function achCatchUp() { setupTabs(); brinksCatchUp(14); }

function ymd_(v) {
  if (v === '' || v == null) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(v).trim(), m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
}

// ───────────────────────── EMAIL: Outlook relay (Zapier) with Gmail fallback ─────────────────────────
// Recon emails go out from the work Outlook account through a private Zapier workflow ("Cash Recon Email Relay (Outlook)").
// Script Properties: MAIL_RELAY_URL (the workflow's catch-hook URL) + MAIL_RELAY_SECRET. Config MAIL_VIA = outlook | gmail.
// If the relay isn't set up, is switched off, or the POST fails, the email goes out through Gmail (MailApp) as before.
function mailRelay_() {
  var p = PropertiesService.getScriptProperties(), url = p.getProperty('MAIL_RELAY_URL'), secret = p.getProperty('MAIL_RELAY_SECRET');
  if (!url || !secret || /^gmail$/i.test(String(getCfg_().MAIL_VIA || '').trim())) return null;
  return { url: url, secret: secret };
}
function sendMail_(o) {
  var relay = mailRelay_();
  if (relay) {
    try {
      // Delivery check: BCC the recon Gmail with a hidden token; verifyRelayDeliveries() confirms it arrived or resends via Gmail.
      var me = Session.getEffectiveUser().getEmail(), tok = 'crid' + Utilities.getUuid().replace(/-/g, '').slice(0, 20);
      var html = o.htmlBody ? o.htmlBody + '<div style="display:none;font-size:1px;color:#ffffff;max-height:0;overflow:hidden">' + tok + '</div>' : null;
      var res = UrlFetchApp.fetch(relay.url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        payload: JSON.stringify({ secret: relay.secret, to: o.to, cc: o.cc || '', bcc: [o.bcc, me].filter(String).join(','), reply_to: o.replyTo || '',
          subject: o.subject, html: html, text: html ? null : (o.body || '') + '\n\n[' + tok + ']' }) });
      var code = res.getResponseCode();
      if (code >= 200 && code < 300) { trackRelay_(tok, o); return 'outlook'; }
      logRun('Outlook relay HTTP ' + code + ' — sending via Gmail instead: ' + String(res.getContentText()).slice(0, 300));
    } catch (e) { logRun('Outlook relay error — sending via Gmail instead: ' + e.message); }
  }
  MailApp.sendEmail(o);
  return 'gmail';
}
var RELAY_GRACE_MIN = 10;   // minutes the Outlook relay gets before the Gmail fallback kicks in
function trackRelay_(tok, o) {
  try { CacheService.getScriptCache().put('rl_' + tok, JSON.stringify(o), 21600); } catch (e) { /* too large to cache: still verified, not auto-resent */ }
  PropertiesService.getScriptProperties().setProperty('rp_' + tok, JSON.stringify([Date.now(), String(o.subject || '').slice(0, 150)]));
}
/** Every 10 min: confirm each Outlook-relay email reached the recon Gmail (BCC copy). Missing after RELAY_GRACE_MIN → resend via Gmail + alert. */
function verifyRelayDeliveries() {
  var p = PropertiesService.getScriptProperties(), all = p.getProperties(), cache = CacheService.getScriptCache(), now = Date.now();
  var fell = [], lost = [], ok = 0;
  Object.keys(all).filter(function (k) { return k.indexOf('rp_') === 0; }).forEach(function (k) {
    var tok = k.slice(3), x = JSON.parse(all[k]), sentAt = x[0], subj = x[1];
    var hit = GmailApp.search('"' + tok + '" newer_than:2d', 0, 1);
    if (!hit.length) hit = GmailApp.search('from:operations.hub@nyconnectionli.com after:' + Math.floor(sentAt / 1000) +
      ' subject:"' + subj.replace(/["]/g, '') + '"', 0, 1);
    if (hit.length) { try { hit[0].moveToArchive(); } catch (e) {} p.deleteProperty(k); cache.remove('rl_' + tok); ok++; return; }
    if (now - sentAt < RELAY_GRACE_MIN * 60000) return;   // still within the grace window
    var raw = cache.get('rl_' + tok);
    if (raw) { var o = JSON.parse(raw); MailApp.sendEmail(o); fell.push(subj + ' → ' + o.to); }
    else lost.push(subj);
    p.deleteProperty(k); cache.remove('rl_' + tok);
  });
  if (!fell.length && !lost.length) return;
  var fb = JSON.parse(p.getProperty('relay_fallbacks') || '[]').filter(function (t) { return t > now - 7 * 864e5; });
  fell.concat(lost).forEach(function () { fb.push(now); }); p.setProperty('relay_fallbacks', JSON.stringify(fb));
  logRun('Outlook relay not delivered after ' + RELAY_GRACE_MIN + ' min: ' + fell.length + ' resent via Gmail' + (lost.length ? ', ' + lost.length + ' could not be resent' : ''));
  MailApp.sendEmail({ to: adminEmail_(), subject: '⚠️ Outlook relay delayed — ' + fell.length + ' email(s) sent via Gmail instead',
    body: 'These emails did not arrive through the Outlook relay (Zapier) within ' + RELAY_GRACE_MIN + ' minutes, so they were re-sent from Gmail:\n\n• ' +
      (fell.join('\n• ') || '(none)') + (lost.length ? '\n\nCould NOT be re-sent automatically (too large to hold) — use Cash Recon → Send today\'s recon now if needed:\n• ' + lost.join('\n• ') : '') +
      '\n\nIf Zapier catches up later, recipients may get a second copy. Nothing else to do unless this repeats.' });
}
function ensureRelayCheckTrigger_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('relay_check_trigger') === '1') return;
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'verifyRelayDeliveries'; }))
    ScriptApp.newTrigger('verifyRelayDeliveries').timeBased().everyMinutes(10).create();
  p.setProperty('relay_check_trigger', '1');
}
/** One-time setup from the editor: paste the relay URL + secret, run once, then delete the values from this function. */
function setMailRelay(url, secret) {
  if (!url || !secret) throw new Error('Pass the Zapier catch-hook URL and the relay secret');
  PropertiesService.getScriptProperties().setProperties({ MAIL_RELAY_URL: url, MAIL_RELAY_SECRET: secret });
  logRun('Outlook mail relay configured');
}
/** Manual: install the 10-minute delivery check right away. */
function setupRelayCheck() { PropertiesService.getScriptProperties().deleteProperty('relay_check_trigger'); ensureRelayCheckTrigger_(); logRun('Relay delivery check installed'); }
/** Sends a test through the relay to the admin. */
function testMailRelay() {
  var via = sendMail_({ to: adminEmail_(), subject: 'Cash Recon — test email via ' + (mailRelay_() ? 'Outlook relay' : 'Gmail'),
    htmlBody: '<p>Test from the Cash Recon engine at ' + new Date() + '.</p>' });
  logRun('testMailRelay sent via ' + via);
}

/** Run once from the editor: asks Google to grant every scope the engine needs (incl. "Connect to an external service",
 *  used to send the recon email through the Outlook relay). Then sends a test email through the relay. */
function authorizeMail() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  testMailRelay();
}

/** Manual: re-send yesterday's recon email (and, in TEST_MODE, the store-manager preview) as a sample. Changes no data. */
function sendSampleRecon() {
  var tz = Session.getScriptTimeZone();
  sendAlert_(addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1));
}

/** Manual: for the last N days, how many store-days have Brinks money from each report (Device Activity / Deposit Report / ACH only). */
function brinksCoverage(days) {
  var n = Number(days) || 5, tz = Session.getScriptTimeZone(), map = loadStoreMap_(), br = readTab_(TABS.BR);
  var end = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), out = [];
  for (var i = n - 1; i >= 0; i--) {
    var d = addDays_(end, -i), src = {};
    br.forEach(function (b) {
      if (normDate_(b[12]) !== d || brSkip_(b)) return;
      var w = String(b[13] || '?'), s = String(b[16]), k = s === 'ach-bag' || s === 'ach-backup' ? 'ACH' : /^import:/.test(s) ? 'Import' : String(b[18] || '') || /^SD-/.test(String(b[0])) ? 'DeviceActivity' : 'DepositReport';
      (src[w] = src[w] || {})[k] = 1;
    });
    var c = { DeviceActivity: 0, DepositReport: 0, ACH: 0, Import: 0 }, only = [];
    Object.keys(src).forEach(function (w) { var ks = Object.keys(src[w]); ks.forEach(function (k) { c[k] = (c[k] || 0) + 1; }); if (ks.length === 1 && ks[0] === 'ACH') only.push(w); });
    out.push(d + ': ' + Object.keys(src).length + ' stores with Brinks money · ' + JSON.stringify(c) + (only.length ? ' · ACH-only: ' + only.join(', ') : ''));
  }
  logRun('Brinks coverage\n' + out.join('\n'));
}

/** Manual, read-only: which ACH-report bags would be added because they're on neither Brinks report. */
function achBagPreview() {
  var tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var res = achBackupRows_(readTab_(ACH_TAB), readTab_(TABS.BR), loadStoreMap_(), today, tz);
  var bags = res.rows.filter(function (r) { return r[16] === 'ach-bag'; });
  console.log('ACH bag rows on neither Brinks report: ' + bags.length + ' · $' + round2_(bags.reduce(function (s, r) { return s + r[7]; }, 0)));
  bags.forEach(function (r) { console.log([r[0], r[1], r[4], 'sid=' + r[3], 'loc#=' + r[17], '$' + r[7]].join(' | ')); });
}

/** Manual, read-only: go-live readiness for turning TEST_MODE off (last N days of Daily_Log + Store Map contacts). */
function readinessReport(days) {
  var n = Number(days) || 7, tz = Session.getScriptTimeZone(), map = loadStoreMap_();
  var end = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), start = addDays_(end, -(n - 1));
  var st = {};
  readTab_(TABS.LOG).forEach(function (r) {
    var d = normDate_(r[0]); if (d < start || d > end) return;
    var w = String(r[1]), s = st[w] = st[w] || { rqDays: 0, brDays: 0, rq: 0, br: 0, open: 0 };
    if ((Number(r[5]) || 0) > 1) { s.rqDays++; s.rq += Number(r[5]); }
    if ((Number(r[6]) || 0) > 1) { s.brDays++; s.br += Number(r[6]); }
    if (/MISSING|SHORT|OVER|BRINKS ONLY/.test(String(r[16] || r[8])) && !/RESOLVED/.test(String(r[16]))) s.open++;
  });
  var noBrinks = [], partial = [], noSM = [], noDM = [], noRQ = [];
  Object.keys(map.byWZ).sort().forEach(function (w) {
    var m = map.byWZ[w]; if (!m.active) return;
    var s = st[w] || { rqDays: 0, brDays: 0, rq: 0, br: 0, open: 0 }, label = w + ' ' + m.name;
    if (s.rqDays && !s.brDays) noBrinks.push(label + ' (RQ $' + round2_(s.rq) + ' over ' + s.rqDays + 'd, Brinks $0)');
    else if (s.rqDays && s.brDays < s.rqDays / 2) partial.push(label + ' (Brinks ' + s.brDays + '/' + s.rqDays + ' cash days)');
    if (!s.rqDays && !s.brDays) noRQ.push(label);
    if (!m.smEmail) noSM.push(label + (s.open ? ' [' + s.open + ' open]' : ''));
    if (!m.dmEmail) noDM.push(label);
  });
  var out = ['Readiness ' + start + ' → ' + end + ' (' + Object.keys(map.byWZ).filter(function (w) { return map.byWZ[w].active; }).length + ' active stores)',
    'NO BRINKS DATA (' + noBrinks.length + '): ' + noBrinks.join('; '),
    'PARTIAL BRINKS (' + partial.length + '): ' + partial.join('; '),
    'NO RQ + NO BRINKS (' + noRQ.length + '): ' + noRQ.join('; '),
    'NO SM EMAIL (' + noSM.length + '): ' + noSM.join('; '),
    'NO DM EMAIL (' + noDM.length + '): ' + noDM.join('; ')];
  console.log(out.join('\n'));
}

/** Manual, read-only: active stores that are missing from recent RQ cash audit files — when each was last in RQ,
 *  and whether Brinks still shows deposits for them (deposits but no RQ = the RQ export is leaving the store out). */
function rqCoverage(days) {
  var n = Number(days) || 14, tz = Session.getScriptTimeZone(), map = loadStoreMap_();
  var end = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), start = addDays_(end, -(n - 1));
  var fileDays = {}, rqDays = {}, rqLast = {}, rqName = {};
  readTab_(TABS.RQ).forEach(function (r) {
    var d = normDate_(r[0]), w = String(r[1]).trim(); if (!w) return;
    if (!rqLast[w] || d > rqLast[w]) rqLast[w] = d;
    rqName[w] = String(r[2]);
    if (d >= start && d <= end) { fileDays[d] = 1; (rqDays[w] = rqDays[w] || {})[d] = 1; }
  });
  var brDays = {}, brLast = {};
  readTab_(TABS.BR).forEach(function (b) {
    var w = String(b[13] || '').trim(), d = normDate_(b[12]); if (!w || !d || brSkip_(b)) return;
    if (!brLast[w] || d > brLast[w]) brLast[w] = d;
    if (d >= start && d <= end && (Number(b[7]) || 0) > 1) (brDays[w] = brDays[w] || {})[d] = 1;
  });
  var nFiles = Object.keys(fileDays).length, out = ['RQ coverage ' + start + ' → ' + end + ' (' + nFiles + ' RQ files loaded)'];
  Object.keys(map.byWZ).sort().forEach(function (w) {
    var m = map.byWZ[w]; if (!m.active) return;
    var rd = Object.keys(rqDays[w] || {}).length, bd = Object.keys(brDays[w] || {}).length;
    if (rd >= nFiles - 1) return;
    out.push(w + ' ' + m.name + ': in RQ ' + rd + '/' + nFiles + ' days (last ' + (rqLast[w] || 'never') + (rqName[w] ? ', as "' + rqName[w] + '"' : '') +
      ') · Brinks deposits ' + bd + ' days (last ' + (brLast[w] || 'never') + ')');
  });
  console.log(out.join('\n'));
}

/** Manual: send yesterday's recon email to the live list (DMs + recon team) even while TEST_MODE is on.
 *  Store-manager emails are NOT sent; TEST_MODE stays as it is. */
function sendReconToDMs() {
  var tz = Session.getScriptTimeZone();
  sendAlert_(addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), { forceLive: true, skipStores: true });
}

/** Manual: send yesterday's recon email now (from whatever Daily_Log has) and mark it sent so runDaily won't repeat it. */
function sendTodaysReconNow() {
  var tz = Session.getScriptTimeZone(), d = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  sendAlert_(d);
  PropertiesService.getScriptProperties().setProperty('alert_sent_' + d, '1');
}

/** Manual: resend yesterday's store-manager emails only for the stores in Config RESEND_SM (comma-separated WZ #s),
 *  e.g. after fixing a bounced address. Does not resend the main recon. */
function resendStoreAlerts() {
  var cfg = getCfg_(), tz = Session.getScriptTimeZone(), d = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  var only = String(cfg.RESEND_SM || '').toUpperCase().split(/[,\s]+/).filter(String); if (!only.length) return logRun('RESEND_SM is empty');
  var log = readTab_(TABS.LOG).filter(function (r) { return normDate_(r[0]) === d; });
  var day = Utilities.formatDate(new Date(d + 'T12:00:00'), tz, 'EEE M/d');
  var money = function (n) { return (n < 0 ? '-$' : '$') + Math.abs(Number(n)).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  sendStoreAlerts_(d, log, cfg, day, money, only);
}

/** Manual: send samples of yesterday's store-manager emails for the stores in Config RESEND_SM to Config SEND_COPY_TO only. */
function sendSmSample() {
  var cfg = getCfg_(), tz = Session.getScriptTimeZone(), d = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  var to = String(cfg.SEND_COPY_TO || '').trim(), only = String(cfg.RESEND_SM || '').toUpperCase().split(/[,\s]+/).filter(String);
  if (!to || !only.length) return logRun('sendSmSample needs SEND_COPY_TO and RESEND_SM');
  var log = readTab_(TABS.LOG).filter(function (r) { return normDate_(r[0]) === d; });
  var day = Utilities.formatDate(new Date(d + 'T12:00:00'), tz, 'EEE M/d');
  var money = function (n) { return (n < 0 ? '-$' : '$') + Math.abs(Number(n)).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  sendStoreAlerts_(d, log, cfg, day, money, only, to);
}

/** Manual: send yesterday's recon email only to Config SEND_COPY_TO (e.g. someone just added to the list). No SM emails. */
function sendReconCopy() {
  var cfg = getCfg_(), tz = Session.getScriptTimeZone(), to = String(cfg.SEND_COPY_TO || '').trim();
  if (!to) return logRun('SEND_COPY_TO is empty');
  sendAlert_(addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1), { forceLive: true, skipStores: true, to: to });
}

/** One-off: add 'NO SAFE' rows (RQ cashout, no active Brinks safe) to past days without touching any existing row. */
function backfillNoSafe() {
  var from = '2026-11-01', tz = Session.getScriptTimeZone();
  var to = addDays_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), -1);
  var map = loadStoreMap_(), have = {}, rqBy = {};
  readTab_(TABS.LOG).forEach(function (r) { have[normDate_(r[0]) + '|' + r[1]] = 1; });
  readTab_(TABS.RQ).forEach(function (r) {
    var d = normDate_(r[0]), w = String(r[1] || '');
    if (!w || d < from || d > to || !map.byWZ[w] || map.byWZ[w].active || have[d + '|' + w]) return;
    var k = d + '|' + w; rqBy[k] = (rqBy[k] || 0) + (Number(r[6]) || 0);
  });
  var byDate = {};
  Object.keys(rqBy).forEach(function (k) {
    var p = k.split('|'), s = map.byWZ[p[1]];
    (byDate[p[0]] = byDate[p[0]] || []).push({ wz: p[1], store: s.name, company: s.company, dm: s.dm, rq: round2_(rqBy[k]), brinks: 0, diff: 0,
      status: 'NO SAFE', bags: 0, notes: 'No active Brinks safe - cashout only' });
  });
  var n = 0;
  Object.keys(byDate).sort().forEach(function (d) { upsertDailyLog_(d, byDate[d]); n += byDate[d].length; });
  logRun('backfillNoSafe: ' + n + ' rows across ' + Object.keys(byDate).length + ' days');
  Logger.log(n + ' rows across ' + Object.keys(byDate).length + ' days');
}

/* ───── Monthly reports (Sales Summary + Checks Summary). The Mac mini pulls RQ "Sales By Invoice" (Last Month) at 7:00 AM
   on the 1st, builds Monthly_Sales_Summary_YYYY-MM.html/.xlsx and Monthly_Checks_Summary_YYYY-MM.html/.xlsx and saves them
   to Google Drive. monthlyReportsRun (trigger, 1st of the month ~8:30 AM) emails both to Config MONTHLY_REPORTS_TO.
   If the files are not there yet it alerts the admin and retries hourly (3 tries). ───── */
var MONTHLY_REPORTS = [
  { prefix: 'Monthly_Sales_Summary_', title: 'Monthly Sales Summary' },
  { prefix: 'Monthly_Checks_Summary_', title: 'Monthly Checks Summary' }
];
function prevMonth_() { var d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM'); }
/** Newest Drive file with this exact name (Drive for desktop can leave duplicates). */
function newestFile_(name) {
  var it = DriveApp.getFilesByName(name), best = null;
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed() && (!best || f.getLastUpdated() > best.getLastUpdated())) best = f; }
  return best;
}
function monthlyFiles_(ym) {
  return MONTHLY_REPORTS.map(function (r) {
    return { r: r, html: newestFile_(r.prefix + ym + '.html'), xlsx: newestFile_(r.prefix + ym + '.xlsx') };
  });
}
function sendMonthlyReport_(f, ym, to, preview) {
  var mon = Utilities.formatDate(new Date(ym + '-15T12:00:00'), Session.getScriptTimeZone(), 'MMMM yyyy');
  var subject = (preview ? '[PREVIEW] ' : '') + f.r.title + ' — ' + mon;
  MailApp.sendEmail({ to: to, subject: subject, htmlBody: f.html.getBlob().getDataAsString('UTF-8'),
    body: f.r.title + ' - ' + mon + '. Open in an HTML email app. Excel attached.',
    attachments: f.xlsx ? [f.xlsx.getBlob()] : [], name: 'NY Connection Reports' });
  logRun(f.r.title + (preview ? ' preview' : '') + ' sent: ' + mon + ' -> ' + to);
  return subject;
}
/** Trigger target (1st of the month ~8:30 AM): send last month's reports once. */
function monthlyReportsRun() {
  var ym = prevMonth_(), props = PropertiesService.getScriptProperties();
  if (props.getProperty('monthly_sent_' + ym)) return;
  var cfg = getCfg_(), to = String(cfg.MONTHLY_REPORTS_TO || '').trim();
  if (!to) { adminMail_('⚠️ Monthly reports not sent — no recipients', 'Config MONTHLY_REPORTS_TO is blank, so the ' + ym + ' monthly reports were not emailed.'); return; }
  var files = monthlyFiles_(ym), missing = files.filter(function (f) { return !f.html; }).map(function (f) { return f.r.prefix + ym + '.html'; });
  if (missing.length) {
    var tries = Number(props.getProperty('monthly_tries_' + ym) || 0) + 1;
    props.setProperty('monthly_tries_' + ym, String(tries));
    var again = tries < 4;
    if (again) ScriptApp.newTrigger('monthlyReportsRetry').timeBased().after(60 * 60 * 1000).create();
    adminMail_('⚠️ Monthly reports for ' + ym + ' not ready' + (again ? ' — retrying in 1 hour' : ' — giving up'),
      'Missing in Google Drive: ' + missing.join(', ') + '\n\nThe Mac mini builds these at 7:00 AM on the 1st (log: ~/Library/Logs/rq-pull.log, lines starting MONTHLY / BUILD).\n' +
      (again ? 'Try ' + tries + ' of 4. ' : 'After 4 tries nothing was sent. Run ~/rq-pull/run_monthly_reports_now.command on the Mac mini, then run monthlyReportsRun in Apps Script.'));
    return;
  }
  files.forEach(function (f) { sendMonthlyReport_(f, ym, to, false); });
  props.setProperty('monthly_sent_' + ym, new Date().toISOString());
}
/** One-shot retry: clears its own trigger, then tries again. */
function monthlyReportsRetry() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'monthlyReportsRetry') ScriptApp.deleteTrigger(t); });
  monthlyReportsRun();
}
/** Preview last month's (or a given month's) reports to the admin only. */
function monthlyReportsPreview(ym) {
  ym = (typeof ym === 'string' && /^\d{4}-\d{2}$/.test(ym)) ? ym : prevMonth_();
  var files = monthlyFiles_(ym), to = getCfg_().MONTHLY_REPORTS_PREVIEW_TO || 'jon.sanchez@nyconnectionli.com';
  files.forEach(function (f) { if (!f.html) throw new Error('Missing ' + f.r.prefix + ym + '.html in Drive'); });
  files.forEach(function (f) { Logger.log('Sent ' + sendMonthlyReport_(f, ym, to, true) + ' to ' + to); });
}
function monthlyReportsPreviewNovember() { monthlyReportsPreview('2026-11'); }
/** One-time setup: the monthly trigger (1st of the month, 8:30 AM script time zone). */
function setupMonthlyReports() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'monthlyReportsRun') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('monthlyReportsRun').timeBased().onMonthDay(1).atHour(8).nearMinute(30).create();
  Logger.log('Monthly reports trigger set: day 1, ~8:30 AM ' + Session.getScriptTimeZone() + ' · recipients: ' + (getCfg_().MONTHLY_REPORTS_TO || '(Config MONTHLY_REPORTS_TO is blank)'));
}

/** One-off correction: stores flagged "Missing deposit" in the 1 PM email because the Brinks Device Activity report came late.
 *  Emails each corrected store's SM (DM cc'd) and one summary to the DMs involved + recon team. */
function sendDepositCorrections() {
  var d = '2026-12-02';
  // The 41 stores listed as "Missing deposit" in the 1 PM email for Wed 12/2
  var flagged = 'WZ1532 WZ1607 WZ1527 WZ1623 WZ1595 WZ1524 WZ1619 WZ1590 WZ1613 WZ1609 WZ1589 WZ1473 WZ1605 WZ1610 WZ1585 WZ1626 WZ1097 WZ1617 WZ1594 WZ1531 WZ1596 WZ1096 WZ1523 WZ1611 WZ1588 WZ1598 WZ1621 WZ244C WZ1376 WZ1624 WZ1587 WZ1597 WZ1526 WZ1481 WZ1608 WZ1593 WZ1627 WZ1482 WZ1377 WZ1492 WZ1618'.split(' ');
  var cfg = getCfg_(), tz = Session.getScriptTimeZone(), map = loadStoreMap_(), wz = {};
  flagged.forEach(function (w) { wz[w] = 1; });
  // keep only the ones that now show a deposit (not still missing / short)
  var log = readTab_(TABS.LOG).filter(function (r) { return normDate_(r[0]) === d && wz[String(r[1]).toUpperCase()]; })
    .filter(function (r) { var st = String(r[16] || r[8]); return /RESOLVED/.test(st) || !/MISSING|SHORT/.test(st); })
    .sort(function (a, b) { return Number(b[6]) - Number(a[6]); });
  var day = Utilities.formatDate(new Date(d + 'T12:00:00'), tz, 'EEE M/d');
  var money = function (n) { return (n < 0 ? '-$' : '$') + Math.abs(Number(n)).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  var sm = 0, noSM = [], dms = {}, rows = [];
  log.forEach(function (r) {
    var s = map.byWZ[r[1]] || {};
    rows.push('<tr style="border-top:1px solid #eee"><td>' + r[2] + ' <span style="color:#888">' + r[1] + '</span></td><td>' + (s.dm || '') + '</td><td align="right">' + money(r[5]) + '</td><td align="right">' + money(r[6]) + '</td><td style="color:#188038"><b>Received</b></td></tr>');
    String(s.dmEmail || '').split(/[,;]\s*/).filter(String).forEach(function (e) { dms[e.trim()] = 1; });
    if (!s.smEmail) { noSM.push(r[2]); return; }
    var html = '<div style="font:14px Arial;color:#202124;max-width:640px">' + emailHeader_(r[2] + ' (' + r[1] + ') · ' + day + ' · Correction', reportTimes_(d)) +
      '<p>Hi ' + (String(s.sm).split(/[ ,&]/)[0] || 'team') + ',</p>' +
      '<p><b>Please disregard today\'s "Missing deposit" email for ' + day + '.</b> Brinks sent the smart-safe report late, so your drop wasn\'t in the system when the 1 PM email went out. Your deposit has been received and matches:</p>' +
      '<table cellpadding="7" style="border-collapse:collapse;font:14px Arial;border:1px solid #e0e0e0">' +
      '<tr><td style="color:#666">Status</td><td><b style="color:#188038">Deposit received ✅</b></td></tr>' +
      '<tr style="border-top:1px solid #eee"><td style="color:#666">RQ cash deposit</td><td>' + money(r[5]) + '</td></tr>' +
      '<tr style="border-top:1px solid #eee"><td style="color:#666">Brinks deposit</td><td>' + money(r[6]) + '</td></tr></table>' +
      '<p style="margin-top:14px">No action needed — thank you, and sorry for the confusion.</p></div>';
    sendMail_({ to: s.smEmail, cc: s.dmEmail || '', subject: '✅ Correction: ' + r[2] + ' — deposit received for ' + day, htmlBody: html,
      replyTo: [s.dmEmail, replyTo_(cfg)].filter(String).join(',') });
    sm++;
  });
  if (rows.length) {
    var to = Object.keys(dms).concat(String(cfg.RECON_TEAM || '').split(/[,;]\s*/), String(cfg.EXTRA_ALERT_TO || '').split(/[,;]\s*/), [adminEmail_()]).filter(String).join(',');
    sendMail_({ to: to, subject: '✅ Correction — ' + rows.length + ' stores DID deposit on ' + day + ' (Brinks report was late)',
      htmlBody: '<div style="font:14px Arial;color:#202124;max-width:760px">' + emailHeader_('Correction · ' + day, reportTimes_(d)) +
        '<p>Team — Brinks did not send the smart-safe (Device Activity) report this morning, so today\'s 1 PM recon email listed smart-safe stores as <b>Missing deposit</b> even though they dropped. We loaded the report and re-ran the recon. <b>These ' + rows.length + ' stores deposited — no follow-up needed.</b> Store managers were emailed a correction.</p>' +
        '<table cellpadding="6" style="border-collapse:collapse;font:13px Arial"><tr style="background:#f1f3f4"><th align="left">Store</th><th align="left">DM</th><th align="right">RQ</th><th align="right">Brinks</th><th align="left">Status</th></tr>' + rows.join('') + '</table>' +
        '<p>Stores not on this list that were flagged today still need follow-up — see the dashboard for the current status.</p></div>', replyTo: replyTo_(cfg) });
  }
  logRun('Deposit corrections ' + d + ': ' + rows.length + ' stores corrected, ' + sm + ' SM emails, summary to DMs' + (noSM.length ? '; no SM email: ' + noSM.join(', ') : ''));
  Logger.log(rows.length + ' corrected, ' + sm + ' SM emails');
}
