// RQ Cash Audit Trail pull — re-runs the saved "Yesterday / all stores / CASHOUT" report and downloads the xlsx.
// Started by launchd at 6:00 AM on the Mac mini; waits until 11:00 AM (PULL_AT_HOUR) before pulling.
// Sign-in: fully automatic — iQmetrix username, then Microsoft email/password from Keychain "rq-pull", then "Stay signed in? → Yes".
// Download: iQmetrix reporting API (same call the Download button makes), using the page's own sign-in token.
const { chromium } = require('playwright');
const { execSync } = require('child_process');
const path = require('path');
const fs = require('fs');

const API      = 'https://reporting.iqmetrix.net/';
const PROFILE  = process.env.RQ_PROFILE || path.join(process.env.HOME, '.rq-pull-profile');
const LOG      = path.join(process.env.HOME, 'Library/Logs/rq-pull.log');
const HEADLESS = !process.env.HEADED;
const REPORT   = 'Cash Audit Trail Report';
const MAX_WAIT_MIN = 75;   // Hub can queue for a long time on busy days; we keep polling (and reuse runs already in flight) instead of failing at 15 min
const MIN_STORES = 50;   // floor; the real rule is 'never fewer stores than the last good pull' (STATE file)
const STATE = path.join(process.env.HOME, 'rq-pull/state.json');
const TARGET = process.env.RQ_DATE || '';   // backfill: RQ_DATE=YYYY-MM-DD pulls that one day (always builds a fresh report)
const mdY = (iso) => { const [y, m, d] = iso.split('-'); return `${m}/${d}/${y}`; };

// Build the report from scratch on the "Select a Report" form: Cash Audit Trail · every enabled store · Yesterday (or TARGET day) · Cashout.
// Used when RQ's history has no all-stores run to re-run (Hub clears it), and for backfills.
async function createReport(frame, page) {
  const search = frame.locator('input[class*="tree-picker__search-box"]').first();
  await search.waitFor({ timeout: 90000 });
  if (!(await frame.locator('[class*="tree-picker"]').filter({ hasText: 'Cash Audit Trail' }).count())) {
    await search.click(); await sleep(800);
    await search.pressSequentially('Cash Audit', { delay: 60 }); await sleep(2500);
    await frame.locator('div[class*="tree-picker__result___"]').filter({ hasText: 'Cash Audit Trail' }).first().click();
  }
  const locInput = frame.getByPlaceholder('Select a location').first();
  await locInput.waitFor({ timeout: 30000 }); await sleep(1500);
  // Location: By Location -> tick every store (list scrolls; no select-all) -> Add to Report
  await locInput.click(); await sleep(2500);
  await frame.getByText('By Location', { exact: true }).first().click(); await sleep(3000);
  const picked = new Set(); let stall = 0;
  for (let round = 0; round < 100 && stall < 3; round++) {
    const r = await frame.locator('body').evaluate(() => {
      const cbs = [...document.querySelectorAll('li input[type=checkbox]')], names = [];
      for (const c of cbs) { if (!c.checked) c.click(); names.push((c.closest('li').innerText || '').trim()); }
      let sc = cbs[0] && cbs[0].closest('ul'); while (sc && sc.scrollHeight <= sc.clientHeight + 2) sc = sc.parentElement;
      let moved = false; if (sc) { const b = sc.scrollTop; sc.scrollTop = b + sc.clientHeight * 0.8; moved = sc.scrollTop !== b; }
      return { names, moved };
    });
    const n0 = picked.size; r.names.forEach(n => n && picked.add(n));
    stall = (!r.moved && picked.size === n0) ? stall + 1 : 0;
    await sleep(400);
  }
  await frame.getByRole('button', { name: 'Add to Report' }).click({ timeout: 15000 }); await sleep(2500);
  const locVal = await frame.locator('hub-input input').first().inputValue().catch(() => '');
  const nLoc = Number((locVal.match(/(\d+) locations? selected/) || [])[1] || 0);
  if (nLoc < MIN_STORES) throw new Error(`Create: only ${nLoc} locations selected ("${locVal}")`);
  // Date range
  await frame.locator('report-date-picker select-box').first().click(); await sleep(1200);
  await frame.locator('report-date-picker dropdown-item:visible').filter({ hasText: TARGET ? /^\s*Date Range\s*$/ : /^\s*Yesterday\s*$/ }).first().click(); await sleep(1500);
  if (TARGET) {
    for (const [i, v] of [[0, mdY(TARGET)], [1, mdY(TARGET)]]) {
      const inp = frame.locator('report-date-picker date-picker input').nth(i);
      await inp.click(); await inp.fill(v); await inp.press('Tab'); await sleep(1200);
    }
    await page.keyboard.press('Escape').catch(() => {}); await sleep(800);
  }
  // Transaction type: Cashout
  await frame.locator('select-box').filter({ hasText: /Any Type|Cashout/ }).first().click(); await sleep(1200);
  await frame.locator('dropdown-item:visible').filter({ hasText: /^\s*Cashout\s*$/ }).first().click(); await sleep(1500);
  const form = (await frame.locator('form, [class*="report-form"], body').first().innerText()).replace(/\s+/g, ' ').slice(0, 300);
  const create = frame.getByRole('button', { name: 'Create', exact: true });
  if (!(await create.isEnabled())) throw new Error('Create button still disabled — form: ' + form);
  await create.click();
  log(`Created new report: ${nLoc} locations, ${TARGET ? 'date ' + TARGET : 'Yesterday'}, Cashout`);
  return nLoc;
}
const readState = () => { try { return JSON.parse(fs.readFileSync(STATE, 'utf8')); } catch (e) { return {}; } };

function driveRoot() {
  const cs = path.join(process.env.HOME, 'Library/CloudStorage');
  try { const g = fs.readdirSync(cs).find(n => n.startsWith('GoogleDrive-')); if (g) return path.join(cs, g, 'My Drive'); } catch (e) {}
  return null;
}
const OUT_DIR = process.env.RQ_OUT_DIR || (driveRoot() ? path.join(driveRoot(), 'Brinks Recon/RQ Cash Audit') : path.join(process.env.HOME, 'rq-pull/output'));

const redact = (m) => String(m).replace(/Bearer\s+[A-Za-z0-9._\-]+/g, 'Bearer [redacted]').replace(/(cookie|authorization):[^\n]*/gi, '$1: [redacted]');
const log = (m) => { const l = `${new Date().toISOString()} ${redact(m)}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch (e) {} };
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
function localDate(offsetDays) { const d = new Date(); d.setDate(d.getDate() + offsetDays); return d.toLocaleDateString('en-CA'); } // YYYY-MM-DD local

async function ssoLogin(page) {
  const user = execSync(`security find-generic-password -s rq-pull | grep '"acct"' | sed 's/.*="\\(.*\\)"/\\1/'`, { encoding: 'utf8', shell: '/bin/bash' }).trim();
  log('Signing in as ' + user);
  await page.waitForLoadState('domcontentloaded').catch(() => {});
  if (/signin\.iqmetrix\.net/.test(page.url())) {
    await page.locator('input[type="text"], input[type="email"]').first().waitFor({ timeout: 30000 });
    await page.locator('input[type="text"], input[type="email"]').first().fill(user);
    await page.getByRole('button', { name: /next/i }).click();
  }
  const ms = (sel) => page.locator(sel).first();
  const vis = async (sel) => ms(sel).isVisible().catch(() => false);
  let pwTries = 0;
  const end = Date.now() + 120000;
  while (Date.now() < end) {
    await sleep(2500);
    const u = page.url();
    if (/hub\.iqmetrix\.net/.test(u)) { log('Signed in'); return; }
    if (!/microsoftonline|login\.live|login\.microsoft/.test(u)) continue;
    try {
      // MFA / code prompts can't be automated — stop with a clear message
      if (await vis('#idDiv_SAOTCAS_Title, #idTxtBx_SAOTCC_OTC, #idDiv_SAOTCC_Title, [data-viewid="idRemoteNGC"]'))
        throw new Error('MFA_REQUIRED — Microsoft asked for MFA. Run ~/Documents/rq-pull/login.command and sign in once.');
      // "Stay signed in?" → tick "Don't show again" and click Yes
      if (await vis('#KmsiCheckboxField') || await page.getByText(/Stay signed in\?/i).first().isVisible().catch(() => false)) {
        if (await vis('#KmsiCheckboxField')) await ms('#KmsiCheckboxField').check().catch(() => {});
        await (await vis('#idSIButton9') ? ms('#idSIButton9') : page.getByRole('button', { name: /^Yes$/ })).click();
        log('Clicked "Stay signed in? → Yes"'); continue;
      }
      // Account picker
      const tile = page.locator(`[data-test-id="${user}"], div[role="button"]:has-text("${user}")`).first();
      if (await tile.isVisible().catch(() => false)) { await tile.click(); log('Picked account'); continue; }
      // Password page
      if (await page.locator('input[type="password"]').locator('visible=true').count()) {
        if (++pwTries > 2) throw new Error('PASSWORD_REJECTED — update it: security add-generic-password -U -s rq-pull -a ' + user + ' -w');
        const pw = execSync('security find-generic-password -s rq-pull -w', { encoding: 'utf8' }).trim();
        await page.locator('input[name="passwd"], input[type="password"]').locator('visible=true').first().fill(pw);
        await (await vis('#idSIButton9') ? ms('#idSIButton9') : page.getByRole('button', { name: /sign in/i })).click();
        log('Entered Microsoft password'); continue;
      }
      // Email page (only when the box is visible AND empty — Microsoft keeps it in the DOM behind the password step)
      const emailBox = page.locator('input[name="loginfmt"]').locator('visible=true').first();
      if (await emailBox.count() && !(await emailBox.inputValue().catch(() => 'x'))) {
        await emailBox.fill(user); await ms('#idSIButton9').click(); log('Entered Microsoft email'); continue;
      }
      if (await vis('#passwordError, #usernameError'))
        throw new Error('PASSWORD_REJECTED — Microsoft says: ' + (await ms('#passwordError, #usernameError').innerText()));
    } catch (e) { if (/MFA_REQUIRED|PASSWORD_REJECTED/.test(e.message)) throw e; /* mid-redirect — retry */ }
  }
  throw new Error('Sign-in did not complete in 120s (stuck at ' + page.url().split('?')[0] + ')');
}

const PULL_AT_HOUR = Number(process.env.RQ_PULL_HOUR || 11);   // launchd starts us at 6 AM; wait until 11 AM so late cashouts/edits are in (RQ_NOW=1 skips the wait)

(async () => {
  if (!process.env.RQ_NOW && !TARGET) {
    const at = new Date(); at.setHours(PULL_AT_HOUR, 0, 0, 0);
    const wait = at - Date.now();
    if (wait > 0) { log(`Waiting until ${PULL_AT_HOUR}:00 to pull (${Math.round(wait / 60000)} min)`); await sleep(wait); }
  }
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const ctx = await chromium.launchPersistentContext(PROFILE, { headless: HEADLESS, viewport: { width: 1400, height: 1000 } });
  const page = ctx.pages()[0] || await ctx.newPage();
  let auth = null;
  ctx.on('request', (r) => { if (r.url().startsWith(API)) { const a = r.headers()['authorization']; if (a) auth = a; } });
  const api = async (p) => {   // iQmetrix reporting API is sometimes slow: 90 s timeout, up to 4 tries
    let last;
    for (let i = 1; i <= 4; i++) {
      try {
        const r = await ctx.request.get(API + p, { headers: { authorization: auth, accept: 'application/json' }, timeout: 90000 });
        if (r.ok()) return r;
        last = new Error(`API ${p} -> ${r.status()}`);
      } catch (e) { last = e; }
      log(`API ${p} attempt ${i} failed: ${String(last.message).split('\n')[0]}`);
      await new Promise(res => setTimeout(res, 20000 * i));
    }
    throw last;
  };
  try {
    await page.goto('https://hub.iqmetrix.net/#rqreporting/', { waitUntil: 'domcontentloaded' });
    await sleep(3000);
    if (!/hub\.iqmetrix\.net/.test(page.url())) {
      await ssoLogin(page);
      await page.goto('https://hub.iqmetrix.net/#rqreporting/', { waitUntil: 'domcontentloaded' });
    }
    const frame = page.frameLocator('iframe[src*="hub.app.rqreporting"]');
    // Rows anywhere on the page (Completed or Failed list) — the page layout changes, so don't depend on "the last table".
    const catRows = () => frame.locator('tbody tr:visible').filter({ hasText: REPORT });
    await frame.locator('input[class*="tree-picker__search-box"]').first().waitFor({ timeout: 90000 });
    await catRows().first().waitFor({ timeout: 30000 }).catch(() => log('No Cash Audit Trail runs in RQ history — will build the report from scratch'));
    for (let i = 0; i < 20 && !auth; i++) await sleep(500);
    if (!auth) throw new Error('Could not capture the reporting API token');

    const before = new Set((await (await api('v2/tasks')).json()).map(t => t.Id));
    // Pick the template: newest Cash Audit Trail row that is Yesterday + CASHOUT and covers the MOST stores.
    // (A custom/filtered run someone did by hand can sit on top of the list — it must never be the one re-run.)
    const rows = catRows(), nRows = Math.min(await rows.count(), 30);
    let pick = -1, pickN = 0, tmpl = '';
    for (let i = 0; i < nRows; i++) {
      const t = (await rows.nth(i).innerText()).replace(/\s+/g, ' ');
      if (!/Yesterday/.test(t) || !/CASHOUT/.test(t)) continue;
      const m = t.match(/and (\d+) more stores?/i), n = /\bAll (Locations|Stores)\b/i.test(t) ? 9999 : m ? Number(m[1]) + 1 : 1;
      if (n > pickN) { pick = i; pickN = n; tmpl = t; }            // rows are newest-first, so ties keep the newest
    }
    const lastGood = readState().stores || 0;
    let useCreate = !!TARGET;
    if (!useCreate && pick < 0) { useCreate = true; log('No Yesterday/CASHOUT all-stores row in history — building it from scratch'); }
    else if (!useCreate && pickN < 9999 && (pickN < lastGood || pickN < MIN_STORES)) { useCreate = true; log(`Best history row covers ${pickN} stores (last good ${lastGood}) — building a fresh all-stores report instead`); }
    if (!useCreate) { if (pick > 0) log(`Skipped ${pick} newer Cash Audit Trail row(s) that were custom/filtered runs`); log(`Template row #${pick} (${pickN} stores): ` + tmpl.slice(0, 160)); }
    const submit = async () => {
      if (useCreate) { pickN = await createReport(frame, page); return; }
      await rows.nth(pick).getByRole('button', { name: /^More/ }).click();
      await frame.getByText('Re-run', { exact: true }).locator('visible=true').first().click();
      log('Re-run submitted');
    };

    // Today's runs of this same report (all-stores, Yesterday, CASHOUT) — e.g. an earlier attempt that timed out, or one run by hand.
    const nStores = (d) => { const m = String(d).match(/and (\d+) more stores?/i); return /\bAll (Locations|Stores)\b/i.test(d) ? 9999 : m ? Number(m[1]) + 1 : 1; };
    const sameReport = (t) => t.Name === REPORT && /CASHOUT/i.test(t.Description) && nStores(t.Description) >= Math.max(MIN_STORES, lastGood - 5)
      && (TARGET ? !before.has(t.Id) : /Yesterday/.test(t.Description));
    const todayLocal = new Date().toLocaleDateString('en-CA');
    const ranToday = (t) => new Date(t.RequestedDateUtc + (/Z$/.test(t.RequestedDateUtc) ? '' : 'Z')).toLocaleDateString('en-CA') === todayLocal;
    const tryDownload = async (t) => {
      try {
        const r = await api(`v2/tasks(${t.Id})/results?response=xlsx`);
        const b = await r.body();
        if (b.length > 1000 && b.slice(0, 2).toString() === 'PK') { t._buf = b; return t; }
        log(`Result not ready yet (${b.length} bytes, ${r.headers()['content-type']})`);
      } catch (e) { log('Result not ready yet: ' + e.message); }
      return null;
    };

    let task = null, watch = null;
    const prior = TARGET ? [] : (await (await api('v2/tasks')).json()).filter(t => sameReport(t) && ranToday(t))
      .sort((a, b) => b.RequestedDateUtc.localeCompare(a.RequestedDateUtc));
    for (const t of prior.filter(t => t.Status === 'Complete')) { if ((task = await tryDownload(t))) { log(`Reusing today's completed run ${t.Id.slice(0, 8)}`); break; } }
    if (!task) {
      const pending = prior.find(t => !/complete|fail|error|cancel/i.test(t.Status));
      if (pending) { watch = pending.Id; log(`Today's run ${pending.Id.slice(0, 8)} is still ${pending.Status} — waiting on it instead of queuing another`); }
      else await submit();
    }

    // Poll: take whichever of today's runs completes first (the one we watch/submitted, or any other all-stores run).
    const deadline = Date.now() + MAX_WAIT_MIN * 60000;
    let lastLog = 0, reruns = 0;
    while (!task && Date.now() < deadline) {
      await sleep(20000);
      const tasks = (await (await api('v2/tasks')).json()).filter(t => sameReport(t) && (TARGET ? true : (ranToday(t) || !before.has(t.Id))));
      const done = tasks.filter(t => t.Status === 'Complete').sort((a, b) => b.RequestedDateUtc.localeCompare(a.RequestedDateUtc));
      for (const t of done) { if ((task = await tryDownload(t))) break; }
      if (task) break;
      const bad = tasks.find(t => (watch ? t.Id === watch : !before.has(t.Id)) && /fail|error|cancel/i.test(t.Status));
      if (bad) {   // RQ Hub sometimes errors a run on busy days: wait, re-run the same template, up to 3 times
        if (reruns >= 3) throw new Error('Report task ' + bad.Status + ' (after ' + reruns + ' re-runs)');
        reruns++; before.add(bad.Id); watch = null;
        log(`Hub run ${bad.Id.slice(0, 8)} = ${bad.Status}; re-running in 3 min (${reruns}/3)`);
        await sleep(180000);
        await submit();
        continue;
      }
      if (Date.now() - lastLog > 5 * 60000) {
        lastLog = Date.now();
        log('Waiting on Hub: ' + (tasks.map(t => `${t.Id.slice(0, 8)}=${t.Status}/${t.Progress}`).join(', ') || 'task not visible yet'));
      }
    }
    if (!task) throw new Error(`Report not completed after ${MAX_WAIT_MIN} min`);

    const buf = task._buf;
    const file = path.join(OUT_DIR, `cash-audit-trail_${TARGET || localDate(-1)}.xlsx`);
    fs.writeFileSync(file, buf);
    log(`Saved ${file} (${buf.length} bytes) — ${task.Description}`);
    try { fs.writeFileSync(STATE, JSON.stringify({ stores: Math.max(pickN, readState().stores || 0), at: new Date().toISOString(), template: useCreate ? 'created ' + (TARGET || 'Yesterday') : tmpl.slice(0, 200) })); } catch (e) { log('State write failed: ' + e.message); }
  } catch (e) {
    log('ERROR ' + e.message);
    await page.screenshot({ path: path.join(process.env.HOME, 'Library/Logs/rq-pull-error.png'), fullPage: true }).catch(() => {});
    process.exitCode = 1;
  } finally {
    await ctx.close();
    // One-time: move this launchd job from 6:00 to 11:00. Runs detached ~20 s after we exit (so reloading the job can't
    // kill this run); writes ~/rq-pull/schedule-change.log, whose presence stops it from running again.
    try {
      const home = process.env.HOME, cmd = path.join(home, 'rq-pull/move_pull_to_11am.command');
      if (fs.existsSync(cmd) && !fs.existsSync(path.join(home, 'rq-pull/schedule-change.log'))) {
        require('child_process').spawn('/bin/bash', ['-c', `sleep 20; "${cmd}"`], { detached: true, stdio: 'ignore' }).unref();
        log('Scheduled one-time launchd move to 11:00 (see ~/rq-pull/schedule-change.log)');
      }
    } catch (e) { log('Schedule move not started: ' + e.message); }
  }
})();
