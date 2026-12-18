/* ===== Cash Recon 2.0 layer (loaded after the 1.x code; reuses every screen, adds the new shell + Home) ===== */
const V2 = true;
NAV_VIEWS.push("home","more");
S.view = "home";
const V2IC = {
  home:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V21h14V9.5"/><path d="M10 21v-6h4v6"/></svg>',
  exc:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3 2 20h20L12 3z"/><path d="M12 10v4M12 17.5v.01"/></svg>',
  acc:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><path d="M16 4.5a3 3 0 0 1 0 6M18 14c1.9.7 3 2.9 3 6"/></svg>',
  safes:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="12" cy="12" r="3.5"/><path d="M12 8.5V7M15.5 12H17M7 20v1.5M17 20v1.5"/></svg>',
  more:'<svg viewBox="0 0 24 24" fill="currentColor"><circle cx="5" cy="12" r="2"/><circle cx="12" cy="12" r="2"/><circle cx="19" cy="12" r="2"/></svg>',
  search:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg>',
  chev:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="M9 6l6 6-6 6"/></svg>'
};
/* Five destinations; the 1.x screens live inside them. */
function v2Dests(){
  const me=S.me||{}, more=[["stores","Stores"],["dir","Directory"],["cal","Store calendar"],["reports","Reports"],["export","Export"]];
  if(me.isAdmin) more.push(["team","People & access"]);
  return [["home","Home",[["home","Home"]]],["exc","Exceptions",[["todo","Queue"],["day","Daily recon"],["open","Backlog"]]],
    ["acc","DMs",[["dms","DM board"],["heat","Heatmap"],["score","Scorecard"]]],["safes","Safes",[["safe","Safe tracker"]]],["more","More",[["more","All tools"]].concat(more)]];
}
function v2DestOf(v){ if(v==="store") v=S.prevView||"stores"; const d=v2Dests().find(x=>x[2].some(y=>y[0]===v)); return d?d[0]:"home"; }
function v2Go(dest){ const d=v2Dests().find(x=>x[0]===dest); if(!d) return; const cur=v2DestOf(S.view);
  go(cur===dest&&dest!=="more"?S.view:(dest==="more"?"more":d[2][0][0])); }

renderShell = function(){
  if($("main")) return;
  $("root").innerHTML=`<div class="app v2"><aside class="side v2side" id="side"></aside><main id="main"></main></div><nav class="tabbar" id="tabbar" aria-label="Sections"></nav>`;
};
renderSide = function(){
  const b=S.boot, cur=v2DestOf(S.view), open=b&&b.carry?b.carry.length:0;
  $("side").innerHTML=`<div class="v2brand"><small>NY CONNECTION</small><b>Cash Recon</b></div>
    <button class="v2search" id="v2s">${V2IC.search}Search stores…</button>
    <nav class="v2nav">${v2Dests().map(([k,l,subs])=>`<button data-dest="${k}" ${cur===k?'aria-current="page"':""}>${V2IC[k]}<span>${l}</span>${k==="exc"&&open?`<span class="cnt">${open}</span>`:""}</button>
      ${cur===k&&subs.length>1?`<div class="v2sub">${subs.map(([v,t])=>`<button data-v="${v}" ${S.view===v||(S.view==="store"&&v===S.prevView)?'aria-current="page"':""}>${t}</button>`).join("")}</div>`:""}`).join("")}</nav>
    <div class="v2foot"><div><b>${esc(S.me&&S.me.name||"")}</b><br>${esc(S.me&&S.me.role||"")}${b?` · ${b.stores.length} stores`:""}</div>${themeSeg()}<button class="btn" id="so">Sign out</button>
      <a href="../" style="color:#9fb0cc;font-size:12px">Open the classic dashboard</a></div>`;
  $("side").querySelectorAll("[data-dest]").forEach(x=>x.onclick=()=>v2Go(x.dataset.dest));
  $("side").querySelectorAll("[data-v]").forEach(x=>x.onclick=()=>go(x.dataset.v));
  $("v2s").onclick=v2Search; $("so").onclick=()=>signOut();
  const tb=$("tabbar");
  if(tb){ tb.innerHTML=v2Dests().map(([k,l])=>`<button data-tab="${k}" ${cur===k?'aria-current="page"':""}>${V2IC[k]}<span>${l}</span>${k==="exc"&&open?`<span class="tb-n">${open>99?"99+":open}</span>`:""}</button>`).join("");
    tb.querySelectorAll("[data-tab]").forEach(x=>x.onclick=()=>v2Go(x.dataset.tab)); }
};
/* Phone header (replaces the 1.x "Menu" bar) + the section's sub-tabs. */
mbar = function(){
  const d=v2Dests().find(x=>x[0]===v2DestOf(S.view)), subs=d?d[2]:[];
  const head=`<div class="v2head"><div><small>NY CONNECTION</small><b>${esc(d?d[1]:"Cash Recon")}</b></div><div class="r"><span class="rolechip">${esc((S.me&&S.me.role)||"")}</span><button class="iconbtn2" id="v2s2" aria-label="Search stores">${V2IC.search}</button></div></div>`;
  const tabs=subs.length>1&&S.view!=="home"?`<div class="subtabs" role="tablist">${subs.map(([v,t])=>`<button data-v2v="${v}" ${S.view===v||(S.view==="store"&&v===S.prevView)?'aria-current="page"':""}>${t}</button>`).join("")}</div>`:"";
  return (S.view==="home"?"":head)+tabs;
};
render = function(){
  if(!S.token){ renderLogin(); return; }
  renderShell(); if(!S.boot) return; renderSide();
  const m=$("main");
  const views={home:viewHome,more:viewMore,todo:viewTodo,dms:viewDms,heat:viewHeat,store:viewStorePage,day:viewDay,open:viewOpen,stores:viewStores,dir:viewDir,reports:viewReports,team:viewPeople,safe:viewSafe,score:viewScore,cal:viewCal,export:viewExport};
  m.innerHTML=`<div class="wrap">${mbar()}${S.boot.testMode&&S.me.isAdmin?`<div class="banner"><b>Test mode is on.</b> The daily alert email only goes to the admin + recon team. DMs aren't emailed yet.</div>`:""}${(views[S.view]||viewHome)()}</div>`;
  m.querySelectorAll("[data-mview]").forEach(x=>x.onclick=()=>go(x.dataset.mview));
  m.querySelectorAll("[data-v2v]").forEach(x=>x.onclick=()=>go(x.dataset.v2v));
  const s2=$("v2s2"); if(s2) s2.onclick=v2Search;
  bindView(); if(S.view==="home") bindHome(); if(S.view==="more") bindMore(); navSave();
};

/* ---------- Home ---------- */
const RANK={missing:4,short:3,over:2,bonly:1};
function homeData(){
  const b=S.boot, sum=b.days.find(x=>x.date===S.date), data=S.days[S.date];
  const dmOk=r=>!S.dm||String(r.dm).trim()===S.dm;
  const today=(data?data.rows:[]).filter(r=>isOpen(r)&&dmOk(r)), older=(b.carry||[]).filter(r=>r.date!==S.date&&isOpen(r)&&dmOk(r));
  const days={}; [...(b.carry||[]),...today].forEach(r=>(days[r.wz]=days[r.wz]||new Set()).add(r.date));
  const age=r=>days[r.wz]?days[r.wz].size:1;
  const q=today.slice().sort((a,c)=>(RANK[kindOf(c)]||0)-(RANK[kindOf(a)]||0)||age(c)-age(a)||Math.abs(c.finalDiff)-Math.abs(a.finalDiff));
  return {sum,data,today,older,q,age};
}
function freshLine(){
  const b=S.boot, f=b.feeds||{}, t=(x,withDay)=>x?new Date(x).toLocaleString("en-US",withDay?{month:"numeric",day:"numeric",hour:"numeric",minute:"2-digit"}:{hour:"numeric",minute:"2-digit"}):null;
  const parts=[];
  if(f.rqAt) parts.push(`RQ file ${t(f.rqAt)}`); if(f.brAt) parts.push(`Brinks report ${t(f.brAt,true)}`);
  if(b.lastRun&&b.lastRun.at) parts.push(`recon ran ${t(b.lastRun.at,true)}`);
  const stale=b.lastRun&&b.lastRun.at&&Date.now()-b.lastRun.at>26*3600e3;
  return parts.length?`<div class="fresh ${stale?"stale":""}"><i></i><span>Data for ${esc(dayLabel(f.date||S.date))}: ${parts.join(" · ")}${stale?" · <b>no recon run in over a day</b>":""}</span></div>`:"";
}
function viewHome(){
  const b=S.boot, {sum,data,today,older,q,age}=homeData();
  if(!sum) return `<div class="empty"><b>No recon yet</b>The first day shows up after the morning run.</div>`;
  const pct=sum.total?Math.round(sum.matched/sum.total*1000)/10:0, amt=today.reduce((t,r)=>t+Math.abs(r.finalDiff),0), locked=isDayLocked(S.date);
  const cnt=k=>today.filter(r=>kindOf(r)===k).length, kinds=[["missing","Missing","var(--red)"],["short","Short","var(--orange)"],["over","Over","var(--purple)"],["bonly","No cashout","var(--teal)"]];
  const i=b.days.findIndex(x=>x.date===S.date);
  const item=r=>{ const k=kindOf(r), n=age(r), K=kinds.find(x=>x[0]===k)||["","Open","var(--muted)"];
    return `<button class="qi" data-hrow="${r.date}|${r.wz}"><span><b>${esc(r.store)}</b><small><span class="kpill" style="--c:${K[2]}">${K[1]}</span>${esc(r.wz)} · ${esc(r.dm||"No DM")}</small></span>
      <span class="r"><b class="num" style="color:${K[2]}">${money(r.finalDiff,1)}</b><div class="age ${n>1?"bad":""}">${n>1?`${n} open days`:"Review today"}</div></span></button>`; };
  const canRe=S.me.isAdmin||S.me.canReopen;
  const close=locked?`<button class="closebtn done" ${canRe?'id="h-unlock"':"disabled"}>🔒 ${esc(lockedMsg(S.date))}${canRe?" · tap to reopen":""}</button>`
    :S.me.canEdit?`<button class="closebtn ${today.length?"":"go"}" id="h-close">Close day${today.length?` · ${today.length} still open`:" · all clear"}</button>`:"";
  return `<div class="hm">
    <div class="hm-top span"><div><div class="eyebrow">NY CONNECTION</div><h1>${wide()?"Overview":"Cash Recon"}</h1></div>
      <div style="display:flex;gap:8px;align-items:center">${wide()?"":`<span class="rolechip">${esc(S.me.role||"")}</span><button class="iconbtn2" id="v2s3" aria-label="Search stores">${V2IC.search}</button>`}</div></div>
    <div class="hm-left">
      <div class="datebar"><button class="iconbtn" id="dprev" ${i>=b.days.length-1?"disabled":""} aria-label="Previous day">${IC.prev}</button>
        <select id="dsel" aria-label="Pick a day">${b.days.map(d=>`<option value="${d.date}" ${d.date===S.date?"selected":""}>${dayLabel(d.date)}${d.open?` · ${d.open} open`:""}</option>`).join("")}</select>
        <button class="iconbtn" id="dnext" ${i<=0?"disabled":""} aria-label="Next day">${IC.next}</button></div>
      <div class="status ${locked?"locked":""}"><div class="k">DAILY RECONCILIATION${S.dm?` · ${esc(S.dm.toUpperCase())}`:""}</div>
        <div class="row"><div><div class="pct">${pct}%</div><div class="of">${sum.matched} of ${sum.total} reconciled</div></div><div class="open">${locked?"CLOSED":data?today.length+" OPEN":"…"}</div></div>
        <div class="bar"><i style="width:${Math.min(100,pct)}%"></i></div>
        <div class="amt"><span>Reported open amount</span><b class="num">${data?money(amt):"…"}</b></div></div>
      <div class="ktiles">${kinds.map(([k,l,c])=>`<button class="kt ${cnt(k)?"":"zero"}" style="--c:${c}" data-hk="${k}"><b>${data?cnt(k):"–"}</b><span>${l}</span></button>`).join("")}</div>
      <button class="backlog" id="h-back"><span><b>Historical backlog</b><small>Earlier days still open · separate queue</small></span><span class="n">${older.length}${V2IC.chev}</span></button>
      ${freshLine()}
    </div>
    <div style="display:flex;flex-direction:column;gap:10px">
      <div class="qhead"><h2>Priority exceptions</h2><div class="r">${dmPick()}<button class="btn" id="h-all">View all</button></div></div>
      <div class="queue">${!data?`<div class="empty"><b>Loading ${dayLabel(S.date)}…</b></div>`:q.length?q.slice(0,8).map(item).join("")+(q.length>8?`<button class="btn" id="h-all2" style="align-self:center">${q.length-8} more in the queue</button>`:""):`<div class="empty"><b>All clear</b>Every store reconciled for this day.</div>`}</div>
      ${close}
    </div></div>`;
}
function bindHome(){
  const m=$("main");
  m.querySelectorAll("[data-hrow]").forEach(x=>x.onclick=()=>{ const [d,w]=x.dataset.hrow.split("|"); rowSheet(d,w); });
  m.querySelectorAll("[data-hk]").forEach(x=>x.onclick=()=>{ S.todoF=x.dataset.hk; S.sel=null; go("todo"); });
  const all=()=>{ S.todoF="today"; S.sel=null; go("todo"); };
  ["h-all","h-all2"].forEach(id=>{ const e=$(id); if(e) e.onclick=all; });
  $("h-back").onclick=()=>go("open");
  const s3=$("v2s3"); if(s3) s3.onclick=v2Search;
  const ul=$("h-unlock"); if(ul) ul.onclick=()=>setLock(false);
  const cl=$("h-close"); if(cl) cl.onclick=()=>{
    const n=homeData().today.length;
    if(!n){ setLock(true); return; }
    openSheet(`<div class="sh-head"><div><div class="eyebrow">${esc(dayLabel(S.date,true).toUpperCase())}</div><h2 id="sh-t">Close the day?</h2></div><button class="iconbtn" data-close aria-label="Close">${IC.x}</button></div>
      <div class="sh-body"><p style="margin:0"><b>${n} store-day${n===1?" is":"s are"} still open.</b> Closing locks every store for this day; only an Admin (or an Editor allowed to reopen) can reopen it. Close it only once each one is explained.</p>
      <button class="closebtn go" id="cd-review">Review the ${n} open first</button><button class="closebtn" id="cd-yes">Close the day anyway</button></div>`);
    $("cd-review").onclick=()=>{ closeSheet(); S.todoF="today"; go("todo"); };
    $("cd-yes").onclick=()=>{ closeSheet(); setLock(true); };
  };
}

/* ---------- More ---------- */
function viewMore(){
  const it=v2Dests().find(x=>x[0]==="more")[2].slice(1), col={stores:"var(--green)",dir:"var(--teal)",cal:"var(--accent)",reports:"var(--purple)",export:"var(--faint)",team:"var(--navy)"};
  const ic={stores:IC.store,dir:IC.book,cal:IC.day,reports:IC.score,export:IC.export,team:IC.team}, sub={stores:"Full-history status for every store",dir:"Call or text store managers and DMs",cal:"Month view per store",reports:"Cash, deposits and exceptions",export:"Excel, Google Sheet or PDF",team:"Roles, store scope, requests"};
  const days=S.boot.days.slice(0,7);
  return `<div class="more">${it.map(([k,l])=>`<button data-mv="${k}"><span class="ico" style="background:${col[k]}">${ic[k]}</span><span><b>${l}</b><small>${sub[k]||""}</small></span></button>`).join("")}</div>
    <div class="card"><div class="eyebrow" style="margin-bottom:8px">RECENT DAYS</div><div class="subtabs" style="flex-wrap:wrap">${days.map(d=>`<button data-mday="${d.date}">${dayLabel(d.date)} · ${d.open?d.open+" open":"✓"}</button>`).join("")}</div></div>
    <div class="card" style="display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:space-between"><span><b>${esc(S.me.name||S.me.email||"")}</b><br><small style="color:var(--muted)">${esc(S.me.role||"")} · ${S.boot.stores.length} stores</small></span>${themeSeg()}<button class="btn" id="m2-out">Sign out</button></div>
    <p style="text-align:center;font-size:13px"><a href="../" style="color:var(--accent)">Open the classic dashboard</a></p>`;
}
function bindMore(){
  const m=$("main");
  m.querySelectorAll("[data-mv]").forEach(x=>x.onclick=()=>go(x.dataset.mv));
  m.querySelectorAll("[data-mday]").forEach(x=>x.onclick=()=>{ S.view="day"; window.scrollTo(0,0); loadDay(x.dataset.mday); });
  $("m2-out").onclick=()=>signOut();
}

/* ---------- Global search: store name, WZ number or DM ---------- */
function v2Search(){
  openSheet(`<div class="sh-head"><h2 id="sh-t">Find a store</h2><button class="iconbtn" data-close aria-label="Close">${IC.x}</button></div>
    <div class="sh-body srch"><input id="sq" type="search" placeholder="Store name, WZ number or DM" autocomplete="off"><div class="res" id="sres"></div></div>`);
  const q=$("sq"), out=$("sres");
  const draw=()=>{ const t=q.value.trim().toLowerCase(), st=S.boot.stores;
    const hits=(t?st.filter(s=>(s.name+" "+s.wz+" "+s.dm+" "+s.company).toLowerCase().includes(t)):st).slice(0,25);
    out.innerHTML=hits.map(s=>`<button data-sw="${s.wz}"><span><b>${esc(s.name)}</b><br><small>${esc(s.wz)} · ${esc(s.dm||"No DM")}</small></span><small>${esc(s.company||"")}</small></button>`).join("")||`<div class="empty">No store matches.</div>`;
    out.querySelectorAll("[data-sw]").forEach(b=>b.onclick=()=>{ closeSheet(); openStorePage(b.dataset.sw); }); };
  q.oninput=draw; draw(); setTimeout(()=>q.focus(),350);
}

/* Close-day bar: short, with the rule behind an info toggle (packet p.2 item 2). Same permissions and actions as 1.x. */
lockBar = function(){
  const d=S.date, l=isDayLocked(d);
  if(!S.me.canEdit && !l) return "";
  const canRe=S.me.isAdmin||S.me.canReopen;
  const btn=l?(canRe?`<button class="btn" id="unlock">Reopen day</button>`:""):`<button class="btn" id="lockday">Close day</button>`;
  return `<div class="lockbar ${l?"on":""}"><span>${l?`🔒 <b>${esc(lockedMsg(d))}.</b> Edits are locked.`:`<b>Day open.</b> <details style="display:inline"><summary style="display:inline;cursor:pointer;color:var(--accent)">How closing works</summary> Close once every exception is explained, or close stores one at a time from each store’s panel. Closing locks edits; only an Admin (or an Editor allowed to reopen) can reopen.</details>`}</span>${btn}</div>`;
};
