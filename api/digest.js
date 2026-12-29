// Digest email.
//  POST {scopes:[...]} (signed-in "Email me") -> sends to the signed-in user's own inbox,
//       limited to the tabs they're allowed (and the scopes they picked).
//  GET (Vercel Cron, daily) -> emails EACH allowed person their own tabs, to their own inbox.
// Sent via the Gmail SMTP relay. No hardcoded recipient.
const nodemailer = require("nodemailer");
const data = require("../data.json");
const { getSession } = require("../lib/session");
const { getUsers } = require("../lib/access");

function color(s) { return s === "EXPIRED" ? "#dc2626" : s === "CRITICAL" ? "#ea580c" : s === "DUE SOON" ? "#ca8a04" : "#0d9488"; }

function buildHtml(scopes) {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const rows = [];
  for (const it of (data.items || [])) {
    if (it.active === false || !it.expires) continue;
    if (!scopes.includes(it.scope)) continue;
    const e = new Date(it.expires); if (isNaN(e)) continue;
    const days = Math.floor((e - today) / 86400000);
    if (days > 90) continue;
    rows.push({ cat: it.category, entity: it.entity, exp: e, days, status: days < 0 ? "EXPIRED" : days <= 30 ? "CRITICAL" : "DUE SOON" });
  }
  rows.sort((a, b) => a.days - b.days);
  const nE = rows.filter(r => r.status === "EXPIRED").length, nC = rows.filter(r => r.status === "CRITICAL").length, nD = rows.filter(r => r.status === "DUE SOON").length;
  const trs = rows.map(r => {
    const c = color(r.status), when = r.days < 0 ? Math.abs(r.days) + "d ago" : "in " + r.days + "d";
    return `<tr><td style='padding:7px 10px;border-bottom:1px solid #eee'><b>${r.cat}</b><br><span style='color:#777;font-size:12px'>${r.entity}</span></td><td style='padding:7px 10px;border-bottom:1px solid #eee'>${r.exp.toDateString()}</td><td style='padding:7px 10px;border-bottom:1px solid #eee;color:${c};font-weight:700'>${when}</td><td style='padding:7px 10px;border-bottom:1px solid #eee'><span style='background:${c};color:#fff;padding:2px 9px;border-radius:20px;font-size:11px;font-weight:700'>${r.status}</span></td></tr>`;
  }).join("");
  const html = `<div style='font-family:Segoe UI,Arial,sans-serif;max-width:760px;margin:auto;color:#0f172a'>
    <div style='background:linear-gradient(135deg,#14b8a6,#0f766e);color:#fff;padding:22px 26px;border-radius:14px 14px 0 0'>
      <div style='font-size:13px;letter-spacing:2px;opacity:.85'>SENTINEL · COMPLIANCE DIGEST</div>
      <div style='font-size:22px;font-weight:800;margin-top:4px'>${today.toDateString()}</div></div>
    <div style='border:1px solid #e6ebf1;border-top:none;border-radius:0 0 14px 14px;padding:22px 26px'>
      <p style='font-size:15px'><b style='color:#dc2626'>${nE} expired</b> &middot; <b style='color:#ea580c'>${nC} critical</b> &middot; <b style='color:#ca8a04'>${nD} due soon</b> <span style='color:#94a3b8'>(${scopes.join(", ")})</span></p>
      ${rows.length ? `<table style='border-collapse:collapse;width:100%;font-size:14px'><thead><tr style='text-align:left;color:#475569;font-size:12px;text-transform:uppercase'><th style='padding:7px 10px'>Item</th><th style='padding:7px 10px'>Expires</th><th style='padding:7px 10px'>Countdown</th><th style='padding:7px 10px'>Status</th></tr></thead><tbody>${trs}</tbody></table>` : "<p style='color:#059669;font-weight:700'>All clear — nothing expiring within 90 days.</p>"}
      <p style='color:#94a3b8;font-size:12px;margin-top:22px'>Sentinel compliance digest.</p></div></div>`;
  return { html, subject: `Sentinel digest — ${nE} expired, ${nC} critical, ${nD} due` };
}


const TG_SECTIONS={provider:'Providers',staff:'Staff',facility:'Facilities',other:'Operational Readiness'};
const TG_LEVELS={expired:'🔴 Expired',urgent:'🚨 Urgent',critical:'🟠 Critical',due:'🟡 Upcoming'};
const tgDay=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'America/Chicago'}).format(new Date());
function tgMessage(rows,day,test){
  const clean=s=>String(s||'').replace(/[\r\n\t]+/g,' ').slice(0,42).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  const root='https://sentinel-compliance-kappa.vercel.app/';
  const levels=Object.keys(TG_LEVELS);
  const icons={expired:'🔴',urgent:'🚨',critical:'🟠',due:'🟡'};
  const stamp=days=>{
    const d=new Date(day+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+days);
    return d.toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric',timeZone:'UTC'});
  };
  const total=k=>rows.filter(r=>r.key===k).length;
  const lines=['<b>Sentinel'+(test?'  ·  TEST':'')+'  |  '+stamp(0)+'</b>',
    '<b>'+rows.length+' tracked alerts</b>', '',
    '🔴 <b>'+total('expired')+'</b> Expired / past due     🚨 <b>'+total('urgent')+'</b> Urgent',
    '🟠 <b>'+total('critical')+'</b> Critical     🟡 <b>'+total('due')+'</b> Upcoming',
    '', '<i>One example per status. Tap a count for the full list.</i>'];
  for(const [scope,title] of Object.entries(TG_SECTIONS)){
    const items=rows.filter(r=>r.scope===scope),counts=[],examples=[];
    lines.push('','<b>'+title.toUpperCase()+'  ·  '+items.length+'</b>');
    for(const key of levels){
      const matches=items.filter(i=>i.key===key).sort((a,b)=>key==='expired'?b.days-a.days:a.days-b.days);
      const n=matches.length;
      counts.push(icons[key]+' '+(n?'<a href="'+root+'?alerts='+scope+'&amp;severity='+key+'"><b>'+n+'</b></a>':'0'));
      if(!n)continue;
      const first=matches.find(i=>!/^notes?$/i.test(i.category))||matches[0];
      const due=scope==='other'||/query|review|inspection|meeting|training due/i.test(first.category);
      const when=due?'Due':key==='expired'?'Expired':'Expires';
      examples.push(icons[key]+' <b>'+clean(first.entity)+'</b> · '+when+' '+stamp(first.days)+'\n    '+clean(first.category));
    }
    lines.push(counts.join('     '));
    if(examples.length)lines.push('<blockquote>'+examples.join('\n')+'</blockquote>');
  }
  lines.push('','<a href="'+root+'">Open Sentinel ↗</a>');
  return lines.join('\n');
}
async function telegram(req,action){
  const fail=message=>({ok:false,message});
  const daily=process.env.TELEGRAM_DAILY_ENABLED==='true';
  if(action==='daily'&&!daily)return {ok:true,skipped:true};
  if(action!=='daily'&&!getSession(req)?.admin)return fail('Admin only');
  const {token,chat}=JSON.parse(process.env.SENTINEL_TELEGRAM||'{}');
  if(!token||!/^-[0-9]+$/.test(chat))return fail('Group connection unavailable.');
  const graph=require('../lib/graph');
  const auth=await graph.accessToken();
  const file=n=>graph.drivePath('_Sentinel/'+n+'.json');
  const read=n=>graph.readJsonAt(auth,file(n));
  const store=(n,x)=>graph.writeJsonAt(auth,file(n),x);
  const api=async(method,body)=>{
    const r=await fetch('https://api.telegram.org/bot'+token+'/'+method,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body),signal:AbortSignal.timeout(12000)});
    const data=await r.json();if(!r.ok)throw Error('Telegram request failed');if(!data.ok)throw Error('Telegram unavailable');return data.result;
  };
  const [bot,target,size]=await Promise.all([api('getMe',{}),api('getChat',{chat_id:chat}),api('getChatMemberCount',{chat_id:chat})]);
  if(bot.username!=='WCGTXSentinelBot'||String(target.id)!==chat||target.username||!['group','supergroup'].includes(target.type)||target.title!=='Sentinel | Compliance Alerts'||size!==2)return fail('Verify the private Sentinel group and membership.');
  if(!['setup','daily','test'].includes(action))return fail('Unknown action');
  const path='telegram_group_delivery',day=tgDay();
  if(action==='daily'&&(await read(path))?.sent===day)return {ok:true,skipped:true};
  let stage='SharePoint';
  try{
  const [roster,overlay,detected,uploads,supp]=await Promise.all([require('../lib/delta').applyRosterDelta(data.items||[]),read('app_state'),read('auto_detected'),read('uploads'),read('supplemental_detected')]);
  if(roster.deltaSuppressed||!supp||!roster.length||!Object.keys(supp).length) return fail('Incomplete data. Summary withheld.');
  stage='Evidence';
  const attachments={...detected};const evidence=require('../lib/evidence');
  for(const [id,value] of Object.entries(uploads||{}))attachments[id]=evidence.choose(attachments[id],value);
  if(!Object.keys(TG_SECTIONS).every(s=>roster.some(i=>i.scope===s)))return fail('One or more sections did not load.');
  stage='Dashboard';
  const rows=require('../app.js')(roster,overlay,attachments,Object.values(supp),day);
  stage='Summary';
  const text=tgMessage(rows,day,action!=='daily');
  if(action==='setup')return {ok:true,connected:true,daily};
  stage='Telegram send';
  await api('sendMessage',{chat_id:chat,text,parse_mode:'HTML',protect_content:true,link_preview_options:{is_disabled:true}});
  if(action==='daily')await store(path,{sent:day});
  return {ok:true,sent:true};
  }catch(err){
    const line=String(err.stack||'').match(/(?:app|digest|graph|delta|evidence)\.js:\d+:\d+/)?.[0]||'';
    const kind=['ReferenceError','TypeError','RangeError','TimeoutError'].includes(err.name)?err.name:'Error';
    return fail(stage+' · '+kind+' '+line);
  }
}
module.exports = async (req, res) => {
  if(req.method==='POST'&&req.query?.telegram){
    res.setHeader('Cache-Control','no-store');
    const action=req.query.telegram;
    if(req.headers['x-sentinel-action']!=='telegram'||!['setup','test'].includes(action)||!getSession(req)?.admin)return res.status(403).json({ok:false,message:'Admin only'});
    try{return res.status(200).json(await telegram(req,action))}catch(_){return res.status(503).json({ok:false,message:'Telegram is unavailable. Check the bot token and data connection.'})}
  }
  if (req.method === "OPTIONS") { res.status(204).end(); return; }
  // The GET path (the scheduled refresh) had NO authentication, so any anonymous caller could
  // trigger privileged Graph/Excel reads and rewrite the cached roster on demand. GET is now
  // cron-only (CRON_SECRET bearer) or admin; POST still requires a session, checked below.
  if (req.method !== "POST") {
    const { getSession: gs, isCronRequest } = require("../lib/session");
    const sess = gs(req);
    if (!isCronRequest(req) && !(sess && sess.admin)) { res.status(401).json({ ok: false, message: "cron or admin only" }); return; }
  }
  const user = process.env.GMAIL_USER, pass = process.env.GMAIL_APP_PASSWORD;
  // Mail credentials are only needed for the POST ("Email me") path. The GET path no longer sends
  // any mail — it just refreshes the roster cache — so missing Gmail config must not abort it.
  if (req.method === "POST" && (!user || !pass)) { res.status(200).json({ ok: false, message: "Set GMAIL_USER and GMAIL_APP_PASSWORD in Vercel env vars." }); return; }
  const send = (to, scopes) => {
    if (!user || !pass) throw new Error("mail not configured");
    const tx = nodemailer.createTransport({ service: "gmail", auth: { user, pass } });
    const { html, subject } = buildHtml(scopes);
    return tx.sendMail({ from: user, to, subject, html });
  };

  try {
    if (req.method === "POST") {
      const s = getSession(req);
      if (!s) { res.status(401).json({ ok: false, message: "sign-in required" }); return; }
      const allowed = (s.tabs && s.tabs.length) ? s.tabs : ["provider", "staff", "facility", "other"];
      let raw = ""; await new Promise(r => { req.on("data", c => raw += c); req.on("end", r); });
      let scopes = allowed;
      try { const b = JSON.parse(raw || "{}"); if (Array.isArray(b.scopes) && b.scopes.length) scopes = b.scopes.filter(x => allowed.includes(x)); } catch (e) {}
      if (!scopes.length) scopes = allowed;
      await send(s.email, scopes);
      res.status(200).json({ ok: true, to: s.email, scopes });
      return;
    }
    // GET = scheduled cron: email each allowed person their own tabs
    // Also: regenerate the roster delta so the dashboard picks up Excel changes within ~24h.
    // Uses the SHARED regen in lib/regen.js — this used to be a private copy of that logic and it
    // kept the old fixed-column roster reader after the header-detection fix, silently corrupting
    // the dashboard nightly. One implementation only.
    let regenInfo = null;
    try {
      const { accessToken } = require("../lib/graph");
      const { regenerateRoster } = require("../lib/regen");
      regenInfo = await regenerateRoster(await accessToken());
    } catch (e) { regenInfo = { error: String(e.message || e).slice(0, 200) }; }
    // Facility document autosync. The facility documents this board reads are a copy of a
    // folder someone else maintains, so without this they drift — the COLA accreditation on
    // the wall was two years newer than the one the board was showing. Runs here rather than on
    // its own cron because Vercel cron paths can't carry a query string, and the Hobby plan is
    // already at its 12-function ceiling. Silent no-op until a source folder has been saved.
    let facSync = null;
    try {
      const { syncSavedFacilities } = require("../lib/facsync");
      facSync = await syncSavedFacilities();
    } catch (e) { facSync = { error: String(e.message || e).slice(0, 200) }; }
    // Automatic digest emails are DISABLED. The 15-day email cadence is handled by the user's
    // own scheduled routine, not the app — so the daily cron now ONLY refreshes roster/staff
    // data silently and never emails anyone (previously it emailed every allowed user daily,
    // and twice over because the cron runs on both the delta and kappa deployments).
    let delivery={skipped:true};
    if(req.method==='GET'&&require('../lib/session').isCronRequest(req)&&process.env.SENTINEL_TELEGRAM&&process.env.TELEGRAM_DAILY_ENABLED==='true'){
      try{delivery=regenInfo?.error||facSync?.error?{ok:false,message:'Source sync failed'}:await telegram(req,'daily')}catch(_){delivery={ok:false,message:'Telegram delivery failed'}}
      if(!delivery.ok)console.warn('Sentinel daily Telegram digest withheld or failed');
    }
    res.status(200).json({ ok: true, sent: 0, emailsDisabled: true, regen: regenInfo, facilityDocs: facSync, telegram:delivery });
  } catch (e) { res.status(200).json({ ok: false, message: String(e.message || e) }); }
};
