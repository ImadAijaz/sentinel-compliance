/* ============================================================================
   SENTINEL — Compliance Command Center  (app logic)
   Pure vanilla JS. No build step, no server. Works by double-click (file://).
   ========================================================================== */
(function (window) {
  "use strict";

  // ---------- tiny DOM helpers ----------
  const $ = (s, r = document) => r.querySelector(s);
  const el = (t, c, h) => { const e = document.createElement(t); if (c) e.className = c; if (h != null) e.innerHTML = h; return e; };
  const esc = s => String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const hash = s => window.sha256(String(s));

  // ---------- constants ----------
  const OVERLAY_KEY = "sentinel_overlay_v1";
  const CFG_KEY = "sentinel_config_v1";
  const PREF_KEY = "sentinel_prefs_v1";
  const SESS_KEY = "sentinel_unlocked";
  const DAY = 86400000;

  const ICONS = {
    "license": '<path d="M4 4h16v16H4z"/><path d="M8 9h8M8 13h5"/>',
    "dea": '<path d="M12 2l8 4v6c0 5-3.5 8-8 10-4.5-2-8-5-8-10V6z"/>',
    "cert": '<circle cx="12" cy="9" r="5"/><path d="M9 13l-1 8 4-2 4 2-1-8"/>',
    "cme": '<path d="M3 7l9-4 9 4-9 4z"/><path d="M21 10v5M7 12v4c0 1.5 2.5 3 5 3s5-1.5 5-3v-4"/>',
    "vax": '<path d="M14 4l6 6M16 6l-9 9-3 5 5-3 9-9M9 11l4 4"/>',
    "check": '<path d="M20 6L9 17l-5-5"/>',
    "doc": '<path d="M6 2h9l5 5v15H6z"/><path d="M14 2v6h6"/>',
    "shield": '<path d="M12 2l8 4v6c0 5-3.5 8-8 10-4.5-2-8-5-8-10V6z"/>',
    "fire": '<path d="M12 2s5 5 5 10a5 5 0 01-10 0c0-2 1-3 1-3s3 1 4-7z"/>',
    "meeting": '<circle cx="9" cy="8" r="3"/><circle cx="17" cy="9" r="2.5"/><path d="M3 20c0-3 3-5 6-5s6 2 6 5M15 20c0-2 1-3.5 3-3.5"/>',
    "building": '<path d="M5 21V5l7-3 7 3v16M9 9h.01M15 9h.01M9 13h.01M15 13h.01M9 17h6"/>',
    "id": '<rect x="3" y="5" width="18" height="14" rx="2"/><circle cx="9" cy="11" r="2"/><path d="M14 10h4M14 14H7"/>'
  };
  function iconFor(it) {
    const c = (it.category || "").toLowerCase();
    if (c.includes("dea")) return "dea";
    if (c.includes("license")) return "license";
    if (c.includes("board")) return "shield";
    if (/acls|atls|pals|bls/.test(c)) return "cert";
    if (c.includes("cme")) return "cme";
    if (/flu|tb|vaccin/.test(c)) return "vax";
    if (/oig|npdb|verif|sam/.test(c)) return "check";
    if (c.includes("inspection") || c.includes("fire") || c.includes("generator")) return "fire";
    if (c.includes("meeting")) return "meeting";
    if (c.includes("clia") || c.includes("cola") || c.includes("pharmac") || c.includes("x-ray") || c.includes("occupancy") || c.includes("npi") || c.includes("ein")) return "building";
    if (c.includes("malpractice") || c.includes("coi")) return "shield";
    return "doc";
  }

  // ---------- state ----------
  let CFG = null;                  // resolved auth config (file or localStorage)
  let CURRENT_USER = null;         // {label, role, tabs[], readonly}
  let READONLY = false;            // true for viewer role or ?readonly=1 share link
  const USERS_KEY = "sentinel_users_v1";
  function allUsers() { let fromCfg = (CFG && CFG.users) || [], fromLs = []; try { fromLs = JSON.parse(localStorage.getItem(USERS_KEY) || "[]"); } catch (e) {} return fromCfg.concat(fromLs); }
  function resolveUser(id, pw) {
    if (hash(id) === CFG.loginIdHash && hash(pw) === CFG.loginPwHash) return { label: "Administrator", role: "admin", tabs: ["provider", "staff", "facility", "other"], readonly: false };
    const u = allUsers().find(u => u.idHash === hash(id) && u.pwHash === hash(pw));
    if (u) return { label: u.label || id, role: "staff", tabs: (u.tabs && u.tabs.length) ? u.tabs : ["provider", "staff", "facility", "other"], readonly: !!u.readonly };
    return null;
  }
  let DATA = [];                   // merged item list
  let OVERLAY = loadJSON(OVERLAY_KEY, { edits: {}, added: [], deleted: [], logs: {}, watch: [], audit: [], leads: {}, tasks: {}, snapshots: {}, verified: {}, profiles: {} });
  ["watch", "audit"].forEach(k => { if (!OVERLAY[k]) OVERLAY[k] = []; });
  ["leads", "tasks", "snapshots", "logs", "edits", "verified"].forEach(k => { if (!OVERLAY[k]) OVERLAY[k] = {}; });
  let PREFS = loadJSON(PREF_KEY, { theme: "light" });
  let UNLOCKED = loadSession();
  const state = { tab: "provider", view: "list", search: "", status: "", category: "", facility: "all", sort: "name", showInactive: false, openGroups: {}, quickView: "", selectMode: false, selection: new Set() };
  function nowStamp() { return new Date().toISOString().slice(0, 16).replace("T", " "); }
  function logAudit(action, it, detail) { OVERLAY.audit.unshift({ action: action, id: it.id, entity: it.entity, category: it.category, detail: detail || "", at: nowStamp() }); if (OVERLAY.audit.length > 500) OVERLAY.audit.length = 500; saveOverlay(); }
  function isWatched(id) { return OVERLAY.watch.indexOf(id) >= 0; }
  function toggleWatch(id) { const i = OVERLAY.watch.indexOf(id); if (i >= 0) OVERLAY.watch.splice(i, 1); else OVERLAY.watch.push(id); saveOverlay(); }

  // ---------- Cloud — active when signed in via Microsoft (overlay stored in OneDrive, no Supabase) ----------
  const CLOUD = !!window.SENTINEL_AUTH;
  let _syncT = null;
  function cloudSyncOverlay() { if (!CLOUD) return; clearTimeout(_syncT); _syncT = setTimeout(() => { try { fetch("/api/state", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(OVERLAY) }).catch(() => {}); } catch (e) {} }, 800); }

  function loadJSON(k, d) { try { return Object.assign({}, d, JSON.parse(localStorage.getItem(k) || "{}")); } catch (e) { return d; } }
  function saveOverlay() { localStorage.setItem(OVERLAY_KEY, JSON.stringify(OVERLAY)); cloudSyncOverlay(); }
  function savePrefs() { localStorage.setItem(PREF_KEY, JSON.stringify(PREFS)); }
  // Tab unlocks are kept IN MEMORY ONLY — every page load / refresh re-locks all
  // tabs so the access code is required each time the app is opened.
  function loadSession() { return new Set(); }
  function saveSession() { /* intentionally not persisted */ }

  // ---------- date / status engine ----------
  function today() { const d = typeof document==='undefined'&&window.alertDay?new Date(window.alertDay+'T12:00:00'):new Date(); d.setHours(0, 0, 0, 0); return d; }
  function parseD(s) {
    if (!s) return null;
    const p = String(s).split("-");
    // Only treat as ISO YYYY-MM-DD when the parts plausibly are year/month/day; otherwise fall
    // back to Date() parsing. Prevents "18-09-2026" being silently mis-parsed as year=18 day=2026.
    if (p.length === 3 && +p[0] >= 1900 && +p[1] >= 1 && +p[1] <= 12 && +p[2] >= 1 && +p[2] <= 31) {
      return new Date(+p[0], +p[1] - 1, +p[2]);
    }
    const d = new Date(s); return isNaN(d) ? null : d;
  }
  function fmtD(s) { const d = parseD(s); if (!d) return "—"; return d.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" }); }
  function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }

  function computeStatus(it) {
    const exp = parseD(it.expires);
    if (exp && it.supplemental && !it._edited && it.scope!=='facility' && it.scope!=='other' && !it.recurring && !it.cadenceMonths && !it.recurringFromDocument && !/\b(exp|expires|expiry|expiration|valid through)\b/i.test(proofName(it).replace(/[_-]/g,' '))) return {key:'pending',label:'Verify date',days:null};
    if (!exp) {
      if (it.permanent) return { key: "permanent", label: "Permanent", days: null };
      if (it.pending) return { key: "pending", label: "Action needed", days: null };
      if (it.recurring) return { key: "recurring", label: "Recurring", days: null };
      return { key: "pending", label: "No date", days: null };
    }
    const days = Math.round((exp - today()) / DAY);
    let key, label;
    if (days < 0) { key = "expired"; label = it.scope === "other" ? "Past due" : "Expired"; }
    else if (days < 45) { key = "urgent"; label = "Urgent"; }
    else if (days <= 90) { key = "critical"; label = "Critical"; }
    else if (days <= 120) { key = "due"; label = "Upcoming"; }
    else { key = "good"; label = "Good"; }
    const lead = (OVERLAY.leads && OVERLAY.leads[it.category] != null) ? OVERLAY.leads[it.category] : (it.renewalLeadDays || 60);
    const startBy = addDays(exp, -lead);
    return { key, label, days, startBy, expDate: exp };
  }
  function countdownText(st) {
    if (st.days == null) return "";
    if (st.days < 0) return Math.abs(st.days) + "d ago";
    if (st.days === 0) return "today";
    return "in " + st.days + "d";
  }

  // Live-detected supplemental records from /api/uploads-map (new files in SharePoint that
  // aren't yet in the baked data.json — surfaced without a regenerate).
  let LIVE_SUPP = [];
  // Last known document map from /api/uploads-map, kept so it can be re-applied after any
  // rebuild of DATA (see attachUploads / buildData).
  let ATTACHMENTS = null;
  // Apply the known documents onto the current DATA items. Safe to call repeatedly.
  function attachUploads() {
    if (!ATTACHMENTS) return;
    DATA.forEach(it => {
      const v = ATTACHMENTS[it.id]; if (!v) return;
      const url = (typeof v === "string") ? v : v.url; if (!url) return;
      let candidate=v;
      if (typeof v==='object' && v.date && !v.recurring) {
        const clean=String(v.name||url.split('/').pop()).replace(/[_-]/g,' ');
        const event=/\b(signed|issued|verified|inspection|attestation|survey|minutes|meeting|agenda|service|completed|received|effective|email)\b/i.test(clean);
        const explicit=/\b(exp|expires|expiration|expiry|valid through)\b/i.test(clean);
        const valid=/^\d{4}-\d{2}-\d{2}$/.test(v.date) && !isNaN(Date.parse(v.date)) && new Date(v.date).toISOString().slice(0,10)===v.date;
        if (!valid || (event && !explicit) || (it.expires && !explicit)) candidate={...v,date:null};
      }
      Object.assign(it, window.SentinelEvidence.apply(it, candidate, !!OVERLAY.edits[it.id]));
      if (typeof v === "object" && v.recordDate) {
        if (v.recurring) {
          const effectiveDue = (v.date && (!it.expires || v.date > it.expires)) ? v.date : it.expires;
          it.notes = "Latest evidence: " + v.recordDate +
            (effectiveDue ? "; next due: " + effectiveDue : "; cadence not configured") +
            (v.cadenceNote ? ". " + v.cadenceNote + "." : "");
        }
      }
    });
  }

  // ---------- data assembly ----------
  // The scanner provides evidence. Only tracked obligations belong in renewal totals.
  let referenceFiles = [];
  // Roster and scanned documents use the same gate in the dashboard and server digest.
  // Reviewed roster + folder equivalences. First entry is the preferred spelling.
  // Scope-qualified tokens avoid embedding names in the bundle. No fuzzy matching.
  function profileToken(scope,name){let a=2166136261,b=5381;for(const c of scope+'|'+String(name).trim().replace(/\s+/g,' ')){a=Math.imul(a^c.charCodeAt(0),16777619);b=Math.imul(b,33)^c.charCodeAt(0)}return (a>>>0).toString(36)+'-'+(b>>>0).toString(36)}
  const reviewedProfiles = [
    ["2rhm5u-shxt66","7kxg6l-17t9co5"],
    ["14t25gq-9hgs0i","2w2yrp-49f53t"],
    ["11kqly7-musd2l","siijn2-13zpl1i"],
    ["xjkujf-1d6her3","15tigaa-1ylnef8"],
    ["1dzks9q-13xgwl2","a7ldch-1e5ohh9"],
    ["vwv3qd-1ci6wpr","1s2lho4-18gz31w"],
    ["1tpqngg-1xe57sq","h5xuaz-vqolo1"],
    ["5qdo-m9co4w","s1sfbz-117iu4b"],
    ["uoywnk-13ygp5g","7hey3f-1hr1gtb"],
    ["emmln4-t96wsc","1yuszq3-1sapr5j","1wyht5h-1pxcat7"],
    ["1xs4mpu-1taj9ie","1929gyl-1ra3tyl","1p1r5er-sd8vfl"],
    ["9kwq1y-bju6ue","4b7dg8-181da98"],
    ["18wmspw-12lt9a","1en8zz6-15cqz4k"],
    ["k5356v-t3m54t","am5kxh-vjs4p5"],
    ["1ieno2t-fq06qh","1shnkif-1r1nzz3"],
    ["bo3ek-q1mynw","49gh9v-1ahvnoh"],
    ["132nhl1-18rk749","1d4hocw-36gc3w"],
    ["1ubj7ck-zlwr78","hxmdxg-75twgq"],
    ["1e1sij9-an76m5","1ngnauo-dqy6jm"],
    ["4ihefs-m4ztu8","rt3dc9-roq2nj"],
    ["1888ns3-1cs6if7","o5mq97-x73ifh"],
    ["12qa2d3-u0bec7","pwx8ls-1vj6lg6"],
    ["wx549q-ttzcc8","mo19rr-xocbst"]
  ];
  let profileNames=new Map();
  function reviewedNames(rows){
    const found=new Map(),names=new Map();
    for(const i of rows){
      if(i.scope!=='provider'&&i.scope!=='staff')continue;
      const label=cardName(i), key=profileToken(i.scope,label);
      found.set(key,label);
    }
    for(const [primary,...aliases] of reviewedProfiles){
      if(!found.has(primary))continue;
      for(const key of aliases)if(found.has(key))names.set(key,found.get(primary));
    }
    return names;
  }
  let peopleReview=[];
  function personIssue(i){
    if(i.scope!=='staff'&&i.scope!=='provider')return '';
    const raw=String(i.entity||'').normalize('NFKC').trim();
    const name=raw.replace(/[_\s.-]+/g,' ').trim();
    if(!name||/[?]/.test(raw))return 'Confirm identity';
    if(/^(?:z{1,3}[._ -]|credentiali?ng on hold$|hiring\s*\/\s*in progress|vacant$|unassigned$|tbd$|unknown$)/i.test(raw))return 'Folder or placeholder';
    if(/^(?:careers?|certificates?|certifications?|cmes?|education|licenses?|licences?|misc(?:ellaneous)?|sanction checks?|tsca|forms?|front desk|staff|documents?|files?|archive[s]?|marketing|invoices?|discipline notes|credentials?|training|onboarding|payroll|human resources|personnel files|new hires?|reports?|templates?|policies|applications?|compliance|health|hr|staff records|background checks?)$/i.test(name))return 'Folder or placeholder';
    if(/\b(?:forms|invoices|templates|certificates|certifications|licenses|reports|sanction checks|discipline notes|staff documents|staff files|checklists|training materials|personnel files|policies|timesheets|meeting minutes)\s*$/i.test(name))return 'Folder or placeholder';
    if(i.supplemental && (/[0-9@/\\]/.test(raw)||name.split(/\s+/).filter(t=>/\p{L}/u.test(t)).length<2))return 'Confirm identity';
    return '';
  }
  function showPeopleReview(rows){
    const groups=new Map();
    for(const {item,reason} of rows){
      const label=String(item.entity||'Unnamed');
      if(!groups.has(label))groups.set(label,{reason,files:[]});
      groups.get(label).files.push(item);
    }
    let html='<p class="item-sub">Excluded from people, counts and Telegram alerts. Check the source folder before assigning files to a person.</p>';
    for(const [label,{reason,files}] of [...groups].sort(([a],[b])=>a.localeCompare(b))){
      html+='<details style="padding:10px 0;border-bottom:1px solid var(--hair)"><summary style="cursor:pointer"><b>'+esc(label)+'</b> · '+files.length+' · '+esc(reason)+'</summary>';
      for(const item of files){
        const url=fileViewerUrl(item),title=esc(proofName(item)||item.category||'Unlinked record');
        html+='<div style="padding:6px 0;overflow-wrap:anywhere">'+esc(item.staffFacility||item.facility||'')+' · '+(url?'<a target="_blank" rel="noopener noreferrer" href="'+esc(url)+'">'+title+' ↗</a>':title)+'</div>';
      }
      html+='</details>';
    }
    openModal('Unassigned records · '+rows.length,html);
  }
  const staffDisplay = new Map();
  function staffSpelling(i){return String(i.entity||'').replace(/,?\s+DON\s*$/i,' DON').replace(/\s+/g,' ').trim()}
  function staffAlias(i){return JSON.stringify([i.staffFacility||i.facility||'',staffSpelling(i).toLowerCase()])}
  let supportingIndexLoaded = false;
  let indexNotice='Loading SharePoint documents… Counts are provisional.';
  function proofName(i) {
    const raw = String(i.fileLink || '').split('?')[0].split('/').pop();
    try { return decodeURIComponent(raw) || i.uploadName || i.category || ''; } catch (_) { return raw; }
  }
  function referenceGroup(i) {
    const n = (i.category + ' ' + proofName(i)).replace(/[_-]/g,' ');
    if (/\b(email|e mail|correspondence)\b/i.test(n)) return 'Correspondence';
    if (/state survey|plan of correction/i.test(n)) return 'State survey history';
    if (i.scope==='provider' || i.scope==='staff') {
      if (/exclusion|background|bg check|oig|npdb|sam check/i.test(n)) return 'Screening and background checks';
      if (/application|resume|\bcv\b|onboarding|employment/i.test(n)) return 'Applications and onboarding';
      if (/license|verification|certificate|registration|\bdea\b|\bnpi\b/i.test(n)) return 'Licenses and verifications';
      if (/training|acls|pals|bls|bbp|pathogen|competenc|education/i.test(n)) return 'Training and competencies';
      if (/health|vaccin|tb test|flu shot|immun/i.test(n)) return 'Health records';
      if (/insurance|malpractice|\bcoi\b/i.test(n)) return 'Insurance';
    }
    if (/\b(govern|governing|board meeting)\b/i.test(n)) return 'Governing board';
    if (/\b(qapi|qi|quality improvement)\b/i.test(n)) return 'QAPI meetings';
    if (/\b(data|numbers|scorecard|statistics)\b/i.test(n)) return 'Monthly data';
    if (/\b(quality assurance|sysmex|lab|clia|cola|calibration|api)\b/i.test(n)) return 'Laboratory reports';
    if (/\b(pharm\w*|tsbp|attestation|medication)\b/i.test(n)) return 'Pharmacy records';
    if (/\b(fire\w*|alarm|inspection|sprinkler|backflow)\b/i.test(n)) return 'Inspections and safety';
    if (/\b(agreement|contract|agrmnt|addendum)\b/i.test(n)) return 'Agreements';
    if (/\b(meeting|mtg|minutes|agenda)\b/i.test(n)) return 'Staff meetings';
    if (/\b(license|verification|permit|certificate|registration|dmv|lic)\b/i.test(n)) return 'Credential history';
    if (/\b(staff|provider|roster|leadership)\b/i.test(n)) return 'People and rosters';
    return 'Other supporting files';
  }
  function organizeRecords(rows) {
    const active = [], seen = new Map(), refs = new Map();
    staffDisplay.clear();
    for(const i of rows)if(i.scope==='staff' && (!i.supplemental || !staffDisplay.has(staffAlias(i)))) staffDisplay.set(staffAlias(i),staffSpelling(i));
    const owner = i => JSON.stringify([i.scope,i.entityKey,cardName(i),i.staffFacility,i.facility,i.active!==false]);
    const baseOwners = new Set(rows.filter(i=>!i.supplemental && !/^Supplemental document/i.test(i.notes||'')).map(owner));
    for (const i of rows) {
      const site = [i.scope,i.entityKey,cardName(i),i.staffFacility,i.facility,i.active].join('|');
      const name = proofName(i), cat = i.category || '';
      const supplemental = i.supplemental || /^(Supplemental document|Dated record |Record document |Superseded copy)/i.test(i.notes || '');
      const person = i.scope==='staff' || i.scope==='provider';
      const support = (supplemental && !i._edited && !i.recurring && !i.cadenceMonths && !i.recurringFromDocument &&
        (i.scope==='facility' || (person && baseOwners.has(owner(i)) && !i.expires) ||
          (!i.expires && !person && /^(Correspondence|Monthly data|QAPI meetings|Staff meetings|Governing board)$/.test(referenceGroup(i))))) ||
        (i.scope==='facility' && /state.survey/i.test(name) && !i.expires && /historical state survey/i.test(i.notes || ''));
      if(i.scope==='facility' && i.isFile && !i.fileLink) i.isFile=false;
      if (support) {
        const key = site + '|' + (i.fileLink ? name.toLowerCase() : i.id);
        if (!refs.has(key)) refs.set(key, {item:i, files:new Map()});
        refs.get(key).files.set(i.fileLink || i.id,i);
        continue;
      }
      const urlKey=String(i.fileLink||'').replace(/[?&]web=1$/i,'').trim();
      const id = JSON.stringify([site,i.role,cat.trim().toLowerCase(),i.number,i.authority,i.expires,i.issued,urlKey,i.pending,i.permanent,i.recurring,i.cadenceMonths]);
      if (urlKey && i.isFile && seen.has(id)) {
        const prev=seen.get(id);
        if(i.notes && prev.notes!==i.notes)prev.notes=[prev.notes,i.notes].filter(Boolean).join('\n');
        continue;
      }
      seen.set(id,i); active.push(i);
    }
    for(const i of active) {
      if(i.scope!=='facility') continue;
      if(i.category==='Consultant Pharmacist Agreement' && !/agreement|agrmnt/i.test(proofName(i))) {
        const matches=[...refs.values()].filter(r=>r.item.entity===i.entity && r.item.scope===i.scope && /consult.pharm.*agreement.*dembny/i.test(proofName(r.item)));
        if(matches.length===1 && /dembny/i.test(i.notes||'')) {
          i.fileLink=matches[0].item.fileLink; i.uploadName=proofName(i); i.isFile=!!i.fileLink;
        } else {i.fileLink='';i.isFile=false;}
      }
    }
    // Exclude the very same proof already represented by an obligation for this owner.
    const linked = new Set(active.filter(i=>i.isFile && i.fileLink).map(i=>owner(i)+'|'+i.fileLink));
    // A reviewed permit has a real expiry. Represent its copies once per site.
    for(const r of refs.values()) {
      const i=r.item;
      if(i.scope==='facility' && i.entity==='Castle Hills ER' && /city of carrollton alarm permit.01.18.2027/i.test(proofName(i)) && !active.some(x=>x.scope===i.scope && x.entity===i.entity && /alarm permit/i.test(x.category))) {
        active.push({...i,category:'City of Carrollton Alarm Permit',expires:'2027-01-18',permanent:false,pending:false,datedRecord:false,phaseIdx:0});
        r.files.clear();
      }
    }
    referenceFiles = [...refs.values()].filter(r=>{
      for(const [k,f] of r.files) if(linked.has(owner(f)+'|'+f.fileLink)) r.files.delete(k);
      if(!r.files.size) return false;
      r.item=r.files.values().next().value;return true;
    });
    return active;
  }
  function staffGroup(i) {
    const n = i.category || '';
    if (/bls|acls|pals|cpr|training|competenc|orientation|education/i.test(n)) return 'Training and competencies';
    if (/licen|registr|certif|verification|credential/i.test(n)) return 'Licenses and certifications';
    if (/health|tb test|vaccin|immun|screen|hepatitis|flu shot/i.test(n)) return 'Health and screening';
    return 'Employment and personnel';
  }
  const siteSelection=new Map();
  function sitePanels(site,head,groups){
    const container=el('section','sd-card site-panel'),bar=el('div','site-switch');
    head.classList.add('site-title');container.append(head,bar);
    const id=state.tab+'|'+site+'|'+(state.status||state.quickView||'');
    const buttons=[];
    function choose(n){groups.forEach((g,j)=>{g.panel.hidden=j!==n;buttons[j].setAttribute('aria-pressed',String(j===n))});siteSelection.set(id,groups[n].label)}
    groups.forEach(({label,panel,count},n)=>{
      const b=el('button','',esc(label)+' <b>'+esc(String(count))+'</b>');b.onclick=()=>choose(n);buttons.push(b);bar.appendChild(b);container.appendChild(panel);
    });
    const prev=groups.findIndex(g=>g.label===siteSelection.get(id));choose(prev<0?0:prev);return container;
  }
  function operationsCard(site,items){
    const card=el('section','sd-card'),head=el('div','sd-head',esc(site)),go=el('button','flow-node','View facility →');
    go.onclick=()=>navigate([site]);head.appendChild(go);card.appendChild(head);
    const panels=[];const rows=items.map(i=>({i,st:computeStatus(i),missing:i.isFile===false&&!i.centralProof}));
    const rank=r=>({expired:0,urgent:0.5,critical:1,due:2}[r.st.key]??(r.missing?3:r.i.expires?4:5));
    rows.sort((a,b)=>rank(a)-rank(b)||String(a.i.expires||'').localeCompare(String(b.i.expires||''))||a.i.category.localeCompare(b.i.category));
    const refs=referenceFiles.map(r=>r.item).concat(DATA).filter(f=>f.entity===site&&f.scope==='facility'&&f.isFile);
    for(const [label,test] of [['Needs attention',r=>rank(r)<4],['Upcoming dates',r=>rank(r)===4],['No date',r=>rank(r)===5]]){
      const list=rows.filter(test);if(!list.length)continue;
      const panel=el('div','');panels.push({label,panel,count:list.length});
      for(const {i,st,missing} of list){
        const permit=/alarm permit/i.test(i.category),key=st.key,title=i.category.replace(/^(Meeting|Inspection)\s*[—–-]\s*/i,'');
        const tag=key==='expired'?(permit?'Expired':'Past due'):key==='good'?'Scheduled':i.expires?st.label:missing?'Missing proof':i.permanent?'No expiry':'Verify date';
        const line=el('button','sd-line');line.onclick=()=>openDrawer(i,false);
        const hint=missing?(i.expires?'Missing proof · verify date':'Link the correct document'):i.expires&&key==='expired'?'Check for newer proof':opsGroup(i);
        line.innerHTML='<div class="sd-date">'+(i.expires?esc(fmtD(i.expires)):'No date')+'<small>'+(i.expires?(permit?'Expires':'Tracker due'):'On tracker')+'</small></div><div><strong>'+esc(title)+'</strong><small>'+esc(hint)+'</small></div><span class="sd-tag '+(missing&&rank({i,st,missing})>=3?'due':key)+'">'+esc(tag)+'</span>';
        panel.appendChild(line);
        if(/governing board/i.test(title)&&site==='Frisco ER'&&i.expires==='2026-09-11'){
          const doc=refs.find(f=>/governing board mtg.2026.feb/i.test(proofName(f)));
          const url=doc&&fileViewerUrl(doc);
          if(url){const links=el('div','sd-ref'),a=el('a','','February 2026 board file ↗');links.style.margin='0 16px 12px';a.href=url;a.target='_blank';a.rel='noopener';links.appendChild(a);panel.appendChild(links)}
        }
        if(/qapi/i.test(title)&&i.expires==='2026-12-18'){
          const links=el('div','sd-ref','Verify December minutes');links.style.cssText='padding:0 16px 12px;align-items:center;font-size:12px';
          const patterns=site==='Frisco ER'?[/agenda.*pg 1.*12_16_2026/i,/agenda.*pg 2.*12_16_2026/i]:[/qapi.agenda.12_14_2026/i];
          patterns.forEach((re,n)=>{const file=refs.find(f=>re.test(proofName(f)));const url=file&&fileViewerUrl(file);if(url){const a=el('a','',patterns.length===1?'Dec 14 agenda ↗':'Dec 16 agenda p.'+(n+1)+' ↗');a.href=url;a.target='_blank';a.rel='noopener';links.appendChild(a)}});
          panel.appendChild(links);
        }
      }
    }
    return sitePanels(site,head,panels);
  }
  function opsGroup(i) {
    const n = i.category || '';
    if (/qapi/i.test(n)) return 'QAPI meetings';
    if (/state inspection/i.test(n)) return 'State inspections';
    if (/meeting/i.test(n)) return 'Board and staff meetings';
    if (/alarm permit/i.test(n)) return 'Permits';
    if (/fire|alarm|back flow|sprinkler/i.test(n)) return 'Fire and life safety';
    return 'Equipment and services';
  }
  function fileFolders(c, tab, entity) {
    const refs = referenceFiles.filter(r => r.item.scope === tab && cardName(r.item) === entity && (tab!=='staff' || state.facility==='all' || r.item.facility===state.facility) && (state.showInactive || r.item.active !== false));
    if (!refs.length) return;
    const box = el('section','glass'); box.style.cssText = 'padding:16px;margin:12px 0;border-radius:16px';
    box.innerHTML = '<div class="sd-head" style="padding:0 0 5px">Supporting files<input type="search" aria-label="Find a supporting file" placeholder="Search files" style="padding:9px 12px;width:min(100%,320px);font:normal 14px system-ui;border-radius:9px;border:1px solid var(--hair);background:transparent;color:inherit"></div>';
    const folders = el('div','sd-library');box.appendChild(folders);c.appendChild(box);
    const field = box.querySelector('input');
    function draw() {
      folders.replaceChildren(); const buckets = new Map();
      for (const r of refs) {
        const group = referenceGroup(r.item);
        if (tab==='facility' && isAdmin() && group==='QAPI meetings' && !field.value) continue;
        if (!(group+' '+proofName(r.item)+' '+r.item.category).toLowerCase().includes(field.value.toLowerCase())) continue;
        if (!buckets.has(group)) buckets.set(group,[]); buckets.get(group).push(r);
      }
      if (!buckets.size) folders.textContent = 'No matching supporting files.';
      for (const [label,rows] of [...buckets].sort((a,b)=>a[0]==='QAPI meetings'?-1:b[0]==='QAPI meetings'?1:a[0].localeCompare(b[0]))) {
        const d=el('details');d.open=!!field.value;
        d.innerHTML='<summary><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M3 7V5a2 2 0 0 1 2-2h5l3 3h6a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7Z"/><path d="M3 9h18"/></svg>'+esc(label)+'<span>'+rows.length+' ›</span></summary>';
        const sections = new Map();
        for (const r of rows.sort((a,b)=>proofName(a.item).localeCompare(proofName(b.item)))) {
          const n=proofName(r.item), year=(n.match(/20[12]\d/)||['Undated'])[0];
          const type = /agenda/i.test(n)?'Agendas':/minutes/i.test(n)?'Minutes':/data|numbers/i.test(n)?'Data':'Reports and attachments';
          const key = label==='QAPI meetings' ? year+' · '+type : year;
          if(!sections.has(key)) sections.set(key,[]); sections.get(key).push(r);
        }
        for (const [key,group] of [...sections].sort((a,b)=>b[0].localeCompare(a[0]))) {
          const part=el('details');part.style.cssText='margin:9px 0 0 16px';part.open=!!field.value;
          part.innerHTML='<summary style="cursor:pointer">'+esc(key)+' · '+group.length+'</summary>';
          for (const r of group) {
            const row=el('div');row.style.cssText='padding:7px 12px;overflow-wrap:anywhere';
            const copies=[...r.files.values()];
            const open=el('button','flow-node',esc(proofName(r.item)));open.style.cssText='white-space:normal;text-align:left;overflow-wrap:anywhere';open.onclick=()=>openFile(r.item);row.appendChild(open);
            if(copies.length>1){const paths=el('details'); paths.innerHTML='<summary style="cursor:pointer">'+copies.length+' source locations</summary>';for(const f of copies){const link=el('button','flow-node',esc(f.fileLink));link.style.whiteSpace='normal';link.onclick=()=>openFile(f);paths.appendChild(link)}row.appendChild(paths)}
            part.appendChild(row);
          }d.appendChild(part);
        }folders.appendChild(d);
      }
    }
    field.oninput=draw; draw();
  }
  function dateStyles(){
    if(document.getElementById('dateViewCss'))return;
    const css=document.createElement('style');css.id='dateViewCss';css.textContent=`

    .sd-card.site-panel{container-type:inline-size;box-shadow:0 5px 16px #1028440a}
    .site-panel>.site-title{font-size:21px;font-weight:800;letter-spacing:-.45px;background:#12314b;color:#fff;padding:16px 18px}
    .site-panel>.site-title button{font-size:12px;letter-spacing:0;background:#ffffff14;color:white;border:1px solid #ffffff55;border-radius:8px;padding:8px 11px;cursor:pointer}
    .site-panel>.site-title button:hover{background:#ffffff30}
    .site-switch{display:flex;gap:12px;padding:0 14px;overflow:auto;background:#568aab09}
    .site-switch button{flex:1;padding:13px 0 11px;color:inherit;line-height:1.35;font-family:inherit;font-size:12px;font-weight:600;background:none;border:0;border-bottom:3px solid transparent;cursor:pointer;opacity:.75}
    .site-switch b{display:inline-block;padding:2px 5px;border-radius:6px;background:#879bae25;font-variant-numeric:tabular-nums}
    .site-switch button[aria-pressed=true]{opacity:1;border-color:#0d9488;font-weight:750}
    .site-switch button:first-child b{background:#ffe2e6;color:#ae1435}
    .site-panel>[hidden]{display:none!important}.site-panel>.sd-card{border:0;border-radius:0;box-shadow:none}
    .site-panel .sd-line{grid-template-columns:105px minmax(0,1fr) auto;font-size:13px;padding:12px 15px;gap:9px}
    .site-panel .sd-date{font-weight:750}.site-panel .sd-line small{font-size:11px}.site-panel .sd-tag{letter-spacing:0;font-size:10px}
    .site-panel summary{cursor:pointer;list-style:none}.site-panel summary:after{content:' ▾';opacity:.6}.site-panel details[open] summary:after{content:' ▴'}
    .site-panel .sd-ref:empty{display:none}.site-panel .sd-ref{margin-top:5px}
    .s-urgent,.sd-tag.urgent,.kpi.urgent .k-val{color:#b10936!important}.sd-tag.urgent,.status-badge.s-urgent,.pill.s-urgent{background:#b10936!important;color:white!important}.kpi.urgent{border-top:3px solid #b10936}
    @media(min-width:1100px){#kpiGrid{grid-template-columns:minmax(190px,1.65fr) repeat(5,minmax(0,1fr))}}
    @container(max-width:410px){.site-panel .sd-line{grid-template-columns:91px minmax(0,1fr);gap:5px;padding:10px}.site-panel .sd-line>.sd-tag{grid-row:2;grid-column:1;justify-self:start;white-space:normal}.site-panel .sd-line>div:nth-child(2){grid-row:1/3;grid-column:2}.site-switch{gap:5px;padding:0 7px}}
    .sd-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,425px),1fr));gap:16px;align-items:start;margin:14px 0}
    .sd-card{min-width:0;border:1px solid var(--hair);border-radius:15px;overflow:hidden;background:var(--surface-solid);color:inherit}
    .sd-head{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:16px 18px;font-size:17px;font-weight:700;flex-wrap:wrap}
    .sd-line{width:100%;display:grid;grid-template-columns:116px minmax(0,1fr) auto;align-items:center;gap:12px;text-align:left;border:none;border-top:1px solid var(--hair);padding:11px 16px;background:transparent;color:inherit;font:inherit;font-size:14px;line-height:1.35;overflow-wrap:anywhere}
    button.sd-line{cursor:pointer}button.sd-line:hover,.sd-library summary:hover{background:#0d948812}.sd-date{font-weight:650;font-variant-numeric:tabular-nums}.sd-line small{display:block;font-size:12px;opacity:.76;font-weight:450;margin-top:2px}.sd-tag{display:inline-flex;justify-content:center;align-items:center;border-radius:6px;padding:5px 8px;font-size:10.5px;font-weight:750;letter-spacing:.035em;text-transform:uppercase;white-space:nowrap;background:#e8edf4;color:#394860}.sd-tag.expired{background:#a60926;color:white}.sd-tag.critical{background:#d11a32;color:white}.sd-tag.due{background:#ffebbe;color:#834100}.sd-tag.good{background:#dcf5ed;color:#00664c}.sd-tag.late{background:#ffe1e4;color:#a6162c}.sd-ref{display:flex;flex-wrap:wrap;gap:5px;margin-top:5px}.sd-ref a,.sd-ref button{border:none;color:inherit;font-size:12px;text-decoration:underline;text-underline-offset:3px;cursor:pointer;background:none;padding:2px 0;margin-right:10px}
    .sd-library{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,245px),1fr));gap:9px;margin-top:12px;align-items:start}.sd-library>details{border:1px solid var(--hair);border-radius:10px;overflow:hidden}.sd-library>details[open]{grid-column:1/-1}.sd-library>details>summary{display:flex;align-items:center;gap:10px;padding:14px;cursor:pointer;font-size:14px;font-weight:600}.sd-library>details>summary::-webkit-details-marker{display:none}.sd-library summary svg{color:#119589;flex:none}.sd-library summary span{margin-left:auto;font-size:12px;opacity:.75}.sd-library details[open]>summary{background:#0d94880d}.sd-library button{max-width:100%;overflow-wrap:anywhere}.sd-library details details{padding:5px 12px}
    @media(max-width:600px){.sd-line{padding:10px;gap:6px;grid-template-columns:98px minmax(0,1fr);font-size:13px}.sd-line>.sd-tag{grid-row:2;grid-column:1;justify-self:start}.sd-line>div:nth-child(2){grid-row:1/3;grid-column:2}.sd-head{font-size:16px;padding:12px}}
    `;document.head.appendChild(css);
  }
  function expiryList(site,items,root){
    const box=el('section','sd-card');const head=el('div','sd-head',esc(root?site:'Expiration dates'));
    if(root){const go=el('button','flow-node','View facility →');go.onclick=()=>navigate([site]);head.appendChild(go)}
    box.appendChild(head);
    const dates=items.filter(i=>i.expires).sort((a,b)=>String(a.expires).localeCompare(String(b.expires)));
    for(const i of dates){
      const st=computeStatus(i),unverified=!i.isFile&&!i.centralProof;
      const title=i.category.replace('Consultant Pharmacist License','Pharmacist license').replace('City of Carrollton Alarm Permit','Alarm permit').replace('DEA for Facility License','DEA registration');
      const line=el('button','sd-line','<div class="sd-date">'+esc(fmtD(i.expires))+'<small>'+(unverified?'Tracker only':'Expires')+'</small></div><div><strong>'+esc(title)+'</strong>'+(i.number?'<small>#'+esc(i.number)+'</small>':'')+'</div><span class="sd-tag '+(unverified?'':st.key)+'">'+(unverified?'Verify proof':st.key==='good'?'Current':esc(st.label))+'</span>');
      line.onclick=()=>openDrawer(i,false);box.appendChild(line);
    }
    if(!dates.length)box.appendChild(el('p','item-sub','No matching expiration dates.'));
    if(root && items.length>dates.length){const rest=el('button','sd-line');rest.style.display='block';rest.textContent=(items.length-dates.length)+' records without an expiry date →';rest.onclick=()=>navigate([site]);box.appendChild(rest)}
    return box;
  }
  function reviewPanel(c, site, overview=false) {
    const tracked=DATA.filter(i=>i.scope==='facility' && i.entity===site);
    const docs=tracked.concat(referenceFiles.map(r=>r.item).filter(i=>i.scope==='facility' && i.entity===site));
    if (!docs.length) return;
    if (overview){const col=el('div','');col.style.minWidth='0';c.appendChild(col);c=col}
    if (CLOUD && !supportingIndexLoaded) c.appendChild(el('p','item-sub','Checking supporting files…'));
    const box=el('section','sd-card');
    const find=re=>docs.find(i=>re.test(proofName(i)) && fileViewerUrl(i));
    let count=0;
    function note(title,body,proofs=[]){
      const key=title.split(' · ')[0], refs=proofs.filter(Boolean),i=refs[0];
      let tag='Verify',type='',date='—',caption='Verify date';
      if(key==='COLA'){
        title=title.split(' · ')[1];
        if(title.includes('accreditation')){date='Unverified';caption='Certificate';tag='Verify proof';type='due'}
        else{date=title.includes('plan')?'Oct 29, 2026':'Nov 14, 2026';caption='Response due';tag='Verify receipt';type='late'}
      }
      else if(key==='Laboratory'){date='Dec 5, 2026';caption='Due';tag='Verify completion';type='late';body='Check for a later certificate or revised schedule.';title='Sysmex verification'}
      else if(key==='Pharmacy'){title='Signed pharmacy attestation';body='Find the signed June 15, 2026 form and receipt.'}
      else if(key==='Fire inspection'){title='Fire clearance';body='Confirm closure of inspection findings.'}
      else if(key==='Hospital transfer'){title='Hospital transfer agreement';body=refs.length?'Verify continued coverage.':'No signed copy identified. Check the binder.'}
      else if(i&&i.expires&&i.isFile){const st=computeStatus(i);date=fmtD(i.expires);caption='Expires';tag=st.label;type=st.key;body='Check for a renewal.';title=key}
      else {title=key+(i&&i.number&&!/EIN/i.test(key)?' #'+i.number:'');tag='Missing proof';type='due';date='—';caption='Tracker only';body=/x-ray/i.test(key)?'Link the radiation registration certificate and verify expiry.':'Link the source document.';if(i&&i.expires){date=fmtD(i.expires);caption='Tracker only'}}
      count++;
      const row=el('div','sd-line');row.style.order=type==='expired'?1:type==='urgent'?1.5:type==='critical'?2:type==='late'?3:4;
      row.innerHTML='<div class="sd-date">'+esc(date)+'<small>'+esc(caption)+'</small></div><div><strong>'+esc(title)+'</strong><small>'+esc(body)+'</small><div class="sd-ref"></div></div><span class="sd-tag '+type+'">'+esc(tag)+'</span>';
      if(overview){const mid=row.children[1],details=el('details',''),summary=el('summary','');summary.appendChild(mid.firstElementChild);details.append(summary,...Array.from(mid.children));mid.appendChild(details)}
      const tools=row.querySelector('.sd-ref');
      refs.forEach((f,n)=>{const url=fileViewerUrl(f);if(url&&f.isFile){const a=el('a','',(/\bre[-_ ]?inspection/i.test(proofName(f).replace(/_/g," "))?'Reinspection':key==='COLA'?'Survey report':key==='Laboratory'?(n?'Service record':'QA report'):key==='Fire inspection'?'Inspection':'Open file')+' ↗');a.href=url;a.title=proofName(f);a.target='_blank';a.rel='noopener noreferrer';tools.appendChild(a)}else{const btn=el('button','','Open record →');btn.onclick=()=>openDrawer(f,false);tools.appendChild(btn)}});
      box.appendChild(row);
    }
    box.style.cssText='display:flex;flex-direction:column';
    const report=find(/cola_10_15_2026_survey report/i);
    if(report){
      if(!tracked.some(i=>/cola/i.test(i.category)&&i.isFile&&/certificat/i.test(proofName(i))&&!/survey/i.test(proofName(i)))) note('COLA · COLA accreditation #31070','Locate the current certificate. The Oct 15 survey does not establish expiry.',[report]);
      note('COLA · COLA signed improvement plan','Check submission receipt. Page 5 contains a blank form.',[report]);
      note('COLA · COLA supporting documentation','Confirm delivery of corrective evidence. See page 3.',[report]);
    }
    const att=find(/pharm in charge.attestation.06.15.2026/i);
    if(att) note('Pharmacy · request signed attestation','Check the June 15, 2026 copy against the signed submission and receipt. The form date is not an expiration date.',[att]);
    const qa=find(/Quality Assurance Report.11.30.2026.CHER/i);
    if(qa) note('Laboratory · confirm Sysmex verification','The November 30 report lists December 5, 2026 as the next due date. Locate the subsequent verification or a revised schedule.',[qa,find(/sysmex.*06.05.2026/i)]);
    const fire=find(/fire.re.inspection.09.(11|22).2026/i);
    if(fire) note('Fire inspection · confirm final clearance','Compare the original findings with the September reinspection. Request written closure for any unmatched entries.',[find(/fire inspection.06.18.2026|fire.inspection.07.02.2026/i),fire]);
    const transfer=find(/hospital transfer agreement/i);
    if(transfer) note('Hospital transfer · confirm continuation','Check the renewal clause and request confirmation that coverage continues.',[transfer]);
    else if(site==='Castle Hills ER' && supportingIndexLoaded) note('Hospital transfer · locate signed agreement','No clearly named agreement in the indexed files. Check the full SharePoint inventory and binder before requesting a replacement.');
    for(const i of tracked){
      const st=computeStatus(i);
      if(['expired','urgent','critical','due'].includes(st.key)) note(i.category+' · '+st.label,'Tracker date '+i.expires+'. Confirm the term on the current document.',[i]);
      else if(!i.isFile && !i.centralProof) note(i.category+' · proof needed','Open the tracker record. The actual document still needs to be linked.',[i]);
    }
    if(overview){
      const head=el('div','sd-head',esc(site)),go=el('button','flow-node','View facility →');
      go.onclick=()=>navigate([site]);head.appendChild(go);box.prepend(head);
      const expiry=expiryList(site,tracked,false);expiry.firstElementChild.remove();
      const groups=[{label:'Needs attention',panel:box,count:CLOUD&&!supportingIndexLoaded?'…':count},{label:'Expirations',panel:expiry,count:tracked.filter(i=>i.expires).length}];
      const undated=tracked.filter(i=>!i.expires);
      if(undated.length){const panel=el('div','');for(const i of undated){const b=el('button','sd-line','<div class="sd-date">No date</div><div><strong>'+esc(i.category)+'</strong></div><span class="sd-tag">'+(!i.isFile&&!i.centralProof?'Missing proof':i.permanent?'No expiry':'Verify')+'</span>');b.onclick=()=>openDrawer(i,false);panel.appendChild(b)}groups.push({label:'No date',panel,count:undated.length})}
      if(!count)box.appendChild(el('p','item-sub',CLOUD&&!supportingIndexLoaded?'Checking files…':'No flagged items.'));
      c.appendChild(sitePanels(site,head,groups));return;
    }
    const pair=el('div','sd-grid');pair.appendChild(expiryList(site,tracked,false));
    box.prepend(el('div','sd-head','Needs attention <span class="sd-tag">'+count+' to check</span>'));if(count)pair.appendChild(box);c.appendChild(pair);
  }
  function buildData() {
    const seed = (window.SENTINEL_SEED && window.SENTINEL_SEED.items) || [];
    const del = new Set(OVERLAY.deleted);
    const out = [];
    const seedIds = new Set();
    seed.forEach(it => {
      if (del.has(it.id)) return;
      seedIds.add(it.id);
      out.push(Object.assign({}, it, OVERLAY.edits[it.id] || {}));
    });
    (OVERLAY.added || []).forEach(it => { if (!del.has(it.id)) { seedIds.add(it.id); out.push(Object.assign(it.scope==='other'&&!it.fileLink&&!it.centralProof?{isFile:false}:{}, it)); } });
    // Append live supplementals not already represented in the seed (avoid double-listing).
    LIVE_SUPP.forEach(it => { if (it && it.id && !seedIds.has(it.id) && !del.has(it.id)) out.push(Object.assign({}, it)); });
    DATA = out;
    // Re-attach the known documents. Attachments are applied by MUTATING items, so any code that
    // replaces window.SENTINEL_SEED with a fresh /api/data payload (Sync from Excel, add/delete,
    // the on-open and 90s auto-sync, tab refocus) used to throw them away — every uploaded or
    // scanned document silently flipped back to "No proof" until a full page reload, and the
    // 45s poll saw no change so it never re-applied them. Re-applying here, at the single place
    // DATA is built, means every rebuild keeps them.
    attachUploads();
    profileNames=new Map();
    const hasReviewedStaff=DATA.some(i=>i.scope==='staff' && profileToken(i.scope,staffSpelling(i))==='1e1sij9-an76m5');
    peopleReview=[];
    DATA=organizeRecords(DATA.filter(item=>{
      if(hasReviewedStaff && item.scope==='staff' && /frisco/i.test(item.staffFacility||item.facility||'') && profileToken(item.scope,staffSpelling(item))==='1ngnauo-dqy6jm')return true;
      const reason=personIssue(item);
      if(reason)peopleReview.push({item,reason});
      return !reason;
    }));
    // Link only after source-specific deduplication. IDs, dates and file URLs stay unchanged.
    profileNames=reviewedNames(DATA);
    // Exclude known mismatches from the Other view. Preserve original source and replacement uploads.
    DATA = DATA.map(i=>{
      if(i.scope!=='other'||!i.isFile)return i;
      const name=proofName(i),cat=i.category||'';
      const mismatch=(/medical staff meeting/i.test(cat)&&/all staff mtg/i.test(name))||
        (/fire drill/i.test(cat)&&/alpha fire sprinkler/i.test(name))||
        (/governing board/i.test(cat)&&/board of pharmacy certificate/i.test(name))||
        (/staff meeting.*rn/i.test(cat)&&/binders location|front staff mtg/i.test(name))||
        (/spbs/i.test(cat)&&/sysmex/i.test(name))||
        (/generator/i.test(cat)&&/generator.agreement.2023|load test.09.24.2024/i.test(name));
      if(!mismatch)return i;
      const clearDate=/spbs/i.test(cat)&&i.expires==='2026-10-16';
      const reason='Verify the next due date and attach the correct record. The previous file did not establish completion.';
      return {...i,isFile:false,fileLink:'',uploadName:'',centralProof:false,expires:clearDate?'':i.expires,notes:clearDate?reason:[reason,i.notes].filter(Boolean).join(' ')};
    });
  }

  // ---------- scope helpers ----------
  function tabItems(tab) {
    let arr = DATA.filter(i => i.scope === tab);
    if (tab === "provider" || tab === "staff") arr = arr.filter(i => state.showInactive ? true : (i.active !== false));
    return arr;
  }
  // items only from tabs the user has unlocked (gates all global data tools)
  function unlockedItems() { return DATA.filter(i => UNLOCKED.has(i.scope) && i.active !== false); }
  const LOCK_MSG = '<div class="empty"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 018 0v4"/></svg><h3>Locked</h3><p>Enter a tab’s access code first — this only shows data from tabs you’ve unlocked.</p></div>';

  // Display aliases only. Keep original staff identities, evidence, and source rows intact.
  function cardName(i) {
    if(i.scope!=='staff'&&i.scope!=='provider')return i.entity;
    const label=i.scope==='staff'?(staffDisplay.get(staffAlias(i)) || staffSpelling(i)):i.entity;
    return profileNames.get(profileToken(i.scope,label))||label;
  }
  function categoryMenu(i) {
    if (i.scope==='staff' || i.scope==='provider') {
      if (i.supplemental && !i._edited) return 'Scanned dates to verify';
      if (i.scope==='staff') return staffGroup(i);
      const k=PHASE_OF[i.category] == null ? i.phaseIdx : PHASE_OF[i.category];
      return SOP_PHASES[k] ? SOP_PHASES[k][0] : 'Other credentials';
    }
    if (i.scope==='other') return opsGroup(i);
    return i.category;
  }
  function applyFilters(arr) {
    const q = state.search.toLowerCase();
    return arr.filter(it => {
      if (state.facility !== "all" && it.scope !== "provider") { var fv = it.scope === "staff" ? (it.facility || "") : it.entity; if (fv !== state.facility) return false; }
      if (state.category && categoryMenu(it) !== state.category) return false;
      if (state.status && computeStatus(it).key !== state.status) return false;
      const qv = state.quickView;
      if (qv === "missing" && it.isFile) return false;
      if (qv === "watch" && !isWatched(it.id)) return false;
      if ((qv === "expired" || qv === "urgent" || qv === "critical" || qv === "due") && computeStatus(it).key !== qv) return false;
      if (q) {
        let fname = "";
        try { fname = decodeURIComponent(String(it.fileLink || "").split("/").pop() || "").replace(/[_%]/g, " "); } catch (e) { fname = String(it.fileLink || ""); }
        const blob = (it.entity + " " + it.category + " " + (it.authority || "") + " " + (it.number || "") + " " + (it.notes || "") + " " + fname).toLowerCase();
        // match every typed word (any order) so "driving license" finds "Driver's License"-type files
        if (!q.split(/\s+/).filter(Boolean).every(tok => blob.includes(tok))) return false;
      }
      return true;
    });
  }
  const STATUS_RANK = { expired: 0, urgent: 0.5, critical: 1, due: 2, pending: 3, recurring: 4, good: 5, permanent: 6 };
  function sortItems(arr) {
    return arr.slice().sort((a, b) => {
      const sa = computeStatus(a), sb = computeStatus(b);
      if (STATUS_RANK[sa.key] !== STATUS_RANK[sb.key]) return STATUS_RANK[sa.key] - STATUS_RANK[sb.key];
      const da = sa.days == null ? 99999 : sa.days, db = sb.days == null ? 99999 : sb.days;
      return da - db;
    });
  }

  // ================= AUTH =================
  function resolveConfig() {
    const saved = JSON.parse(localStorage.getItem(CFG_KEY) || "null");
    if (saved && saved.configured) return saved;
    if (window.SENTINEL_CONFIG && window.SENTINEL_CONFIG.configured) return window.SENTINEL_CONFIG;
    return null;
  }

  function renderAuth() {
    CFG = resolveConfig();
    if (!CFG) return renderSetup();
    return renderLogin();
  }

  // Cloud: the user is already authenticated by Microsoft (window.SENTINEL_AUTH set by the
  // index.html gate), so skip the code login entirely and open the app with full access.
  function bootSentinel() {
    if (window._booted) return; window._booted = true;
    applyTheme(PREFS.theme);
    if (window.SENTINEL_AUTH) {
      CFG = resolveConfig() || { configured: true, loginIdHash: "", loginPwHash: "", tabHashes: {} };
      const who = window.SENTINEL_AUTH.name || window.SENTINEL_AUTH.email || "Staff";
      const tabs = (window.SENTINEL_AUTH.tabs && window.SENTINEL_AUTH.tabs.length) ? window.SENTINEL_AUTH.tabs : ["provider", "staff", "facility", "other"];
      CURRENT_USER = { label: who, role: window.SENTINEL_AUTH.admin ? "admin" : "staff", tabs: tabs, readonly: /[?&]readonly=1/.test(location.search) };
      READONLY = CURRENT_USER.readonly;
      UNLOCKED = new Set(tabs);  // only the tabs this Microsoft account is granted
      enterApp();
    } else {
      renderAuth();
    }
  }

  function authShell(inner) {
    $("#authCard").innerHTML =
      '<div class="logo-lockup"><svg class="mark" style="width:44px;height:44px"><use href="#logo-sentinel"/></svg>' +
      '<div><div class="name" style="color:#fff"><b style="color:#5eead4">Sentinel</b></div>' +
      '<div class="tag" style="color:#7fb8b0">Compliance Command Center</div></div></div>' + inner;
  }

  function renderLogin() {
    authShell(
      '<div class="auth-sub">Wellness &amp; Care Group of Texas</div>' +
      '<div class="field"><label>Login ID</label><input id="inId" autocomplete="off" name="sentinel-login-x" placeholder="Enter your login ID"></div>' +
      '<div class="field"><label>Password</label><input id="inPw" type="password" autocomplete="current-password" placeholder="Enter your password"></div>' +
      '<button class="btn-primary" id="doLogin">Unlock Sentinel</button>' +
      '<div class="auth-msg" id="authMsg"></div>'
    );
    const go = () => {
      const u = resolveUser($("#inId").value, $("#inPw").value);
      if (u) {
        CURRENT_USER = u;
        READONLY = u.readonly || /[?&]readonly=1/.test(location.search) || /readonly/.test(location.hash);
        enterApp();
      } else { $("#authMsg").textContent = "Incorrect login ID or password."; $("#inPw").value = ""; }
    };
    $("#doLogin").onclick = go;
    $("#inPw").onkeydown = e => { if (e.key === "Enter") go(); };
    $("#inId").focus();
  }

  function renderSetup() {
    authShell(
      '<div class="auth-sub">First-time setup — choose your access codes</div>' +
      '<div class="field"><label>Login ID</label><input id="sId" placeholder="e.g. compliance.admin"></div>' +
      '<div class="field"><label>Master Password</label><input id="sPw" type="password" placeholder="Strong password"></div>' +
      '<div class="field"><label>Provider tab code</label><input id="sProv" type="password" placeholder="Provider Compliance code"></div>' +
      '<div class="field"><label>Facility tab code</label><input id="sFac" type="password" placeholder="Facility Compliance code"></div>' +
      '<div class="field"><label>Operational Readiness tab code</label><input id="sOth" type="password" placeholder="Operational Readiness code"></div>' +
      '<button class="btn-primary" id="doSetup">Save &amp; enter</button>' +
      '<div class="auth-msg" id="authMsg"></div>' +
      '<div class="auth-foot">Only SHA-256 hashes are stored (in this browser). After saving you can download a <b>config.js</b> to ship the codes with the app.</div>'
    );
    $("#doSetup").onclick = () => {
      const v = id => $(id).value.trim();
      if (!v("#sId") || !v("#sPw") || !v("#sProv") || !v("#sFac") || !v("#sOth")) { $("#authMsg").textContent = "Please fill every field."; return; }
      const cfg = {
        configured: true,
        loginIdHash: hash(v("#sId")), loginPwHash: hash(v("#sPw")),
        tabHashes: { provider: hash(v("#sProv")), facility: hash(v("#sFac")), other: hash(v("#sOth")) }
      };
      localStorage.setItem(CFG_KEY, JSON.stringify(cfg));
      CFG = cfg;
      offerConfigDownload(cfg);
      enterApp();
    };
    $("#sId").focus();
  }

  function offerConfigDownload(cfg) {
    const body = "/* Sentinel access config — generated " + new Date().toISOString().slice(0, 10) +
      ". Only SHA-256 hashes, no plaintext. */\nwindow.SENTINEL_CONFIG = " + JSON.stringify(cfg, null, 2) + ";\n";
    const blob = new Blob([body], { type: "text/javascript" });
    const a = el("a");
    a.href = URL.createObjectURL(blob); a.download = "config.js";
    a.textContent = "download config.js";
    setTimeout(() => { try { a.click(); } catch (e) {} }, 400);
  }

  function enterApp() {
    $("#authWrap").classList.add("hidden");
    $("#app").classList.remove("hidden");
    if (READONLY) document.body.classList.add("readonly"); else document.body.classList.remove("readonly");
    if (CURRENT_USER && CURRENT_USER.tabs.indexOf(state.tab) < 0) state.tab = CURRENT_USER.tabs[0];
    buildData();
    initShell();
    if (CLOUD) document.body.classList.add("cloud");
    // Render IMMEDIATELY from the loaded roster — never block the screen on a network call.
    // Saved edits (Supabase) and document badges (Microsoft) load in the background and re-render.
    render(); handleDeepLink();
    if (CLOUD) {
      // Saved edits/notes/verify marks live in OneDrive now (no Supabase). Best-effort, background.
      fetch("/api/state").then(r => r.ok ? r.json() : null).then(d => {
        if (d && Object.keys(d).length) { OVERLAY = Object.assign({ edits: {}, added: [], deleted: [], logs: {}, watch: [], audit: [], leads: {}, tasks: {}, snapshots: {}, verified: {}, profiles: {} }, d); if (!OVERLAY.verified) OVERLAY.verified = {}; buildData(); render(); }
      }).catch(() => {});
      pullCloudUploads(render);
    } else if (location.protocol.indexOf("http") === 0) {
      fetch("/api/uploads").then(r => r.json()).then(u => { applyUploads(u); render(); }).catch(() => {});
    }
  }

  // ---- Live sync of documents: QR uploads + files dropped straight into OneDrive ----
  // /api/scan detects new files in OneDrive; /api/uploads-map returns the merged list.
  let _uploadsJSON = "";
  function readUploadsMap() {
    return fetch('/api/uploads-map').then(r=>{
      if(!r.ok)throw Error('HTTP '+r.status);
      return r.json();
    });
  }
  function pullCloudUploads(cb) {
    // Show the existing authorized index without blocking on the next drive walk.
    const read=async()=>{
      try{
        const u=await readUploadsMap();
        if(!u || u.ok===false || !Array.isArray(u.supplemental))throw Error('Incomplete response');
        const json=JSON.stringify(u);
        if(json!==_uploadsJSON){applyUploads(u);_uploadsJSON=json;}
      }catch(e){
        if(!supportingIndexLoaded)indexNotice='SharePoint index unavailable ('+(/^HTTP [0-9]+$/.test(e.message)?e.message:e.name)+'). Roster only. Retrying automatically.';
      }
      if(cb)cb();
    };
    read().finally(()=>{
      startUploadSync();startRosterSync();
      fetch('/api/scan').catch(()=>{}).then(read);
    });
  }
  function startUploadSync() {
    if (window._upSync || !CLOUD) return;
    window._upSync = setInterval(() => {
      fetch("/api/scan").catch(() => {}).then(() => readUploadsMap()).then(u => {
        // A failed read (HTTP 200 with ok:false) must not be mistaken for "the documents changed".
        if (!u || u.ok === false) return;
        const j = JSON.stringify(u);
        if (j !== _uploadsJSON) { _uploadsJSON = j; applyUploads(u); render(); toast("Documents updated."); }
      }).catch(() => {});
    }, 45000);
  }
  // Near-real-time roster/Excel sync: every 90s, admins trigger a silent regen (re-reads the
  // Excel + RN/FD workbooks), then everyone re-fetches and only re-renders if something actually
  // changed. So edits in Excel or OneDrive surface on the dashboard within ~1–2 min, no Sync click.
  function rosterSig(items) {
    let a = 0;
    for (const i of items) {
      const s = (i.id || "") + (i.expires || "") + (i.active === false ? "0" : "1") + (i.pending ? "p" : "");
      for (let k = 0; k < s.length; k++) a = (a * 31 + s.charCodeAt(k)) >>> 0;
    }
    return items.length + "|" + a;
  }
  function startRosterSync() {
    if (window._rosterSync || !CLOUD) return;
    let last = null;
    const refresh = () => fetch("/api/data").then(r => r.json()).then(d => {
      if (!d || !d.items) return;
      const g = rosterSig(d.items);
      if (last === null) { last = g; return; }
      if (g !== last) { last = g; window.SENTINEL_SEED = d; buildData(); render(); toast("Updated from Excel / OneDrive."); }
    }).catch(() => {});
    // One sync pass: pull the live Excel into the cache, then re-read and re-render on change.
    // The server throttles the regen globally (60s), so calling it on every open is cheap and
    // safe even with many people signing in at once — and it's no longer admin-only, so staff
    // opening the dashboard also get fresh data.
    const syncNow = () => fetch("/api/data?regen=1", { method: "POST" }).catch(() => {}).then(refresh);
    // AUTO-SYNC ON OPEN: establish the baseline signature first (so refresh can tell what
    // actually changed), then immediately sync. Chaining — not firing both at once — is what
    // makes a change found on open render right away instead of waiting for the next tick.
    fetch("/api/data").then(r => r.json()).then(d => { if (d && d.items) last = rosterSig(d.items); }).catch(() => {}).then(syncNow);
    // Re-sync when the tab regains focus, so a dashboard left open overnight is current the
    // moment the user comes back to it, without waiting out the interval.
    if (!window._rosterFocus) {
      window._rosterFocus = () => { if (document.visibilityState === "visible") syncNow(); };
      document.addEventListener("visibilitychange", window._rosterFocus);
    }
    window._rosterSync = setInterval(syncNow, 90000);
  }

  function lockApp() {
    UNLOCKED = new Set(); saveSession(); CURRENT_USER = null; READONLY = false;
    document.body.classList.remove("readonly");
    $("#app").classList.add("hidden");
    $("#authWrap").classList.remove("hidden");
    renderAuth();
  }

  // tab access-code prompt
  function promptTabCode(tab, onOk) {
    const back = el("div", "auth-wrap"); back.style.background = "rgba(5,20,25,.7)";
    const labels = { provider: "Provider Compliance", staff: "Staff Compliance", facility: "Facility Compliance", other: "Operational Readiness" };
    back.innerHTML = '<div class="auth-card" style="width:min(380px,100%)">' +
      '<div class="logo-lockup" style="justify-content:center"><svg class="mark"><use href="#logo-sentinel"/></svg></div>' +
      '<div class="auth-sub" style="margin-top:10px">Enter access code for<br><b style="color:#fff;font-size:15px">' + labels[tab] + '</b></div>' +
      '<div class="field"><input id="tabCode" type="password" placeholder="Access code" style="text-align:center"></div>' +
      '<button class="btn-primary" id="tabGo">Unlock tab</button>' +
      '<div class="auth-msg" id="tabMsg"></div>' +
      '<div class="auth-foot"><a id="tabCancel">Cancel</a></div></div>';
    document.body.appendChild(back);
    const inp = back.querySelector("#tabCode"); inp.focus();
    const go = () => {
      if (hash(inp.value) === CFG.tabHashes[tab]) { UNLOCKED.add(tab); saveSession(); document.body.removeChild(back); onOk(); }
      else { back.querySelector("#tabMsg").textContent = "Incorrect code."; inp.value = ""; }
    };
    back.querySelector("#tabGo").onclick = go;
    inp.onkeydown = e => { if (e.key === "Enter") go(); };
    back.querySelector("#tabCancel").onclick = () => document.body.removeChild(back);
  }

  // ================= SHELL =================
  function initShell() {
    applyTheme(PREFS.theme);
    $("#genStamp").textContent = "data " + ((window.SENTINEL_SEED && window.SENTINEL_SEED.generatedAt) || "");
    $("#btnTheme").onclick = () => { applyTheme(PREFS.theme === "dark" ? "light" : "dark"); savePrefs(); };
    $("#btnLock").onclick = () => { if (window.SENTINEL_AUTH) location.href = "/api/logout"; else lockApp(); };
    $("#btnExport").onclick = exportCSV;
    $("#btnPrint").onclick = doPrint;
    $("#homeLogo").onclick = goHome;
    $("#btnEmail").onclick = emailMe;
    $("#btnSearch").onclick = openPalette;
    $("#btnInsights").onclick = openInsights;
    $("#btnContacts").onclick = openContacts;
    $("#btnBell").onclick = openBell;
    buildFooterLinks();
    recordSnapshot();
    $("#drawerBack").onclick = closeDrawer;
    $("#securityLink").onclick = showSecurityNote;
    $("#modal").onclick = (e) => { if (e.target === $("#modal")) closeModal(); };
    document.addEventListener("keydown", e => {
      if (e.key === "Escape") { closeDrawer(); closeModal(); }
      if ((e.ctrlKey || e.metaKey) && (e.key === "k" || e.key === "K")) { e.preventDefault(); openPalette(); }
    });
  }
  function buildFooterLinks() {
    const defs = [
      { label: "Tasks", fn: openTasks },
      { label: "Lead times", fn: openSettings, edit: true },
      { label: "Full PDF report", fn: fullReport },
      { label: "Email providers", fn: emailProviders, edit: true, localOnly: true },
      { label: "Save to Excel", fn: exportXlsx, edit: true, localOnly: true },
      { label: "Change log", fn: openAudit },
      { label: "Document gaps", fn: openGapReport },
      { label: "Onboarding board", fn: openOnboardingBoard },
      { label: "Sync from Excel", fn: syncFromExcel, cloudOnly: true, admin: true },
      { label: "System check", fn: openSelfTest, cloudOnly: true, admin: true },
      { label: "Backup", fn: backup, admin: true },
      { label: "Restore", fn: restore, edit: true, admin: true },
      { label: "Manage access", fn: openAccessPanel, cloudOnly: true, admin: true },
      { label: "Staff logins", fn: openUsers, admin: true, localOnly: true }
    ];
    const show = defs.filter(d => {
      if (d.admin && (!CURRENT_USER || CURRENT_USER.role !== "admin")) return false;
      if (d.edit && READONLY) return false;
      if (d.localOnly && CLOUD) return false;
      if (d.cloudOnly && !CLOUD) return false;
      return true;
    });
    const c = $("#footLinks"); if (!c) return; c.innerHTML = "";
    show.forEach((d, i) => {
      const a = el("a", "", d.label); a.style.cursor = "pointer"; a.onclick = d.fn; c.appendChild(a);
      if (i < show.length - 1) c.appendChild(document.createTextNode(" · "));
    });
  }
  function applyTheme(t) { PREFS.theme = t; document.documentElement.setAttribute("data-theme", t); }
  function goHome() {
    closeDrawer(); closeModal();
    state.tab = "provider"; state.status = ""; state.quickView = ""; state.category = "";
    state.facility = "all"; state.search = ""; state.selectMode = false; state.selection.clear();
    state.view = "list"; state.openGroups = {}; state.drill = []; state.openPhases = {};
    const vl = $("#viewLabel"); if (vl) vl.textContent = "Timeline";
    render(); window.scrollTo({ top: 0, behavior: "smooth" }); toast("Reset to home.");
  }

  // ================= RENDER =================
  function render() { renderKPIs(); renderAlert(); renderTabs(); renderToolbar(); renderContent(); updateBell(); }

  function statsFor(arr) {
    const s = { total: arr.length, expired: 0, urgent: 0, critical: 0, due: 0, good: 0, permanent: 0, recurring: 0, pending: 0 };
    arr.forEach(i => s[computeStatus(i).key]++);
    const datable = s.expired + s.urgent + s.critical + s.due + s.good + s.permanent;
    const score = datable ? Math.round(100 * (s.good + s.permanent + 0.7 * s.due + 0.35 * s.critical + 0.15 * s.urgent) / datable) : 100;
    return Object.assign(s, { score, datable });
  }

  function renderKPIs() { dateStyles();
    const g = $("#kpiGrid"); g.innerHTML = "";
    if (!UNLOCKED.has(state.tab)) return;   // hide summary until the tab passcode is entered
    const arr = tabItems(state.tab);
    const s = statsFor(arr);
    const health = el("div", "kpi kpi-health glass" + (!state.status && !state.quickView ? " active" : ""));
    health.style.cursor = "pointer";
    health.title = "Show all items (clear status filters)";
    health.innerHTML = '<div class="h-meta"><div class="k-label">Show all items</div>' +
      '<div class="h-title">' + (state.tab === "provider" ? "Provider" : state.tab === "staff" ? "Staff" : state.tab === "facility" ? "Facility" : "Operational") + ' readiness</div>' +
      '<div class="h-desc">' + s.total + ' tracked items · <b>' + s.expired + (state.tab==='other'?'</b> past due · <b>':'</b> expired · <b>') + s.urgent + '</b> urgent · <b>' + s.critical + '</b> critical</div></div>';
    health.onclick = () => { state.status = ""; state.quickView = ""; render(); };
    g.appendChild(health);

    const cards = [
      ["expired", state.tab === "other" ? "Past due" : "Expired", s.expired, "Past due — act now"],
      ["urgent", "Urgent", s.urgent, "0–44 days"], ["critical", "Critical", s.critical, "45–90 days"],
      ["due", "Upcoming", s.due, "91–120 days"],
      ["good", "Good", s.good, "Current & valid"]
    ];
    cards.forEach(([k, label, val, sub]) => {
      const c = el("div", "kpi glass " + k + (state.status === k ? " active" : ""));
      c.innerHTML = '<div class="k-label">' + label + '</div><div class="k-val">' + val + '</div><div class="k-sub">' + sub + '</div>';
      c.onclick = () => { state.status = state.status === k ? "" : k; render(); };
      g.appendChild(c);
    });
    if (!kpiAnimated && s.total) {
      kpiAnimated = true;
      requestAnimationFrame(() => g.querySelectorAll(".k-val").forEach(e => countUp(e, parseInt(e.textContent, 10) || 0)));
    }
  }

  function renderAlert() {
    const b = $("#alertBanner");
    if (!UNLOCKED.has(state.tab)) { b.innerHTML = ""; return; }   // hide until tab passcode entered
    // If the server ignored the live roster cache, say so loudly. This used to be silent, so a
    // board could be missing recently-added providers and still look completely normal.
    const sup = window.SENTINEL_SEED && window.SENTINEL_SEED.deltaSuppressed;
    if (sup) {
      b.className = "alert-banner glass";
      b.innerHTML = '<span class="pulse"></span><div class="ab-text"><b>Showing older roster data</b> — ' +
        'the live roster cache was ignored because it did not look right (' + esc(sup.reason) + '). ' +
        'Recently added providers may be missing. Click <b>Sync from Excel</b>, then <b>System check</b> if it persists.</div>';
      return;
    }
    const arr = tabItems(state.tab).filter(i => i.active !== false);
    const s = statsFor(arr);
    if (s.expired + s.urgent + s.critical === 0) { b.innerHTML = ""; return; }
    b.className = "alert-banner glass";
    b.innerHTML = '<span class="pulse"></span><div class="ab-text"><b>' + (s.expired + s.urgent + s.critical) +
      (s.expired + s.urgent + s.critical === 1 ? ' item needs' : ' items need') + ' immediate attention</b> — ' +
      s.expired + (state.tab==='other' ? ' past due · ' : ' expired · ') + s.urgent + ' urgent · ' + s.critical + ' critical in this tab.</div>';
  }

  function renderTabs() {
    let defs = [["provider", "Provider Compliance"], ["staff", "Staff Compliance"], ["facility", "Facility Compliance"], ["other", "Operational Readiness"]];
    if (CURRENT_USER && CURRENT_USER.tabs) defs = defs.filter(d => CURRENT_USER.tabs.indexOf(d[0]) >= 0);
    const NAV_ICONS = {
      provider: '<path d="M4 21V7l8-4 8 4v14"/><path d="M9 21v-6h6v6"/>',
      staff: '<circle cx="9" cy="7" r="4"/><path d="M2 21v-2a4 4 0 014-4h6a4 4 0 014 4v2"/>',
      facility: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M9 8h6M9 12h6M9 16h4"/>',
      other: '<path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><path d="M14 2v6h6"/>',
    };
    const SHORT = { provider: "Providers", staff: "Staff", facility: "Facilities", other: "Operational Readiness" };
    const t = $("#tabs"); t.innerHTML = "";
    defs.forEach(([k, label]) => {
      const cnt = tabItems(k).length;
      const locked = !UNLOCKED.has(k);
      const b = el("button", "tab" + (state.tab === k ? " active" : "") + (locked ? " locked" : ""));
      b.innerHTML = (locked
          ? '<svg class="lock" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 018 0v4"/></svg>'
          : '<svg class="nav-ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9">' + (NAV_ICONS[k] || "") + '</svg>') +
        (k==='other'?'<span style="white-space:normal;text-align:left;line-height:1.2">Operational Readiness</span>':SHORT[k] || label) + ' <span class="count">' + cnt + '</span>';
      b.onclick = () => {
        if (!UNLOCKED.has(k)) { promptTabCode(k, () => { state.tab = k; state.status = ""; render(); }); return; }
        state.tab = k; state.status = ""; render();
      };
      t.appendChild(b);
    });
  }

  function renderToolbar() {
    const tb = $("#toolbar"); tb.innerHTML = "";
    const cats = [...new Set(tabItems(state.tab).map(categoryMenu))].sort();
    const sorts = [["status", "Status (worst first)"], ["expiry", "Expiry (soonest)"], ["name", "Name (A–Z)"]];
    tb.innerHTML =
      '<div class="search big"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4-4"/></svg>' +
      '<input id="q" type="search" name="sf-' + Math.random().toString(36).slice(2) + '" autocomplete="off" autocorrect="off" spellcheck="false" readonly data-1p-ignore data-lpignore="true" placeholder="Search this tab — provider, document, license #, file name…" value="' + esc(state.search) + '">' +
      '<button id="qClear" class="q-clear" title="Clear search"' + (state.search ? '' : ' style="display:none"') + '>×</button></div>' +
      '<select class="ctrl" id="sortF" title="Sort by">' + sorts.map(([v, lab]) => '<option value="' + v + '"' + ((state.sort || "name") === v ? " selected" : "") + '>Sort: ' + lab + '</option>').join("") + '</select>' +
      '<select class="ctrl" id="catF"><option value="">All categories</option>' + cats.map(c => '<option' + (state.category === c ? " selected" : "") + '>' + esc(c) + '</option>').join("") + '</select>' +
      (state.tab !== "provider" ? (function () { var its = tabItems(state.tab); var fc = function (fac) { var s = {}; its.forEach(function (i) { var f = i.scope === "staff" ? i.facility : i.entity; if (fac === "all" || f === fac) s[i.scope==='staff' ? cardName(i) : i.entityKey] = 1; }); return Object.keys(s).length; }; var facilities = Array.from(new Set([].concat((window.SENTINEL_SEED && window.SENTINEL_SEED.facilities) || [], ["Urgent Care Ennis", "Urgent Care Plano"], its.map(function(i){return i.scope === "staff" ? i.facility : i.entity;}).filter(Boolean)))); if(state.tab==='other') facilities=facilities.filter(n=>fc(n)>0); if(state.tab==='facility') facilities=facilities.filter(n=>!/^Urgent Care (Ennis|Plano)$/i.test(n)); var options = [["all", "All"]].concat(facilities.map(function(f){return [f, f.replace(/^(Urgent Care )/, "UC ").replace(/ ER$/, "")];})); return '<div class="chips" id="facChips">' + options.map(function (o) { return '<button class="chip' + (state.facility === o[0] ? " on" : "") + '" data-f="' + esc(o[0]) + '">' + esc(o[1]) + ' <span class="c">' + fc(o[0]) + '</span></button>'; }).join("") + '</div>'; })() : '') +
      (state.tab === "provider" || state.tab === "staff" ? '<label class="toggle-pill"><input type="checkbox" id="inact"' + (state.showInactive ? " checked" : "") + '> Show inactive</label>' : '') +
      '<div class="spacer" style="flex:1"></div>' +
      '<div class="seg" id="viewSeg">' +
        ['list', 'timeline', 'calendar'].map(v => '<button data-v="' + v + '" class="' + (state.view === v ? "on" : "") + '">' + v.charAt(0).toUpperCase() + v.slice(1) + '</button>').join("") +
      '</div>';
    $("#q").addEventListener("focus", function () { this.removeAttribute("readonly"); }, { once: true });
    $("#q").oninput = e => { state.search = e.target.value; $("#qClear").style.display = e.target.value ? "" : "none"; renderContent(); };
    $("#qClear").onclick = () => { state.search = ""; $("#q").value = ""; $("#qClear").style.display = "none"; renderContent(); $("#q").focus(); };
    $("#sortF").onchange = e => { state.sort = e.target.value; renderContent(); };
    $("#catF").onchange = e => { state.category = e.target.value; renderContent(); };
    if ($("#facChips")) [...$("#facChips").querySelectorAll(".chip")].forEach(b => b.onclick = () => { state.facility = b.dataset.f; renderContent(); });
    if ($("#inact")) $("#inact").onchange = e => { state.showInactive = e.target.checked; render(); };
    [...$("#viewSeg").querySelectorAll("button")].forEach(b => b.onclick = () => {
      state.view = b.dataset.v;
      if (state.view === "calendar") { state.selectMode = false; state.selection.clear(); }
      render();
    });
  }

  function renderQuickViews() {
    const base = tabItems(state.tab);
    const cnt = k => base.filter(i => {
      if (k === "missing") return (i.isFile === false && !i.centralProof);
      if (k === "watch") return isWatched(i.id);
      return computeStatus(i).key === k;
    }).length;
    const wrap = el("div", "quickviews");
    const defs = [["", "All", base.length], ["expired", state.tab === "other" ? "Past due" : "Expired", cnt("expired")], ["urgent", "Urgent", cnt("urgent")], ["critical", "Critical", cnt("critical")],
      ["due", "Upcoming", cnt("due")], ["missing", "Missing proof", cnt("missing")], ["watch", "★ Watching", cnt("watch")]];
    defs.forEach(([k, label, n]) => {
      const b = el("button", "qv" + (state.quickView === k ? " on" : ""), esc(label) + (k && n != null ? ' <span class="n">' + n + '</span>' : ""));
      b.onclick = () => { state.quickView = state.quickView === k ? "" : k; render(); };
      wrap.appendChild(b);
    });
    if (state.view !== "calendar") {
      const sel = el("button", "qv" + (state.selectMode ? " on" : ""), state.selectMode ? "✓ Selecting" : "☑ Select");
      sel.style.marginLeft = "auto";
      sel.onclick = () => { state.selectMode = !state.selectMode; if (!state.selectMode) state.selection.clear(); render(); };
      wrap.appendChild(sel);
    }
    return wrap;
  }

  function renderBulkBar() {
    const bar = el("div", "bulkbar");
    const n = state.selection.size;
    bar.innerHTML = '<b>' + n + ' selected</b><span class="spacer"></span>' +
      '<button id="bAll">Select all shown</button><button id="bWatch">★ Watch</button><button id="bIcs">Calendar</button><button id="bCsv">Export CSV</button><button id="bPrint">Print</button><button id="bClear">Clear</button>';
    bar.querySelector("#bAll").onclick = () => { currentArr().forEach(i => state.selection.add(i.id)); renderContent(); };
    bar.querySelector("#bWatch").onclick = () => { selItems().forEach(i => { if (!isWatched(i.id)) toggleWatch(i.id); }); render(); toast(n + " added to watchlist."); };
    bar.querySelector("#bIcs").onclick = () => { selItems().forEach(exportICS); };
    bar.querySelector("#bCsv").onclick = () => exportCSV(selItems());
    bar.querySelector("#bPrint").onclick = () => { window.print(); };
    bar.querySelector("#bClear").onclick = () => { state.selection.clear(); render(); };
    return bar;
  }
  function selItems() { return DATA.filter(i => state.selection.has(i.id)); }

  function renderContent() {
    const c = $("#content");
    if (!UNLOCKED.has(state.tab)) { c.innerHTML = lockedView(); $("#unlockBtn").onclick = () => promptTabCode(state.tab, render); return; }
    c.innerHTML = "";
    c.appendChild(renderQuickViews());
    if (state.tab==='provider' || state.tab==='staff') {
      if(isAdmin()&&(!state.drill?.length||state._drillTab!==state.tab)){
        if(CLOUD&&!supportingIndexLoaded)c.appendChild(el('p','item-sub',indexNotice));
        const review=peopleReview.filter(x=>x.item.scope===state.tab);
        if(review.length){
          const link=el('button','flow-node','Unassigned records · '+review.length);
          link.onclick=()=>showPeopleReview(review);c.appendChild(link);
        }
      }
      const scanned=tabItems(state.tab).filter(i=>i.supplemental && !i._edited && i.expires);
      if(scanned.length) {
        const note=el('div','item-sub');note.style.cssText='margin:10px 0;line-height:1.5';
        const button=el('button','flow-node','Review scanned dates · '+scanned.length);
        button.onclick=()=>{state.status='';state.quickView='';state.search='';state.category='Scanned dates to verify';state.drill=[];render()};
        note.appendChild(button);note.appendChild(document.createTextNode(' Date alerts include scanned files. Check the original before requesting renewal.'));c.appendChild(note);
      }
    }
    if (state.selectMode) c.appendChild(renderBulkBar());
    const arr = sortItems(applyFilters(tabItems(state.tab)));
    const body = el("div");
    if (state.view === "calendar") renderCalendar(body, arr);
    else if (!arr.length) body.innerHTML = emptyView();
    else if (state.view === "timeline") body.appendChild(renderTimeline(arr));
    else renderHierarchy(body, arr, state.tab);
    c.appendChild(body);
  }

  function lockedView() {
    return '<div class="empty glass" style="padding:60px"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 018 0v4"/></svg>' +
      '<h3>This tab is locked</h3><p>Enter the access code to view ' + state.tab + ' compliance.</p>' +
      '<button class="btn-primary" id="unlockBtn" style="max-width:200px;margin:10px auto 0">Enter code</button></div>';
  }
  function emptyView() {
    return '<div class="empty glass"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4-4"/></svg>' +
      '<h3>No matching items</h3><p>Try clearing the search or status filter.</p></div>';
  }

  function wireGroupCheck(head, items) {
    const gc = head.querySelector(".grp-check"); if (!gc) return;
    const ids = items.map(i => i.id);
    const allSel = ids.length && ids.every(id => state.selection.has(id));
    const someSel = ids.some(id => state.selection.has(id));
    gc.checked = allSel; gc.indeterminate = someSel && !allSel;
    gc.onclick = (e) => { e.stopPropagation(); if (allSel) ids.forEach(id => state.selection.delete(id)); else ids.forEach(id => state.selection.add(id)); renderContent(); };
  }

  // --- Folder structure: 6 credentialing SOP phases (providers) and the
  //     14 State-Readiness sections (facilities). Mirrors the Sentinel\ subfolders.
  //     A category that maps to no bucket falls into the trailing "Other" group. ---
  const SOP_PHASES = [
    ["1. Application & Document Collection", ["CV / Resume", "Initial Application", "Medical Diploma", "Driver's License", "Malpractice / COI Insurance", "ACLS Certification", "ATLS Certification", "BLS Certification", "PALS Certification"]],
    ["2. Primary Source Verification", ["State Medical License", "Medical License Verify (annual)", "Individual DEA Registration", "DEA Verify (annual)", "Board Certification", "NPI Verification"]],
    ["3. Background & Compliance Review", ["NPDB Query (2 yrs)", "OIG / SAM Exclusion Check", "Peer References"]],
    ["4. Medical Staff Review", ["Delineation of Privileges (DOP)"]],
    ["5. Payer Enrollment & Facility Setup", ["TSCA Documents"]],
    ["6. Approval & Ongoing Monitoring", ["CME (20 hrs / 2 yrs)", "Influenza Vaccination", "TB Screening"]],
  ];
  const STATE_SECTIONS = [
    ["01. Licensing & Regulatory Compliance", ["Certificate of Occupancy", "Facility License", "DEA for Facility License", "DEA Power of Attorney", "NPI for Facility", "EIN for Facility"]],
    ["02. Personnel Files & Credentialing", []],
    ["03. Medical Staff Services", []],
    ["04. Patient Care & Clinical Documentation", []],
    ["05. Medication Management", ["Pharmacy License", "Consultant Pharmacist License", "Consultant Pharmacist Agreement"]],
    ["06. Crash Cart & Emergency Equipment", []],
    ["07. Infection Prevention & Control", []],
    ["08. Laboratory Services", ["CLIA", "COLA", "API COP"]],
    ["09. Radiology Services", ["Certificate of X-Ray Registration"]],
    ["10. Quality Improvement Program", []],
    ["11. Environment of Care", []],
    ["12. Emergency Preparedness", []],
    ["13. Patient Rights & Compliance", []],
    ["14. Daily Readiness Walkthrough", []],
  ];
  const PHASE_OF = {}; SOP_PHASES.forEach(([, cats], i) => cats.forEach(cat => PHASE_OF[cat] = i));
  const SECTION_OF = {}; STATE_SECTIONS.forEach(([, cats], i) => cats.forEach(cat => SECTION_OF[cat] = i));

  // --- UI/UX helpers: compliance ring, animated counters, section jump-nav ---
  let kpiAnimated = false;
  function miniRing(score) {
    const r = 15, c = 2 * Math.PI * r, off = c * (1 - score / 100);
    const col = score >= 85 ? "var(--st-good)" : score >= 60 ? "var(--st-due)" : "var(--st-critical)";
    return '<div class="ring-mini" title="Compliance score ' + score + '%">' +
      '<svg width="42" height="42" viewBox="0 0 40 40"><circle cx="20" cy="20" r="15" fill="none" stroke="var(--hair)" stroke-width="4"/>' +
      '<circle class="ring-fill" cx="20" cy="20" r="15" fill="none" stroke="' + col + '" stroke-width="4" stroke-linecap="round" transform="rotate(-90 20 20)" stroke-dasharray="' + c.toFixed(1) + '" stroke-dashoffset="' + off.toFixed(1) + '" style="--circ:' + c.toFixed(1) + '"/></svg>' +
      '<span class="ring-num" style="color:' + col + '">' + score + '</span></div>';
  }
  function phaseId(key) { return "ph-" + String(key).replace(/[^a-z0-9]+/gi, "-").toLowerCase(); }
  function jumpToPhase(key) {
    state.openPhases[key] = true; renderContent();
    requestAnimationFrame(() => { const e = document.getElementById(phaseId(key)); if (e) e.scrollIntoView({ behavior: "smooth", block: "center" }); });
  }
  function countUp(node, to) {
    const dur = 750, t0 = Date.now();
    node.textContent = "0";
    (function step() { const p = Math.min(1, (Date.now() - t0) / dur); node.textContent = Math.round(to * (1 - Math.pow(1 - p, 3))); if (p < 1) requestAnimationFrame(step); })();
  }

  // Render rows under COLLAPSIBLE sub-headings (dropdowns), in fixed order. Each section
  // shows its count + status pills even while collapsed, so nothing is hidden at a glance;
  // empty sections are greyed and non-clickable so the full taxonomy stays visible.
  function appendBucketed(body, items, order, ofMap, otherLabel, groupKey) {
    if (!state.openPhases) state.openPhases = {};
    const buckets = order.map(() => []);
    const extra = [];
    items.forEach(it => {
      // Honor an explicit phaseIdx (set by the gap-fill scanner) so supplemental files
      // bucket under their folder section even though their category is just the filename.
      let i = (typeof it.phaseIdx === "number") ? it.phaseIdx : ofMap[it.category];
      if (i == null || i >= order.length) extra.push(it); else buckets[i].push(it);
    });
    const sections = order.map(([label], i) => ({ label, list: buckets[i] }));
    if (extra.length) sections.push({ label: otherLabel || "Other", list: extra });
    const worstOf = list => list.map(i => computeStatus(i).key).sort((a, b) => STATUS_RANK[a] - STATUS_RANK[b])[0];

    // sticky jump-nav across the sections that actually hold documents
    const filled = sections.filter(s => s.list.length);
    if (filled.length > 1) {
      const nav = el("div", "sec-nav");
      filled.forEach(s => {
        const key = (groupKey || "") + "||" + s.label;
        const chip = el("button", "sec-chip wb-" + worstOf(s.list));
        chip.innerHTML = '<span class="dot"></span>' + esc(s.label.replace(/\.$/, "")) + '<span class="sec-chip-n">' + s.list.length + '</span>';
        chip.onclick = (e) => { e.stopPropagation(); jumpToPhase(key); };
        nav.appendChild(chip);
      });
      body.appendChild(nav);
    }

    sections.forEach(({ label, list }) => {
      const n = list.length;
      const key = (groupKey || "") + "||" + label;
      const open = n ? !!state.openPhases[key] : false;
      const gs = n ? statsFor(list) : null;
      const worst = n ? worstOf(list) : "";
      const pills = gs ? ["expired", "urgent", "critical", "due"].filter(k => gs[k])
        .map(k => '<span class="pill s-' + k + '">' + gs[k] + " " + k + '</span>').join("") : "";
      const h = el("div", "phase-head" + (n ? " has-items wb-" + worst : " empty") + (open ? " open" : ""));
      if (n) h.id = phaseId(key);
      h.innerHTML =
        '<svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>' +
        '<span class="phase-name">' + esc(label) + '</span>' +
        '<span class="phase-line"></span>' +
        '<span class="phase-pills">' + pills + '</span>' +
        '<span class="phase-count">' + n + '</span>';
      if (n) h.onclick = () => { state.openPhases[key] = !open; renderContent(); };
      body.appendChild(h);
      const pb = el("div", "phase-body" + (open ? " open" : ""));
      sortItems(list).forEach(it => pb.appendChild(itemRow(it)));
      body.appendChild(pb);
    });
  }

  // grouped (provider / other-by-facility)
  function renderGrouped(c, arr, key, isProvider) {
    const groups = {};
    arr.forEach(i => { (groups[i[key]] = groups[i[key]] || []).push(i); });
    Object.keys(groups).sort().forEach((name, gi) => {
      const items = groups[name];
      const gs = statsFor(items);
      const worst = items.map(i => computeStatus(i).key).sort((a, b) => STATUS_RANK[a] - STATUS_RANK[b])[0];
      const open = state.openGroups[name];
      const g = el("div", "group glass" + (open ? " open" : ""));
      const initials = name.split(/\s+/).map(w => w[0]).slice(0, 2).join("").toUpperCase();
      const pills = ["expired", "urgent", "critical", "due"].filter(k => gs[k]).map(k => '<span class="pill s-' + k + '">' + gs[k] + ' ' + k + '</span>').join("");
      const inactiveTag = (isProvider && items[0].active === false) ? ' <span class="pill s-pending">inactive</span>' : "";
      const rosterNote = items[0].rosterNote ? ' <span class="pill s-pending">' + esc(items[0].rosterNote) + '</span>' : "";
      const isTest = items[0].entityKey === "aijaz-imad";
      const testTag = isTest ? ' <span class="pill s-good" style="background:#16a34a;color:#fff">TEST</span>' : "";
      const head = el("div", "group-head" + ((!isProvider || isTest) ? " green" : ""));
      head.innerHTML = (state.selectMode ? '<input type="checkbox" class="row-check grp-check" title="Select all items in this group">' : "") +
        (isProvider ? providerAvatar(name, items, "avatar") : '<div class="avatar" style="background:linear-gradient(135deg,#6366f1,#4f46e5)"><svg style="width:20px;height:20px" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2">' + ICONS.building + '</svg></div>') +
        '<div><div class="g-name"><span style="opacity:.55">' + (gi + 1) + '.</span> ' + esc(name) + testTag + inactiveTag + rosterNote + '</div><div class="g-meta">' + items.length + ' tracked items · health ' + gs.score + '</div></div>' +
        '<div class="mini-stats">' + miniRing(gs.score) + pills + (isProvider ? '<button class="icon-btn profile-btn" title="Full credentialing profile in one table" style="padding:5px 10px">👤 Profile</button><button class="icon-btn portal-btn" title="Create a private provider link" style="padding:5px 10px">🔗 Private portal</button><button class="icon-btn pemail-btn" title="Email this provider (to their email)" style="padding:5px 10px">✉ Email provider</button><button class="icon-btn binder-btn" title="Print survey-ready binder" style="padding:5px 10px">🗂 Binder</button>' : '<button class="icon-btn gemail-btn" title="Email me this group\'s report" style="padding:5px 10px">✉ Email</button>') + '<span class="worst-dot bg-' + worst + '"></span></div>' +
        '<svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" style="width:20px;height:20px"><path d="M9 6l6 6-6 6"/></svg>';
      head.onclick = () => { state.openGroups[name] = !open; renderContent(); };
      g.appendChild(head);
      const prb = head.querySelector(".profile-btn"); if (prb) prb.onclick = (e) => { e.stopPropagation(); openProviderProfile(items[0].entityKey, name); };
      const pob = head.querySelector(".portal-btn"); if (pob) pob.onclick = (e) => { e.stopPropagation(); openProviderPortal(items[0].entityKey, name); };
      const bb = head.querySelector(".binder-btn"); if (bb) bb.onclick = (e) => { e.stopPropagation(); printBinder(name); };
      const peb = head.querySelector(".pemail-btn"); if (peb) peb.onclick = (e) => { e.stopPropagation(); openEmailTemplate(items[0]); };
      const geb = head.querySelector(".gemail-btn"); if (geb) geb.onclick = (e) => { e.stopPropagation(); emailGroupToSelf(name, items); };
      wireGroupCheck(head, items);
      const body = el("div", "group-body");
      if (isProvider) appendBucketed(body, items, SOP_PHASES, PHASE_OF, "Other documents", name);
      else sortItems(items).forEach(it => body.appendChild(itemRow(it)));
      g.appendChild(body);
      c.appendChild(g);
    });
  }

  function renderFacility(c, arr) {
    const knownFacilities = [...new Set(arr.map(i=>i.entity).filter(Boolean))];
    const facs = state.facility === "all" ? knownFacilities : [state.facility];
    const sel = el("div", "fac-selector");
    ["all"].concat(knownFacilities).forEach(f => {
      const chip = el("button", "fac-chip" + (state.facility === f ? " on" : ""), f === "all" ? "All facilities" : esc(f));
      chip.onclick = () => { state.facility = f; renderContent(); };
      sel.appendChild(chip);
    });
    c.appendChild(sel);
    facs.forEach((f, fi) => {
      const items = arr.filter(i => i.entity === f);
      if (!items.length) {
        const emptyCard = el("div", "group glass open");
        const emptyHead = el("div", "group-head green"); emptyHead.style.cursor = "default";
        emptyHead.innerHTML = '<div class="avatar"><svg style="width:20px;height:20px" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2">' + ICONS.building + '</svg></div>' +
          '<div><div class="g-name"><span style="opacity:.55">' + (fi + 1) + '.</span> ' + esc(f) + '</div><div class="g-meta">0 tracked facility documents</div></div>';
        const emptyBody = el("div", "group-body");
        emptyBody.innerHTML = '<div class="empty" style="padding:28px"><h3>Ready for facility documents</h3><p>New State Requirements files for this location will appear here automatically after the office sync runs.</p></div>';
        emptyCard.appendChild(emptyHead); emptyCard.appendChild(emptyBody); c.appendChild(emptyCard);
        return;
      }
      const gs = statsFor(items);
      const card = el("div", "group glass open");
      const head = el("div", "group-head green"); head.style.cursor = "default";
      head.innerHTML = (state.selectMode ? '<input type="checkbox" class="row-check grp-check" title="Select all in this facility">' : "") +
        '<div class="avatar"><svg style="width:20px;height:20px" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2">' + ICONS.building + '</svg></div>' +
        '<div><div class="g-name"><span style="opacity:.55">' + (fi + 1) + '.</span> ' + esc(f) + '</div><div class="g-meta">' + items.length + ' licenses & certificates · health ' + gs.score + '</div></div>' +
        '<div class="mini-stats">' + miniRing(gs.score) + ["expired", "urgent", "critical", "due"].filter(k => gs[k]).map(k => '<span class="pill s-' + k + '">' + gs[k] + ' ' + k + '</span>').join("") + '<button class="icon-btn gemail-btn" title="Email me this facility\'s report" style="padding:5px 10px">✉ Email</button><button class="icon-btn binder-btn" title="Print survey-ready binder" style="padding:5px 10px">🗂 Binder</button></div>';
      const bb = head.querySelector(".binder-btn"); if (bb) bb.onclick = (e) => { e.stopPropagation(); printBinder(f); };
      const ge = head.querySelector(".gemail-btn"); if (ge) ge.onclick = (e) => { e.stopPropagation(); emailGroupToSelf(f, items); };
      wireGroupCheck(head, items);
      card.appendChild(head);
      const body = el("div", "group-body");
      appendBucketed(body, items, STATE_SECTIONS, SECTION_OF, "Other licenses", f);
      card.appendChild(body);
      c.appendChild(card);
    });
  }

  // ===== Flip hierarchy: square tiles, drill-down (entity -> section -> docs) =====
  function subgroupsFor(tab) {
    if (tab === "provider") return { order: SOP_PHASES, of: PHASE_OF, other: "Other documents" };
    if (tab === "facility") return { order: STATE_SECTIONS, of: SECTION_OF, other: "Other licenses" };
    return null;
  }
  function navigate(drill) { state.drill = drill; state._flip = true; renderContent(); }
  function worstKey(items) { return items.map(i => computeStatus(i).key).sort((a, b) => STATUS_RANK[a] - STATUS_RANK[b])[0] || "none"; }
  function earliestExp(items) { return Math.min.apply(null, items.map(i => i.expires ? parseD(i.expires) : Infinity).concat(Infinity)); }
  function sortDocs(list) {
    const by = state.sort || "name";
    if (by === "name") return list.slice().sort((a, b) => (a.category || "").localeCompare(b.category || ""));
    if (by === "expiry") return list.slice().sort((a, b) => (a.expires ? parseD(a.expires) : Infinity) - (b.expires ? parseD(b.expires) : Infinity));
    return sortItems(list);
  }
  function sortedEntityNames(groups) {
    const by = state.sort || "name", names = Object.keys(groups);
    if (by === "name") return names.sort((a, b) => a.localeCompare(b));
    if (by === "expiry") return names.sort((a, b) => earliestExp(groups[a]) - earliestExp(groups[b]));
    return names.sort((a, b) => (STATUS_RANK[worstKey(groups[a])] - STATUS_RANK[worstKey(groups[b])]) || a.localeCompare(b));
  }
  function initials(name) { return name.split(/\s+/).map(w => w[0]).slice(0, 2).join("").toUpperCase(); }
function photoLike(i) {
  if(!i||i.scope!=='provider'||!i.isFile||!i.fileLink)return false;
  let path=String(i.fileLink).split(/[?#]/)[0];
  try{path=decodeURIComponent(path)}catch(_){return false}
  const name=path.split('/').pop().replace(/[_-]/g,' ');
  return !/outlook.files|thumbnail|passport|driver.?s? license|do not use|photo id|photo identification|badge id|waiver|release|consent/i.test(path.replace(/[_-]/g,' ')) && /\b(photo|headshot|portrait|picture)\b/i.test(name) && /\.(pdf|png|jpe?g|webp)$/i.test(name);
}
  function providerPhotoItem(items){
    const key=items?.[0]?.entityKey;
    if(!key)return null;
    return items.find(photoLike)||DATA.find(i=>i.entityKey===key&&photoLike(i))||referenceFiles.map(r=>r.item).find(i=>i.entityKey===key&&photoLike(i));
  }
  function providerPhotoUrl(entityKey) { return "/api/provider?photo=1&e=" + encodeURIComponent(entityKey || ""); }
  function providerAvatar(name, items, className) {
    const fallback = esc(initials(name));
    let photo = providerPhotoItem(items) || LIVE_SUPP.find(i=>items[0]?.entityKey&&i.entityKey===items[0].entityKey&&photoLike(i));
    if(!photo && /\sDO$/i.test(name) && items[0]?.scope==='provider'){
      const clean=s=>String(s||'').trim().replace(/\s+/g,' ').toLowerCase();
      const base=clean(name).replace(/ do$/,'');
      const keys=new Set(DATA.filter(i=>i.scope==='provider'&&i.active!==false&&clean(i.entity).replace(/ do$/,'')===base).map(i=>i.entityKey));
      const matches=LIVE_SUPP.filter(i=>{
        if(!photoLike(i)||!i.entityKey||clean(i.entity)!==base)return false;
        try{return decodeURIComponent(i.fileLink).toLowerCase().includes('/provider/'+base+'/')}catch(_){return false}
      });
      if(keys.size===1 && new Set(matches.map(i=>i.entityKey)).size===1 && String(items[0].entityKey).replace(/(^|-)do(-|$)/i,'-').replace(/^-|-$/g,'')===matches[0].entityKey)photo=matches[0];
    }
    return '<div class="' + className + '"><span>' + fallback + '</span>' +
      (photo ? '<img src="' + esc(providerPhotoUrl(photo.entityKey)) + '" alt="" onerror="this.style.display=\'none\'">' : '') + '</div>';
  }

  // open a proof file straight in the Microsoft 365 (Office/Outlook) web viewer
  function fileViewerUrl(it) {
    let raw = it.fileLink || "";
    if (CLOUD && it.isFile && raw.indexOf("../") === 0 && !/^https?:/i.test(raw)) raw = sharePointLink(raw);
    if (!/^https?:/i.test(raw)) return null;
    return raw + (raw.indexOf("?") >= 0 ? "&" : "?") + "web=1";
  }
  function openFile(it) { const u = fileViewerUrl(it); if (u) window.open(u, "_blank", "noopener"); else openDrawer(it, false); }

  function entityTile(name, items, tab, serial) {
    if (!items.length) {
      const t = el("div", "tile tile-entity");
      t.innerHTML = '<span class="badge b-prog">Not assessed</span><div class="c-name">' + esc(name) + '</div><div class="tile-meta">No facility documents imported yet. Readiness is unknown.</div>';
      t.onclick = () => navigate([name]);
      return t;
    }
    const gs = statsFor(items);
    const isPeople = tab === "provider" || tab === "staff";
    const total = items.length;
    const onFile = items.filter(i => i.isFile || i.centralProof).length;
    const exp = gs.expired || 0, crit = gs.critical + gs.urgent, due = gs.due || 0;
    const docsPct = total ? Math.round(onFile / total * 100) : 0;
    const validPct = total ? Math.round((gs.good+gs.permanent) / total * 100) : 0;
    const urgent = exp + crit;
    const badge = exp ? ["expired","b-act"] : gs.urgent ? ["urgent","b-act"] : crit ? ["critical","b-act"] : due ? ["upcoming","b-prog"] : ["review dates","b-prog"];
    const barc = p => p < 40 ? "f-amber" : (p < 80 ? "f-pri" : "f-green");
    const icon = tab === "provider" ? providerAvatar(name, items, "c-ic")
      : isPeople ? '<div class="c-ic">' + esc(initials(name)) + '</div>'
      : '<div class="c-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M9 8h6M9 12h6M9 16h4"/></svg></div>';
    const test = items[0] && items[0].entityKey === "aijaz-imad" ? ' <span class="badge b-ready" style="margin-left:6px">TEST</span>' : "";
    const t = el("div", "tile tile-entity");
    t.innerHTML =
      '<div class="c-top">' + icon + (serial ? '<span class="c-sn">#' + serial + '</span>' : '') + '<span class="badge ' + badge[1] + '">' + badge[0] + '</span></div>' +
      '<div class="c-name">' + esc(name) + test + '</div>' +
      '<div class="prow"><div class="prow-h"><span>Documents on file</span><b>' + docsPct + '%</b></div><div class="bar"><i class="' + barc(docsPct) + '" style="width:' + docsPct + '%"></i></div></div>' +
      '<div class="prow"><div class="prow-h"><span>Good or permanent</span><b>' + validPct + '%</b></div><div class="bar"><i class="' + barc(validPct) + '" style="width:' + validPct + '%"></i></div></div>' +
      '<div class="c-foot"><span class="l">' + total + ' items · ' + onFile + ' on file</span>' + (urgent ? '<span class="w">⚠ ' + urgent + ' expiring</span>' : '') + '</div>';
    t.onclick = () => navigate([name]);
    return t;
  }
  function sectionTile(label, items, entity) {
    const n = items.length;
    const gs = n ? statsFor(items) : null;
    const num = (label.match(/^\d+/) || [""])[0];
    const nameOnly = label.replace(/^\d+\.\s*/, "");
    const onFile = items.filter(i => i.isFile || i.centralProof).length;
    const pct = n ? Math.round(onFile / n * 100) : 0;
    const barc = p => p < 40 ? "f-amber" : (p < 80 ? "f-pri" : "f-green");
    const badge = !n ? null : (gs.expired ? ["action needed", "b-act"] : ((gs.urgent || gs.critical || gs.due) ? ["in progress", "b-prog"] : ["review dates", "b-prog"]));
    const t = el("div", "tile tile-entity sec" + (n ? "" : " empty"));
    t.innerHTML =
      '<div class="c-top"><div class="c-ic">' + (num || "•") + '</div>' + (badge ? '<span class="badge ' + badge[1] + '">' + badge[0] + '</span>' : '') + '</div>' +
      '<div class="c-name">' + esc(nameOnly) + '</div>' +
      (n ? '<div class="prow"><div class="prow-h"><span>Documents on file</span><b>' + pct + '%</b></div><div class="bar"><i class="' + barc(pct) + '" style="width:' + pct + '%"></i></div></div>' : '') +
      '<div class="c-foot"><span class="l">' + (n ? onFile + ' of ' + n + ' on file' : 'No items yet') + '</span>' + (gs && gs.expired ? '<span class="w">⚠ ' + gs.expired + (state.tab==='other' ? ' past due</span>' : ' expired</span>') : '') + '</div>';
    if (n) {
      t.onclick = () => navigate([entity, label]);
    } else t.classList.add("disabled");
    return t;
  }
  function docTile(it, showEntity) {
    const s = computeStatus(it);
    const base = [it.authority, it.number ? "#" + it.number : ""].filter(Boolean).join(" · ");
    const sub = showEntity ? (it.entity + (base ? " · " + base : "")) : base;
    const bmap = { expired: ["expired", "b-act"], urgent: ["urgent", "b-act"], critical: ["critical", "b-act"], due: ["upcoming", "b-prog"], good: ["valid", "b-ready"], permanent: ["on file", "b-ready"], recurring: ["recurring", "b-prog"], pending: ["pending", "b-prog"], none: ["—", "b-prog"] };
    // A dated record (meeting minutes, an inspection report, an "as of" snapshot) reads as the
    // record it is, dated, rather than borrowing the vocabulary of a credential.
    if(it.scope==='other') bmap.expired=['past due','b-act'];
    if(!it.isFile && !it.centralProof) {bmap.permanent=['verify proof','b-prog'];bmap.good=['verify proof','b-prog']}
    const badge = it.datedRecord ? [it.archivedCopy ? "superseded" : "record", "b-ready"] : (bmap[s.key] || [s.label, "b-prog"]);
    if((it.scope==='provider'||it.scope==='staff') && it.supplemental && !it._edited && it.expires) {badge[0]='verify date';badge[1]='b-prog'}
    const proof = it.isFile ? '<span class="proof-badge has">📄 Proof</span>'
      : (it.centralProof ? '<span class="proof-badge has" title="Covered by a carrier-level policy from the COI roster">🛡 Via roster</span>'
      : (it.isFile === false ? '<span class="proof-badge no">⚠ No proof</span>' : ""));
    const mail = '<button class="tile-mail" title="Email me this item" aria-label="Email me this item">✉</button>';
    const t = el("div", "tile tile-entity doc" + (it.supplemental ? " supp" : ""));
    t.innerHTML =
      '<div class="c-top"><div class="c-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div><span class="badge ' + badge[1] + '">' + badge[0] + '</span></div>' +
      '<div class="c-name">' + esc(it.category) + '</div>' +
      (sub ? '<div class="doc-sub">' + esc(sub) + '</div>' : '') +
      '<div class="c-foot"><span class="l">' + (it.expires ? fmtD(it.expires)
        : (it.recordDate ? (it.archivedCopy ? "was " : "") + fmtD(it.recordDate)
        : (it.permanent ? "No expiry" : ((it.isFile === false && !it.centralProof) ? "Awaiting upload" : "—")))) + '</span><span class="doc-fr">' + proof + mail + '</span></div>';
    const mb = t.querySelector(".tile-mail"); if (mb) mb.onclick = (e) => { e.stopPropagation(); emailGroupToSelf(it.entity + " — " + it.category, [it]); };
    t.onclick = () => openDrawer(it, false);
    return t;
  }
  function entityHeader(name, items, tab) {
    const gs = statsFor(items);
    const isProv = tab === "provider";
    const wrap = el("div", "ent-head glass");
    wrap.innerHTML = (isProv ? providerAvatar(name, items, "ent-ic") : '<div class="ent-ic"><svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2" style="width:20px;height:20px">' + ICONS.building + '</svg></div>') +
      '<div class="ent-info"><div class="ent-nm">' + esc(name) + '</div><div class="ent-meta">' + items.length + ' tracked items</div></div>' +
      '<div class="ent-actions">' + (isProv
        ? '<button class="icon-btn" data-a="profile" title="Full credentialing profile in one table">👤 Profile</button><button class="icon-btn" data-a="portal">🔗 Private portal</button><button class="icon-btn" data-a="pemail">✉ Email provider</button><button class="icon-btn" data-a="binder">🗂 Binder</button>' +
          (isAdmin() ? '<button class="icon-btn" data-a="import" title="Copy documents from another OneDrive folder into this provider&#39;s Sentinel folder">📥 Import documents</button><button class="icon-btn" data-a="inact" title="Move to Inactive Providers (keeps the row, marks inactive)">📦 Mark inactive</button><button class="icon-btn danger" data-a="delprov" title="Permanently delete from the roster (recoverable from Recycle bin)">🗑 Delete</button>' : "")
        : '<button class="icon-btn" data-a="email">✉ Email</button><button class="icon-btn" data-a="binder">🗂 Binder</button>') +
      ((tab === "provider" || tab === "staff") ? '<button class="icon-btn" data-a="onboard">📋 Onboarding</button>' : '') + '</div>';
    const it0 = items.find(i=>i.entity===name && !i.supplemental) || items[0] || {};
    const bind = (a, fn) => { const b = wrap.querySelector('[data-a="' + a + '"]'); if (b) b.onclick = fn; };
    bind("profile", () => openProviderProfile(it0.entityKey, name));
    bind("portal", () => openProviderPortal(it0.entityKey, name));
    bind("import", () => openImportDocs(it0.entityKey, name));
    bind("pemail", () => openEmailTemplate(it0));
    bind("binder", () => printBinder(name,tab));
    bind("email", () => emailGroupToSelf(name, items));
    bind("inact", () => removeProviderFromRoster(name, it0.entityKey));    // moves to Inactive sheet
    bind("delprov", () => deleteProviderHard(name, it0.entityKey));         // hard delete + trash
    bind("onboard", () => openOnboarding(it0.entityKey, name));
    return wrap;
  }

  // Create a short-lived, private self-service link. The provider sees only their own checklist
  // and can upload renewals straight into their organized SharePoint folder.
  function openProviderPortal(entityKey, name) {
    openModal("Private portal — " + esc(name), '<div class="loading" style="padding:28px"><div class="spinner"></div>Creating a private link…</div>');
    fetch("/api/provider?issue=1", {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ entityKey: entityKey }),
    }).then(async r => {
      const d = await r.json().catch(() => ({}));
      if (!r.ok || !d.ok) throw new Error(d.error || "Could not create the link");
      const url = location.origin + d.path;
      openModal("Private portal — " + esc(name),
        '<div class="item-sub" style="margin-bottom:10px">Send this link only to <b>' + esc(name) +
        '</b>. It opens their own document list and expires in <b>7 days</b>.</div>' +
        '<input id="providerPortalUrl" readonly value="' + esc(url) + '" style="width:100%;padding:11px;border-radius:9px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)">' +
        '<div class="drawer-actions" style="border:0;padding:12px 0 0"><button class="save" id="copyProviderPortal">Copy private link</button><button id="openProviderPortal">Open portal</button></div>' +
        '<div class="item-sub" id="providerPortalMsg" style="margin-top:8px">Anyone with this link can view and upload documents for this provider until it expires.</div>');
      const input = $("#providerPortalUrl"), msg = $("#providerPortalMsg");
      $("#copyProviderPortal").onclick = async () => {
        try { await navigator.clipboard.writeText(url); }
        catch (e) { input.select(); document.execCommand("copy"); }
        msg.textContent = "Private link copied.";
      };
      $("#openProviderPortal").onclick = () => window.open(url, "_blank", "noopener,noreferrer");
    }).catch(e => openModal("Private portal — " + esc(name), '<div class="empty" style="padding:28px"><h3>Link could not be created</h3><p>' + esc(e.message || e) + '</p></div>'));
  }

  // ================= PROVIDER PROFILE =================
  // Renders WCGTX's own "Physician Profile" form (the HR + Credentialing
  // internal review sheet) for one provider, filled in from the tracked roster data.
  // Layout, section order, wording and the checkbox/decision blocks follow that document.
  //
  // Fields the roster genuinely does not hold (degree, phone, employer/group) are shown as
  // "not tracked" rather than guessed at — this is a screening record, so an invented value is
  // worse than an obvious blank.

  // Primary-source and background screening rows, in the document's order.
  //   verify = the category holding the primary-source CHECK (drives the status)
  //   doc    = the category holding the underlying certificate/document
  const PQ_SCREEN = [
    { check: "DEA registration", source: "DEA Diversion Control Division", verify: "DEA Verify (annual)", doc: "Individual DEA Registration", ok: "VERIFIED", detail: "Exp" },
    { check: "Texas medical license", source: "Texas Medical Board", verify: "Medical License Verify (annual)", doc: "State Medical License", ok: "VERIFIED / ACTIVE", detail: "Exp" },
    { check: "NPDB query", source: "National Practitioner Data Bank", verify: "NPDB Query (2 yrs)", ok: "CLEAR", detail: "Next query due" },
    { check: "OIG exclusion check", source: "OIG LEIE", verify: "OIG / SAM Exclusion Check", ok: "CLEAR", detail: "Next due" },
    { check: "NPI record", source: "NPI Registry / NPPES", verify: "NPI Verification", ok: "VERIFIED / CLEAR", detail: "NPI" },
    { check: "Professional peer references", source: "Required references received", doc: "Peer References", ok: "GOOD", detail: "On file" },
    { check: "Malpractice history", source: "Attestation / claims review", doc: "Malpractice / COI Insurance", ok: "NO CLAIMS", detail: "As of" },
  ];
  const PQ_CERTS = [["ACLS", "ACLS Certification"], ["ATLS", "ATLS Certification"], ["PALS", "PALS Certification"], ["BLS", "BLS Certification"]];
  // Board code -> the specialty checkbox on the form. Codes come from the roster's
  // "Board Certified" column (ABEM/ABFM/ABIM plus osteopathic equivalents and others).
  const PQ_BOARDS = [
    ["EMERGENCY MEDICINE", /\b(abem|aobem)\b/i],
    ["INTERNAL MEDICINE", /\b(abim|aobim)\b/i],
    ["FAMILY MEDICINE", /\b(abfm|aafp)\b/i],
  ];

  function pfFileName(it) {
    if (!it) return "";
    if (it.uploadName) return it.uploadName;
    try { return decodeURIComponent(String(it.fileLink || "").split("/").pop() || ""); } catch (e) { return String(it.fileLink || ""); }
  }
  // Pick the most useful item per category for this provider (prefer one with a file / a date).
  function pqIndex(entityKey) {
    const mine = DATA.filter(i => i.scope === "provider" && i.entityKey === entityKey);
    const by = {};
    const score = x => (x.isFile ? 2 : 0) + (x.expires ? 1 : 0) + (x.permanent ? 1 : 0);
    mine.forEach(i => { const p = by[i.category]; if (!p || score(i) > score(p)) by[i.category] = i; });
    return { mine, by };
  }
  // One screening row's outcome. "ok" means the check is done and not lapsed.
  function pqState(it) {
    if (!it) return { key: "none", label: "NOT DONE", ok: false };
    const st = computeStatus(it);
    if (st.key === "expired") return { key: "expired", label: "EXPIRED", ok: false, st };
    if (st.key === "pending") return { key: "none", label: "OUTSTANDING", ok: false, st };
    if (!it.expires && !it.permanent && !it.isFile && !it.docStatus) return { key: "none", label: "NOT DONE", ok: false, st };
    if (["urgent","critical","due"].includes(st.key)) return { key: st.key, label: st.label.toUpperCase(), ok: true, st };
    return { key: "ok", label: "", ok: true, st };
  }
  function pqBox(on, label) {
    return '<span class="pq-box' + (on ? " on" : "") + '">' + (on ? "☑" : "☐") + " " + esc(label) + '</span>';
  }
  function pqStyles() {
    if ($("#pqStyles")) return;
    const s = document.createElement("style"); s.id = "pqStyles";
    s.textContent =
      '.pq{font-size:12.5px;color:var(--ink,#0f172a)}' +
      '.pq-band{background:var(--accent,#0f766e);color:#fff;border-radius:10px;padding:12px 15px;margin-bottom:4px}' +
      '.pq-band .t1{font-size:11px;font-weight:800;letter-spacing:.16em;opacity:.85}' +
      '.pq-band .t2{font-size:17px;font-weight:800;letter-spacing:.03em;margin-top:2px}' +
      '.pq-band .t3{font-size:10.5px;font-weight:700;letter-spacing:.1em;opacity:.85;margin-top:3px}' +
      '.pq-sub{font-size:11px;color:var(--ink-2,#64748b);margin:6px 0 14px}' +
      '.pq-h{font-size:10.5px;font-weight:800;letter-spacing:.11em;text-transform:uppercase;color:var(--ink-2,#475569);' +
      'border-bottom:2px solid var(--accent,#0f766e);padding-bottom:5px;margin:18px 0 9px}' +
      '.pq-id{display:grid;grid-template-columns:118px 1fr 1fr;gap:9px;align-items:start}' +
      '.pq-photo{border:1px dashed var(--hair,#cbd5e1);border-radius:9px;height:132px;display:flex;flex-direction:column;' +
      'align-items:center;justify-content:center;text-align:center;font-size:9.5px;font-weight:800;letter-spacing:.07em;' +
      'color:var(--ink-3,#94a3b8);padding:6px;gap:5px;overflow:hidden;position:relative}' +
      '.pq-photo img{width:100%;height:100%;object-fit:cover;border-radius:6px;display:block}' +
      '.pq-photo .photo-tag{position:absolute;left:7px;bottom:7px;background:rgba(255,255,255,.9);color:var(--st-good,#047857);border-radius:999px;padding:3px 7px;letter-spacing:0}' +
      '.pq-f{border:1px solid var(--hair,#e2e8f0);border-radius:8px;padding:7px 9px;background:var(--surface-solid,#fff)}' +
      '.pq-f .k{font-size:9.5px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:var(--ink-3,#94a3b8)}' +
      '.pq-f .v{font-size:13px;font-weight:650;margin-top:2px;word-break:break-word}' +
      '.pq-f .v.na{color:var(--ink-3,#94a3b8);font-weight:600;font-style:italic}' +
      '.pq-cols2{display:grid;grid-template-columns:1fr 1fr;gap:9px}' +
      '.pq-box{display:inline-block;border:1px solid var(--hair,#e2e8f0);border-radius:7px;padding:6px 10px;font-size:11.5px;' +
      'font-weight:800;letter-spacing:.03em;color:var(--ink-2,#64748b);background:var(--surface-solid,#fff);white-space:nowrap}' +
      '.pq-box.on{color:var(--st-good,#047857);border-color:var(--st-good,#047857);background:var(--st-good-bg,#ecfdf5)}' +
      '.pq-row{display:flex;gap:7px;flex-wrap:wrap}' +
      '.pq-t{width:100%;border-collapse:collapse}' +
      '.pq-t th{font-size:9.5px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:var(--ink-3,#94a3b8);' +
      'text-align:left;padding:6px 9px;border-bottom:1px solid var(--hair,#e2e8f0)}' +
      '.pq-t td{padding:8px 9px;border-bottom:1px solid var(--hair,#eef2f7);vertical-align:middle;font-size:12.5px}' +
      '.pq-t td.c{font-weight:650}' +
      '.pq-t td.s{color:var(--ink-2,#64748b);font-size:11.5px}' +
      '.pq-t tr.bad td{background:var(--st-expired-bg,rgba(220,38,38,.05))}' +
      '.pq-st{display:inline-block;padding:3px 8px;border-radius:999px;font-size:10px;font-weight:800;letter-spacing:.04em;' +
      'border-width:1px;border-style:solid;white-space:nowrap}' +
      '.pq-st.none{color:var(--ink-2,#64748b);background:var(--bg,#f1f5f9);border-color:var(--hair,#e2e8f0)}' +
      '.pq-dec{border:2px solid var(--accent,#0f766e);border-radius:10px;padding:12px 14px;margin-top:10px;background:var(--surface-solid,#fff)}' +
      '.pq-note{border:1px solid var(--hair,#e2e8f0);border-radius:8px;min-height:52px;padding:8px 10px;font-size:12px;' +
      'color:var(--ink-2,#64748b);background:var(--surface-solid,#fff);white-space:pre-wrap}' +
      '.pq-wrap{overflow-x:auto}' +
      // Give the form a much wider, taller window and lay the lower half out in two columns, so
      // the whole thing fits on screen instead of being a long scroll.
      '#modalInner.pq-wide{width:min(1460px,100%)}' +
      '#modalInner.pq-wide .modal-body{max-height:88vh;padding:16px 18px}' +
      '#modalInner.pq-wide .modal-head{padding:12px 18px}' +
      '.pq-2col{display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,1fr);gap:20px;align-items:start}' +
      '@media(max-width:1180px){.pq-2col{grid-template-columns:1fr}}' +
      '.pq-h:first-child{margin-top:0}' +
      '.pq-2col>div>.pq-h:first-child{margin-top:0}' +
      // Editable fields — same look as the read-only ones so the form still reads as a form.
      '.pq-f input,.pq-f textarea{width:100%;border:0;padding:0;margin-top:2px;font:inherit;font-size:13px;' +
      'font-weight:650;color:var(--ink,#0f172a);background:transparent;outline:none;box-sizing:border-box}' +
      '.pq-f textarea{font-weight:500;font-size:12.5px;resize:vertical;min-height:74px;line-height:1.6}' +
      '.pq-f input::placeholder,.pq-f textarea::placeholder{color:var(--ink-3,#94a3b8);font-weight:600;font-style:italic}' +
      '.pq-f.edit{border-color:var(--accent,#0f766e)}' +
      '.pq-f.edit:focus-within{box-shadow:0 0 0 3px rgba(15,118,110,.13)}' +
      '.pq-save{display:flex;align-items:center;gap:10px;margin-top:12px;flex-wrap:wrap}' +
      // Candidate chips from the document reader — one click to accept a value.
      '.pq-cand{display:flex;gap:6px;flex-wrap:wrap;margin-top:7px}' +
      '.pq-chip{border:1px solid var(--hair,#e2e8f0);background:var(--surface-solid,#fff);border-radius:999px;' +
      'padding:4px 11px;font-size:11.5px;font-weight:700;cursor:pointer;color:var(--ink,#0f172a)}' +
      '.pq-chip:hover{border-color:var(--accent,#0f766e);color:var(--accent,#0f766e)}' +
      '.pq-chip.src{cursor:default;font-weight:600;color:var(--ink-3,#94a3b8);border-style:dashed}';
    document.head.appendChild(s);
  }

  // Resolve everything the form needs for one provider.
  function pqProfile(entityKey) {
    const { mine, by } = pqIndex(entityKey);
    const name = (mine[0] && mine[0].entity) || entityKey;
    const saved = (OVERLAY.profiles && OVERLAY.profiles[entityKey]) || {};
    const findDoc = re => mine.find(i => i.isFile && (re.test(i.category || "") || re.test(pfFileName(i)))) || null;

    // Board certification: the roster's Board Certified column lands in authority/number.
    const bc = by["Board Certification"] || null;
    let bcode = String((bc && (bc.authority || bc.number)) || "").trim();
    // A provider added from the live roster gets placeholder items from a template, whose
    // "authority" is the EXPECTED issuer ("Specialty Board", "AHA", "Carrier"…), not something
    // observed about this person. Showing those as data produced nonsense like
    // "OTHER: Specialty Board" and a specialty of "Board: Specialty Board".
    // Verified against the roster: none of these ever appear as a real Board Certified value.
    const TEMPLATE_AUTH = /^(specialty board|wcgtx|carrier|employee health|medical school|tmb ?\/ ?cme|texas dps|nppes|npdb|oig|aha|acs|dea|texas medical board)$/i;
    if (TEMPLATE_AUTH.test(bcode)) bcode = "";
    // Nothing usable on the roster? Read the board off the CERTIFICATE'S FILENAME. This needs no
    // OCR — "ABEM Certificate_Crespo_J.pdf" names the board in plain text in the file name, which
    // is exactly the case for a newly added provider whose roster cell is still empty.
    const BOARD_ACRONYM = /\b(abem|abim|abfm|aobem|aobim|abps|abog|abpn|abucm|abs|abr|abo|aagp|abp)\b/i;
    let bcodeFrom = bcode ? "roster" : "";
    if (!bcode || /^(yes|no|\?|-+\s*::?|n\/?a)$/i.test(bcode)) {
      const hit = mine.find(i => i.isFile && BOARD_ACRONYM.test(pfFileName(i) + " " + (i.category || "")));
      if (hit) {
        const m = (pfFileName(hit) + " " + (hit.category || "")).match(BOARD_ACRONYM);
        if (m) { bcode = m[1].toUpperCase(); bcodeFrom = "document"; }
      }
    }
    const lapsed = /lapsed/i.test(bcode);
    const boards = PQ_BOARDS.map(([label, re]) => ({ label, on: !lapsed && re.test(bcode) }));
    const other = (!lapsed && bcode && !boards.some(b => b.on) && !/^(yes|no|\?|-+\s*::?|n\/?a)$/i.test(bcode)) ? bcode : "";
    const boardVerified = boards.some(b => b.on) || !!other;
    // Only the three mapped boards name a specialty. Any other code (ABS, ABOG, ABPN…) is shown
    // as the board itself rather than dressed up as a specialty we haven't actually established.
    // A saved specialty wins — a new provider has no Board Certified value on the roster yet, so
    // the derived one would be blank even when the documents make it obvious.
    const specialty = saved.specialty || (boards.find(b => b.on)
      ? boards.find(b => b.on).label.replace(/\b\w+/g, w => w[0] + w.slice(1).toLowerCase())
      : (other ? "Board: " + other : ""));

    const screen = PQ_SCREEN.map(spec => {
      const vIt = spec.verify ? (by[spec.verify] || null) : null;
      const dIt = spec.doc ? (by[spec.doc] || null) : null;
      // Take the WORST of the parts this row declares. Reading only the verification made an
      // EXPIRED Texas medical license show as "VERIFIED / ACTIVE" whenever the annual
      // re-verification was still in date — the most dangerous way this form could be wrong.
      const parts = [];
      if (spec.verify) parts.push(pqState(vIt));
      if (spec.doc) parts.push(pqState(dIt));
      const RANK = { expired: 0, none: 1, urgent: 1.5, critical: 2, due: 2, ok: 3 };
      parts.sort((a, b) => RANK[a.key] - RANK[b.key]);
      const state = parts[0] || pqState(null);
      const driver = vIt || dIt;
      let detail = "";
      if (spec.detail === "Exp") {
        // Two different dates live on this row: the certificate's own expiry (the document's
        // "Exp:" field) and the annual re-verification. Show both, or a row can read EXPIRED
        // beside a future expiry date and look self-contradictory.
        detail = dIt && dIt.expires ? "Exp: " + fmtD(dIt.expires) : (dIt && dIt.isFile ? "Certificate on file, no date" : "Exp: —");
        if (vIt && vIt.expires) {
          detail += computeStatus(vIt).key === "expired"
            ? " · re-verification overdue since " + fmtD(vIt.expires)
            : " · next verification " + fmtD(vIt.expires);
        } else if (!vIt) detail += " · not yet verified";
      }
      else if (spec.detail === "NPI") detail = (vIt && String(vIt.number || "").trim()) ? "NPI: " + vIt.number : (vIt && (vIt.isFile || vIt.docStatus) ? "Registry record on file" : "NPI: —");
      else if (spec.detail === "On file") detail = dIt && dIt.isFile ? pfFileName(dIt) : (dIt && dIt.docStatus ? dIt.docStatus : "—");
      else if (spec.detail === "As of") detail = dIt && dIt.expires ? "As of: " + fmtD(dIt.expires) : (dIt && dIt.isFile ? "Attestation on file" : "As of: —");
      else detail = driver && driver.expires ? spec.detail + ": " + fmtD(driver.expires) : spec.detail + ": —";
      return { spec, state, detail, doc: dIt, verify: vIt };
    });

    const certs = PQ_CERTS.map(([label, cat]) => {
      const it = by[cat] || null;
      const st = it ? computeStatus(it) : null;
      const current = !!(it && st && st.key !== "expired" && st.key !== "pending");
      return { label, it, st, current, exp: it && it.expires ? fmtD(it.expires) : (it && it.permanent ? "Permanent" : "—") };
    });

    const allScreenOk = screen.every(r => r.state.ok);
    // The form mandates board certification ("at least one must be verified") but does NOT say
    // all four life-support cards are required — which varies by role. So this line means "every
    // certification actually on record is current", not "holds all four". A card that is simply
    // absent is listed under outstanding items instead of being treated as a policy failure,
    // because inventing a stricter rule than the form states would misreport people.
    const onRecord = certs.filter(c => c.it);
    const certsCurrent = onRecord.length > 0 && onRecord.every(c => c.current);
    // Decision policy — deliberately conservative.
    //   GREEN               everything verified, current and clear
    //   HOLD / FOLLOW-UP    ANY gap, expiry or missing record. This is the default.
    //   DOES NOT MEET       only when the roster POSITIVELY records no board certification
    //                       (the column literally reads "No").
    // A missing or blank record is a data gap, not a finding about the physician, so it must
    // never auto-produce "does not meet criteria" — that is a statement about a real person's
    // professional standing. An overdue annual re-verification is likewise a follow-up, not a
    // disqualification: the underlying licence or DEA registration can still be valid.
    // The reviewer can always tick a different box; the app only proposes.
    const boardExplicitlyNone = /^no$/i.test(bcode);
    let decision = "HOLD / FOLLOW-UP";
    if (allScreenOk && boardVerified && certsCurrent) decision = "GREEN - ADVANCE";
    else if (boardExplicitlyNone) decision = "DOES NOT MEET CRITERIA";

    return {
      entityKey, name, mine, by, screen, certs, boards, other, boardVerified, bcode, bcodeFrom, lapsed, specialty,
      // Anything a human has typed and saved on this form wins over what the roster holds — they
      // have looked at the documents, we have only parsed a spreadsheet. Saved values live in the
      // shared overlay (OVERLAY.profiles), so they persist and every user sees the same thing.
      saved: saved,
      email: saved.email || (mine.find(i => i.email) || {}).email || "",
      // Degree/title comes from the COI Roster sheet's Title column (the Credentials sheet has
      // no such field). Phone is in no sheet at all — it can only come from the documents.
      degree: saved.degree || (mine.find(i => i.providerTitle) || {}).providerTitle || "",
      phone: saved.phone || "",
      license: saved.license || "",
      employer: saved.employer || "",
      reviewer: saved.reviewer || "",
      reviewDate: saved.reviewDate || "",
      notes: saved.notes || "",
      headshot: providerPhotoItem(mine),
      summary: { allScreenOk, boardVerified, certsCurrent },
      decision,
    };
  }

  function openProviderProfile(entityKey, name) {
    pqStyles();
    const p = pqProfile(entityKey);
    const fld = (k, v, na) => '<div class="pq-f"><div class="k">' + esc(k) + '</div><div class="v' + (na ? " na" : "") + '">' + esc(v) + '</div></div>';
    // An editable field. Saved to the shared overlay, so it persists and everyone sees it.
    const inp = (k, id, v, ph, type) => '<div class="pq-f edit"><div class="k">' + esc(k) + '</div>' +
      '<input id="' + id + '" type="' + (type || "text") + '" value="' + esc(v || "") + '" placeholder="' + esc(ph || "") + '"></div>';
    const NT = "not tracked";

    let h = '<div class="pq">';
    h += '<div class="pq-band"><div class="t1">WCGTX</div><div class="t2">PHYSICIAN PROFILE</div>' +
      '<div class="t3">HR + CREDENTIALING &nbsp;·&nbsp; INTERNAL REVIEW</div></div>' +
      '<div class="pq-sub">Texas physician staffing &nbsp;|&nbsp; Physician credentialing record</div>';

    // ---- Identity ----------------------------------------------------------------------------
    h += '<div class="pq-id"><div class="pq-photo">' +
      (p.headshot ? '<img src="' + esc(providerPhotoUrl(p.entityKey)) + '" alt="' + esc(p.name) + ' headshot" onerror="this.style.display=\'none\'"><span class="photo-tag">☑ ON FILE</span>' : '<div>PROFESSIONAL<br>HEADSHOT</div><div>[ NOT ON FILE ]</div>') + '</div>' +
      '<div style="display:grid;gap:9px">' +
      fld("Physician name", p.name) +
      inp("Primary specialty", "pqSpecialty", p.specialty, "not recorded") +
      inp("Texas licence no.", "pqLicense", p.license, "not recorded") +
      inp("Email", "pqEmail", p.email, "none on file") +
      '</div><div style="display:grid;gap:9px">' +
      inp("Credentials / degree", "pqDegree", p.degree, "e.g. MD") +
      fld("Profile ID", p.entityKey) +
      inp("Phone", "pqPhone", p.phone, "none on file", "tel") +
      inp("Current employer / group", "pqEmployer", p.employer, "not recorded") +
      '</div></div>' +
      '<div style="margin-top:9px"><button class="icon-btn" id="pqReadDocs" style="padding:5px 10px">🔍 Read phone / email from their documents</button>' +
      '<span id="pqReadMsg" class="pf-sub pf-dim" style="margin-left:9px"></span></div>' +
      '<div id="pqCands"></div>';

    // ---- Two columns: screening on the left, everything else on the right ---------------------
    h += '<div class="pq-2col"><div>';

    h += '<div class="pq-h">Required board certification — at least one must be verified</div>' +
      '<div class="pq-row">' + p.boards.map(b => pqBox(b.on, b.label)).join("") +
      pqBox(!!p.other, "OTHER: " + (p.other || "__________")) + '</div>' +
      (p.lapsed ? '<div class="pq-sub" style="margin:8px 0 0;color:var(--st-expired,#b91c1c)">Roster records this board certification as <b>' + esc(p.bcode) + '</b> — treated as not verified.</div>'
        : (!p.boardVerified
          ? '<div class="pq-sub" style="margin:8px 0 0;color:var(--st-expired,#b91c1c)">No board certification recorded on the roster' + (p.bcode ? ' (column reads "' + esc(p.bcode) + '")' : '') + '. Put the board code (ABEM / ABIM / ABFM…) in the roster’s Board Certified column, or set the specialty above.</div>'
          // Be explicit when the board was read off a document rather than the roster, so nobody
          // wonders where it came from — and so the roster still gets corrected properly.
          : (p.bcodeFrom === "document"
            ? '<div class="pq-sub" style="margin:8px 0 0">Board <b>' + esc(p.bcode) + '</b> read from the certificate on file, not from the roster — worth putting in the roster’s Board Certified column too.</div>'
            : '')));

    h += '<div class="pq-h">Primary-source and background screening</div><div class="pq-wrap">' +
      '<table class="pq-t"><thead><tr><th>Check</th><th>Verification source</th><th>Status</th><th>Detail</th></tr></thead><tbody>';
    p.screen.forEach(r => {
      h += '<tr' + (r.state.ok ? "" : ' class="bad"') + '><td class="c">' + esc(r.spec.check) + '</td>' +
        '<td class="s">' + esc(r.spec.source) + '</td>' +
        '<td>' + (r.state.ok
          ? '<span class="pq-st s-' + (r.state.key === "ok" ? "good" : r.state.key) + '">☑ ' + esc(r.state.label || r.spec.ok) + '</span>'
          : '<span class="pq-st ' + (r.state.key === "expired" ? "s-expired" : "none") + '">☐ ' + esc(r.state.label) + '</span>') + '</td>' +
        '<td class="s">' + esc(r.detail) + '</td></tr>';
    });
    h += '</tbody></table></div>';

    h += '</div><div>';   // ---- right column ----

    h += '<div class="pq-h">Life-support &amp; trauma certifications</div><div class="pq-row">' +
      p.certs.map(c => '<span class="pq-box' + (c.current ? " on" : "") + '">' + (c.current ? "☑" : "☐") + " " + esc(c.label) +
        ' &nbsp;' + (c.current ? "CURRENT" : (c.it ? "EXPIRED" : "MISSING")) + ' &nbsp;<span style="font-weight:600;opacity:.75">Exp: ' + esc(c.exp) + '</span></span>').join("") +
      '</div>';

    const dOk = p.decision === "GREEN - ADVANCE", dBad = p.decision === "DOES NOT MEET CRITERIA";
    h += '<div class="pq-h">Credentialing summary &amp; review decision</div>' +
      '<div style="display:grid;gap:7px">' +
      pqBox(p.summary.allScreenOk, "All required checks green / verified / clear") +
      pqBox(p.summary.boardVerified, "At least one required board certification verified") +
      pqBox(p.summary.certsCurrent, "Required certifications current or renewal plan documented") +
      '</div>' +
      '<div class="pq-dec"><div class="k" style="font-size:9.5px;font-weight:800;letter-spacing:.08em;color:var(--ink-3,#94a3b8);text-transform:uppercase">Review decision</div>' +
      '<div class="pq-row" style="margin-top:7px">' +
      pqBox(dOk, "GREEN - ADVANCE") + pqBox(!dOk && !dBad, "HOLD / FOLLOW-UP") + pqBox(dBad, "DOES NOT MEET CRITERIA") +
      '</div><div class="pq-sub" style="margin:9px 0 0">Suggested from the tracked roster data only. A reviewer confirms and signs off below — this is not an automatic determination.</div></div>';

    h += '<div class="pq-h">Reviewer</div><div class="pq-cols2">' +
      inp("Reviewer name / title", "pqReviewer", p.reviewer, "who reviewed this") +
      inp("Review date", "pqReviewDate", p.reviewDate, "", "date") + '</div>' +
      '<div class="pq-h">Notes / outstanding items</div>' +
      '<div class="pq-f edit"><textarea id="pqNotes" placeholder="Anything outstanding…">' +
      esc(p.notes || pqOutstanding(p).join("\n")) + '</textarea></div>' +
      '<div class="pq-save"><button class="btn-primary" id="pqSave" style="min-width:150px">Save changes</button>' +
      '<button class="icon-btn" id="pqRefill" title="Replace the notes with the current outstanding items">↻ Refill from data</button>' +
      '<span id="pqSaveMsg" class="pf-sub pf-dim"></span></div>';

    h += '</div></div></div>';   // right column, 2col, .pq

    const head = '<button class="icon-btn" id="pfPrint" style="padding:5px 10px">\u{1F5A8} Print</button>';
    openModal("Physician Profile — " + esc(name), h, head);
    // Wider window + taller body for this form specifically (closeModal resets the class).
    const inner = $("#modalInner"); if (inner) inner.className = "modal pq-wide";

    const pb = $("#pfPrint"); if (pb) pb.onclick = () => printProfile(entityKey, name);

    // ---- save ---------------------------------------------------------------------------------
    const val = id => { const e = $("#" + id); return e ? e.value.trim() : ""; };
    const saveNow = (quiet) => {
      OVERLAY.profiles = OVERLAY.profiles || {};
      const rec = {
        email: val("pqEmail"), degree: val("pqDegree"), phone: val("pqPhone"),
        specialty: val("pqSpecialty"), license: val("pqLicense"),
        employer: val("pqEmployer"), reviewer: val("pqReviewer"),
        reviewDate: val("pqReviewDate"), notes: $("#pqNotes") ? $("#pqNotes").value : "",
        updatedAt: new Date().toISOString(),
        updatedBy: (window.SENTINEL_AUTH && window.SENTINEL_AUTH.email) || (CURRENT_USER && CURRENT_USER.label) || "",
      };
      // Drop the record entirely when every field is blank, so an untouched profile leaves nothing.
      const any = ["email", "degree", "phone", "specialty", "license", "employer", "reviewer", "reviewDate", "notes"].some(k => rec[k]);
      if (any) OVERLAY.profiles[entityKey] = rec; else delete OVERLAY.profiles[entityKey];
      saveOverlay();
      const m = $("#pqSaveMsg");
      if (m && !quiet) { m.textContent = "Saved " + new Date().toLocaleTimeString(); setTimeout(() => { if (m) m.textContent = ""; }, 4000); }
    };
    const sv = $("#pqSave"); if (sv) sv.onclick = () => { saveNow(); toast("✓ Profile saved for " + name + "."); };
    const rf = $("#pqRefill");
    if (rf) rf.onclick = () => { const t = $("#pqNotes"); if (t) { t.value = pqOutstanding(p).join("\n"); toast("Notes refilled from the current data."); } };

    // ---- read contact details out of the documents --------------------------------------------
    const rd = $("#pqReadDocs");
    if (rd) rd.onclick = () => {
      const msg = $("#pqReadMsg"), cands = $("#pqCands");
      rd.disabled = true; msg.textContent = "Reading their PDFs…"; cands.innerHTML = "";
      fetch("/api/data?contact=" + encodeURIComponent(entityKey), { method: "POST" })
        .then(r => r.json()).then(d => {
          rd.disabled = false;
          if (d.error) { msg.textContent = d.error; return; }
          const phones = d.phones || [], emails = d.emails || [];
          // Fill the blanks automatically, but never overwrite something already there.
          const setIfEmpty = (id, v) => { const e = $("#" + id); if (e && !e.value.trim() && v) { e.value = v; return true; } return false; };
          const licenses = d.licenses || [], specialties = d.specialties || [];
          setIfEmpty("pqPhone", phones[0]);
          setIfEmpty("pqEmail", emails[0]);
          setIfEmpty("pqDegree", d.degree);
          setIfEmpty("pqLicense", licenses[0]);
          // Only auto-fill the specialty when the CV names exactly ONE — a CV that mentions
          // several is listing rotations and past posts, and picking the first would be a guess.
          if (specialties.length === 1) setIfEmpty("pqSpecialty", specialties[0]);
          if (!phones.length && !emails.length && !d.degree && !licenses.length && !specialties.length) {
            msg.textContent = d.note || "Nothing found.";
            if ((d.unreadable || []).length) cands.innerHTML = '<div class="pf-sub pf-dim" style="margin-top:7px">Could not read (likely scans): ' + esc(d.unreadable.join(", ")) + '</div>';
            return;
          }
          msg.innerHTML = '<span style="color:var(--st-due,#854d0e)">Check these before relying on them — a CV lists training and past posts, so a number or specialty in it may not be the provider’s own.</span>';
          // Every candidate as a chip: one click puts it in the field. Far clearer than a
          // run-on "also found:" sentence.
          const group = (label, items, target) => items.length
            ? '<div style="margin-top:9px"><div class="k" style="font-size:9.5px;font-weight:800;letter-spacing:.08em;' +
              'text-transform:uppercase;color:var(--ink-3,#94a3b8)">' + esc(label) + ' — click to use</div>' +
              '<div class="pq-cand">' + items.map(v => '<button class="pq-chip" data-t="' + target + '" data-v="' + esc(v) + '">' + esc(v) + '</button>').join("") + '</div></div>'
            : "";
          cands.innerHTML =
            group("Phone numbers found", phones, "pqPhone") +
            group("Email addresses found", emails, "pqEmail") +
            group("Texas licence numbers found", licenses, "pqLicense") +
            group(specialties.length > 1 ? "Specialties mentioned (pick the right one)" : "Specialty found", specialties, "pqSpecialty") +
            group("NPI found", d.npi || [], "pqLicense") +
            (d.degree ? group("Degree", [d.degree], "pqDegree") : "") +
            ((d.readFrom || []).length ? '<div class="pq-cand" style="margin-top:8px">' +
              d.readFrom.map(f => '<span class="pq-chip src">from ' + esc(f) + '</span>').join("") + '</div>' : "") +
            ((d.unreadable || []).length ? '<div class="pf-sub pf-dim" style="margin-top:6px">Could not read (likely scans): ' + esc(d.unreadable.join(", ")) + '</div>' : "");
          cands.querySelectorAll(".pq-chip[data-v]").forEach(b => {
            b.onclick = () => { const t = $("#" + b.dataset.t); if (t) { t.value = b.dataset.v; t.focus(); } };
          });
        })
        .catch(e => { rd.disabled = false; msg.textContent = String(e.message || e); });
    };
  }

  // Auto-fill the "outstanding items" box with what is actually missing, so the reviewer starts
  // from a real list instead of a blank line.
  function pqOutstanding(p) {
    const out = [];
    p.screen.forEach(r => { if (!r.state.ok) out.push(r.spec.check + " — " + r.state.label.toLowerCase() + " (" + r.spec.source + ")"); });
    if (!p.boardVerified) out.push("Board certification not verified" + (p.bcode ? " (roster reads \"" + p.bcode + "\")" : ""));
    p.certs.forEach(c => { if (!c.current) out.push(c.label + (c.it ? " expired " + c.exp : " not on file")); });
    if (!p.headshot) out.push("Headshot for badge not on file");
    if (!p.email) out.push("No email address on the roster");
    return out;
  }

  function printProfile(entityKey, name) {
    const p = pqProfile(entityKey);
    const box = (on, t) => (on ? "[X] " : "[ ] ") + t;
    const rows = p.screen.map(r =>
      '<tr><td>' + esc(r.spec.check) + '</td><td>' + esc(r.spec.source) + '</td><td>' +
      esc(r.state.ok ? box(true, r.state.label || r.spec.ok) : box(false, r.state.label)) + '</td><td>' + esc(r.detail) + '</td></tr>').join("");
    const pa = $("#printArea");
    pa.innerHTML = '<div class="binder">' +
      '<h1>' + esc(p.name) + '</h1>' +
      '<div class="bsub">WCGTX Physician Profile &middot; HR + Credentialing internal review &middot; Texas physician staffing &middot; printed ' + new Date().toLocaleDateString() + '</div>' +
      '<table class="btable"><tbody>' +
      '<tr><td><b>Physician name</b></td><td>' + esc(p.name) + '</td><td><b>Profile ID</b></td><td>' + esc(p.entityKey) + '</td></tr>' +
      '<tr><td><b>Primary specialty</b></td><td>' + esc(p.specialty || "not tracked") + '</td><td><b>Texas licence no.</b></td><td>' + esc(p.license || "not recorded") + '</td></tr>' +
      '<tr><td><b>State</b></td><td>TEXAS</td><td><b>Headshot</b></td><td>' + (p.headshot ? "On file" : "Not on file") + '</td></tr>' +
      '<tr><td><b>Email</b></td><td colspan="3">' + esc(p.email || "not tracked") + '</td></tr>' +
      '<tr><td><b>Credentials / degree</b></td><td>' + esc(p.degree || "not tracked") + '</td><td><b>Phone</b></td><td>' + esc(p.phone || "not recorded") + '</td></tr>' +
      '<tr><td><b>Current employer / group</b></td><td colspan="3">' + esc(p.employer || "not recorded") + '</td></tr>' +
      '</tbody></table>' +
      '<h2 style="font-size:12pt;margin:14px 0 6px">Required board certification</h2>' +
      '<div>' + p.boards.map(b => box(b.on, b.label)).join(" &nbsp; ") + " &nbsp; " + box(!!p.other, "OTHER: " + (p.other || "__________")) + '</div>' +
      '<h2 style="font-size:12pt;margin:14px 0 6px">Primary-source and background screening</h2>' +
      '<table class="btable"><thead><tr><th>Check</th><th>Verification source</th><th>Status</th><th>Detail</th></tr></thead><tbody>' + rows + '</tbody></table>' +
      '<h2 style="font-size:12pt;margin:14px 0 6px">Life-support &amp; trauma certifications</h2>' +
      '<div>' + p.certs.map(c => box(c.current, c.label + " " + (c.current ? "CURRENT" : (c.it ? "EXPIRED" : "MISSING")) + " — Exp: " + c.exp)).join(" &nbsp; ") + '</div>' +
      '<h2 style="font-size:12pt;margin:14px 0 6px">Credentialing summary &amp; review decision</h2>' +
      '<div>' + box(p.summary.allScreenOk, "All required checks green / verified / clear") + '<br>' +
      box(p.summary.boardVerified, "At least one required board certification verified") + '<br>' +
      box(p.summary.certsCurrent, "Required certifications current or renewal plan documented") + '</div>' +
      '<div style="margin-top:10px"><b>Review decision:</b> ' +
      box(p.decision === "GREEN - ADVANCE", "GREEN - ADVANCE") + " &nbsp; " +
      box(p.decision === "HOLD / FOLLOW-UP", "HOLD / FOLLOW-UP") + " &nbsp; " +
      box(p.decision === "DOES NOT MEET CRITERIA", "DOES NOT MEET CRITERIA") +
      '<div style="font-size:9pt;margin-top:4px">Suggested from tracked roster data only; the reviewer below confirms.</div></div>' +
      '<h2 style="font-size:12pt;margin:14px 0 6px">Notes / outstanding items</h2>' +
      // Print whatever the reviewer actually typed; fall back to the auto-generated list.
      '<div style="white-space:pre-wrap;font-size:10pt">' + esc(p.notes || pqOutstanding(p).join("\n") || "—") + '</div>' +
      '<table class="btable" style="margin-top:14px"><tbody><tr><td><b>Reviewer name / title</b></td><td>' + esc(p.reviewer || "__________________________") + '</td>' +
      '<td><b>Review date</b></td><td>' + esc(p.reviewDate ? fmtD(p.reviewDate) : "______________") + '</td></tr></tbody></table>' +
      '<div class="bfoot">Generated by Sentinel Compliance Command Center from the WCGTX master roster.</div></div>';
    document.body.classList.add("printing");
    window.print();
    setTimeout(() => document.body.classList.remove("printing"), 400);
  }
  // ---- Import existing documents into a provider's Sentinel folder --------------------------
  // For providers whose paperwork already lives somewhere else on the drive. Preview first, then
  // copy — the originals are never moved or deleted.
  const IMPORT_PHASES = [
    "1. Application & Document Collection", "2. Primary Source Verification",
    "3. Background & Compliance Review", "4. Medical Staff Review",
    "5. Payer Enrollment & Facility Setup", "6. Approval & Ongoing Monitoring",
  ];
  function openImportDocs(entityKey, name) {
    if (!isAdmin()) { toast("Admins only."); return; }
    const html =
      '<div class="item-sub" style="margin-bottom:12px">Copies documents from another OneDrive / SharePoint folder into ' +
      '<b>' + esc(name) + '</b>&rsquo;s Sentinel folder, so the dashboard can see them. ' +
      'The originals are <b>copied, not moved</b> — nothing is deleted.</div>' +
      '<div style="font-size:12px;font-weight:700;margin-bottom:5px">1. Paste the folder link</div>' +
      '<div class="item-sub" style="margin-bottom:6px">In OneDrive, open the folder that holds the documents, click <b>Share</b> → <b>Copy link</b>, and paste it here.</div>' +
      '<input id="impSrc" placeholder="https://wcgtx-my.sharepoint.com/:f:/p/..." style="width:100%;padding:8px 10px;border:1px solid var(--hair,#e2e8f0);border-radius:8px;font-size:12.5px;box-sizing:border-box">' +
      '<div style="font-size:12px;font-weight:700;margin:12px 0 5px">2. Which section should they go in?</div>' +
      '<select id="impPhase" style="width:100%;padding:8px 10px;border:1px solid var(--hair,#e2e8f0);border-radius:8px;font-size:12.5px;box-sizing:border-box">' +
      IMPORT_PHASES.map((p, i) => '<option value="' + i + '">' + esc(p) + '</option>').join("") + '</select>' +
      '<div style="display:flex;gap:8px;margin-top:14px">' +
      '<button class="btn-primary" id="impPrev" style="flex:1">Preview</button>' +
      '<button class="btn-primary" id="impRun" style="flex:1;background:#b45309" disabled>Copy files</button></div>' +
      '<div id="impOut" style="margin-top:14px"></div>';
    const body = openModal("Import documents — " + esc(name), html);
    const out = body.querySelector("#impOut");
    const srcEl = body.querySelector("#impSrc"), phEl = body.querySelector("#impPhase");
    const prevBtn = body.querySelector("#impPrev"), runBtn = body.querySelector("#impRun");
    const qs = (mode) => "/api/data?import=" + mode + "&src=" + encodeURIComponent(srcEl.value.trim()) +
      "&entityKey=" + encodeURIComponent(entityKey) + "&name=" + encodeURIComponent(name) +
      "&phase=" + encodeURIComponent(phEl.value);

    prevBtn.onclick = () => {
      if (!srcEl.value.trim()) { toast("Paste the folder link first."); return; }
      prevBtn.disabled = true; runBtn.disabled = true;
      out.innerHTML = '<div class="item-sub">Opening that folder…</div>';
      fetch(qs("preview")).then(r => r.json()).then(d => {
        prevBtn.disabled = false;
        if (d.error) { out.innerHTML = '<div style="color:#b91c1c;font-size:12.5px">' + esc(d.error) + '</div>'; return; }
        runBtn.disabled = !d.fileCount;
        out.innerHTML =
          '<div style="padding:10px 12px;border-radius:8px;background:var(--bg,#f1f5f9);font-size:12.5px;margin-bottom:9px">' +
          '<b>' + d.fileCount + ' file' + (d.fileCount === 1 ? "" : "s") + '</b> found in “' + esc(d.source) + '”.<br>' +
          'They will be copied to:<br><span style="font-family:monospace;font-size:11px">' + esc(d.destination) + '</span></div>' +
          (d.fileCount ? '<div style="max-height:210px;overflow:auto;font-size:11.5px;line-height:1.75">' +
            d.files.map(f => '<div>· ' + esc(f.name) + ' <span class="pf-dim">(' + f.kb + ' KB)</span></div>').join("") +
            (d.fileCount > d.files.length ? '<div class="pf-dim">…and ' + (d.fileCount - d.files.length) + ' more</div>' : "") +
            '</div>' : '<div class="item-sub">Nothing to copy — is that the right folder?</div>') +
          '<div class="item-sub" style="margin-top:8px">' + esc(d.note || "") + '</div>';
      }).catch(e => { prevBtn.disabled = false; out.innerHTML = '<div style="color:#b91c1c;font-size:12.5px">' + esc(String(e.message || e)) + '</div>'; });
    };

    runBtn.onclick = () => {
      if (!confirm('Copy these files into ' + name + '\'s Sentinel folder?\n\nThe originals stay exactly where they are — this only makes copies.')) return;
      prevBtn.disabled = true; runBtn.disabled = true;
      out.innerHTML = '<div class="item-sub">Copying…</div>';
      fetch(qs("run"), { method: "POST" }).then(r => r.json()).then(d => {
        prevBtn.disabled = false;
        if (d.error) { out.innerHTML = '<div style="color:#b91c1c;font-size:12.5px">' + esc(d.error) + '</div>'; return; }
        const bad = (d.results || []).filter(r => !r.ok);
        out.innerHTML =
          '<div style="padding:10px 12px;border-radius:8px;font-size:12.5px;background:' + (d.failed ? "#fef2f7" : "#ecfdf5") + ';color:' + (d.failed ? "#991b1b" : "#065f46") + '">' +
          '<b>' + d.started + ' file' + (d.started === 1 ? "" : "s") + ' copying</b>' +
          (d.failed ? ' · ' + d.failed + ' failed' : "") + (d.skipped ? ' · ' + d.skipped + ' skipped (60 per run)' : "") + '</div>' +
          (bad.length ? '<div style="margin-top:8px;font-size:11.5px;line-height:1.7">' + bad.slice(0, 10).map(r => '<div>· ' + esc(r.name) + ' — ' + esc(r.error || ("HTTP " + r.status)) + '</div>').join("") + '</div>' : "") +
          '<div class="item-sub" style="margin-top:9px">' + esc(d.note || "") + '</div>';
        if (d.started) toast("✓ " + d.started + " file(s) copying to " + name + "'s folder.");
      }).catch(e => { prevBtn.disabled = false; out.innerHTML = '<div style="color:#b91c1c;font-size:12.5px">' + esc(String(e.message || e)) + '</div>'; });
    };
  }

  // ---- Onboarding status board (per new-hire process checklist, saved to OneDrive) ----
  var ONBOARD_STEPS = [
    ["welcome", "Welcome letter sent"],
    ["docs_requested", "Documents requested (PandaDoc)"],
    ["docs_received", "Documents received"],
    ["background", "Background check"],
    ["references", "References checked"],
    ["roster", "Added to roster / Paycor"],
    ["orientation", "Orientation scheduled"],
  ];
  function onbFetch() { return fetch("/api/data?onboard=all&_t=" + Date.now(), { cache: "no-store" }).then(r => r.json()).catch(() => ({})); }
  function openOnboarding(entityKey, name) {
    if (!entityKey) { toast("No record for this entity."); return; }
    toast("Loading onboarding…");
    onbFetch().then(all => {
      var rec = (all && all[entityKey]) || { steps: {} };
      var draw = () => {
        var done = ONBOARD_STEPS.filter(s => rec.steps && rec.steps[s[0]] && rec.steps[s[0]].done).length;
        var pct = Math.round(done / ONBOARD_STEPS.length * 100);
        var rows = ONBOARD_STEPS.map(function (s) {
          var st = rec.steps && rec.steps[s[0]];
          var on = st && st.done;
          var meta = on && st.at ? '<div class="item-sub" style="font-size:11px">done ' + esc(new Date(st.at).toLocaleDateString()) + (st.by ? ' · ' + esc(st.by) : '') + '</div>' : '';
          return '<label style="display:flex;align-items:flex-start;gap:11px;padding:11px 12px;border:1px solid var(--hair);border-radius:10px;background:var(--surface-solid);cursor:' + (isAdmin() ? 'pointer' : 'default') + '">' +
            '<input type="checkbox" class="onb" data-s="' + s[0] + '"' + (on ? ' checked' : '') + (isAdmin() ? '' : ' disabled') + ' style="margin-top:2px">' +
            '<div style="flex:1"><div style="font-weight:600' + (on ? ';color:var(--st-good)' : '') + '">' + esc(s[1]) + '</div>' + meta + '</div></label>';
        }).join("");
        openModal("Onboarding — " + esc(name),
          '<div class="item-sub" style="margin-bottom:10px">' + done + ' of ' + ONBOARD_STEPS.length + ' steps complete</div>' +
          '<div class="ent-bar" style="height:8px;margin-bottom:14px"><i style="display:block;height:100%;border-radius:999px;background:var(--accent);width:' + pct + '%"></i></div>' +
          '<div style="display:flex;flex-direction:column;gap:8px">' + rows + '</div>' +
          (isAdmin() ? '' : '<div class="item-sub" style="margin-top:10px">View only — admins can update steps.</div>'));
        if (isAdmin()) [].forEach.call($("#modalInner").querySelectorAll(".onb"), function (cb) {
          cb.onchange = function () {
            var step = cb.dataset.s, done2 = cb.checked;
            cb.disabled = true;
            fetch("/api/data?onboard=set", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ entityKey: entityKey, entity: name, step: step, done: done2 }) })
              .then(r => r.json()).then(function (d) {
                if (!d.ok) { toast("Save failed: " + (d.error || "")); cb.checked = !done2; cb.disabled = false; return; }
                rec = d.record || rec; draw();
              // Revert the tick on a network/timeout failure too, not just on an {ok:false} body.
              // Leaving it checked showed the step as done while the server never recorded it —
              // the box looked saved until someone reopened it from another machine.
              }).catch(function (e) { toast("Save failed: " + (e.message || e)); cb.checked = !done2; cb.disabled = false; });
          };
        });
      };
      draw();
    }).catch(() => toast("Couldn't load onboarding."));
  }
  function openOnboardingBoard() {
    toast("Loading onboarding board…");
    onbFetch().then(all => {
      var recs = Object.keys(all || {}).map(function (k) {
        var r = all[k]; var done = ONBOARD_STEPS.filter(s => r.steps && r.steps[s[0]] && r.steps[s[0]].done).length;
        return { key: k, name: r.entity || k, done: done, total: ONBOARD_STEPS.length };
      }).filter(r => r.done < r.total).sort((a, b) => a.done - b.done);
      var body = recs.length
        ? '<div class="item-sub" style="margin-bottom:12px">People currently mid-onboarding (' + recs.length + '). Completed ones drop off automatically.</div>' +
          '<div style="display:flex;flex-direction:column;gap:8px">' +
          recs.map(function (r) {
            var pct = Math.round(r.done / r.total * 100);
            return '<div style="display:flex;align-items:center;gap:12px;padding:10px 12px;border:1px solid var(--hair);border-radius:10px;background:var(--surface-solid)">' +
              '<div style="flex:1"><div style="font-weight:700">' + esc(r.name) + '</div>' +
              '<div class="ent-bar" style="height:6px;margin-top:6px"><i style="display:block;height:100%;border-radius:999px;background:var(--accent);width:' + pct + '%"></i></div></div>' +
              '<div style="font-size:12px;font-weight:700;color:var(--ink-2)">' + r.done + '/' + r.total + '</div></div>';
          }).join("") + '</div>'
        : '<div class="empty" style="padding:30px"><h3>Nobody mid-onboarding</h3><p>Open a provider or staff member and click <b>📋 Onboarding</b> to start tracking their steps.</p></div>';
      openModal("Onboarding board", body);
    }).catch(() => toast("Couldn't load the board."));
  }
  function isAdmin() { return CLOUD && window.SENTINEL_AUTH && window.SENTINEL_AUTH.admin && !READONLY; }
  function splitName(full) {
    const cleaned = String(full || "").replace(/[\*,()]+/g, "").trim();
    const parts = cleaned.split(/\s+/);
    if (parts.length < 2) return { first: "", last: parts[0] || "" };
    return { first: parts.slice(0, -1).join(" "), last: parts[parts.length - 1] };
  }
  function addProviderToRoster() {
    if (!isAdmin()) { toast("Admins only."); return; }
    openModal("Add provider to roster",
      '<div class="item-sub" style="margin-bottom:10px">Writes a new row to the <b>WCGTX Credentials</b> sheet of the master Excel. Their tracked items will appear after the next dashboard refresh.</div>' +
      '<div class="dl">First name <span class="req">*</span></div><input id="pAddF" style="width:100%;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink);margin-bottom:8px">' +
      '<div class="dl">Last name <span class="req">*</span></div><input id="pAddL" style="width:100%;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink);margin-bottom:8px">' +
      '<div class="dl">Email (optional)</div><input id="pAddE" style="width:100%;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink);margin-bottom:12px">' +
      '<div class="drawer-actions" style="border:none;padding:0"><button class="save" id="pAddGo">Add to roster</button></div>');
    $("#pAddGo").onclick = () => {
      const f = $("#pAddF").value.trim(), l = $("#pAddL").value.trim(), em = $("#pAddE").value.trim();
      $("#pAddF").classList.toggle("err", !f); $("#pAddL").classList.toggle("err", !l);
      if (!f || !l) { toast("First and last name are required."); return; }
      // Disable while the request is in flight. The server round trip is slow (workbook
      // download + backup + append + upload, with lock retries, then 7 folder creates), so an
      // impatient second click sent a second add: both passed the duplicate check, both
      // rewrote the whole workbook, and last-write-wins silently dropped one of them.
      const btn = $("#pAddGo");
      btn.disabled = true; btn.textContent = "Adding…";
      toast("Writing to the master roster…");
      addProviderRequest(f, l, em, false);
    };
  }
  function isLockError(err) { return /ROSTER_LOCKED|resourceLocked|is locked|\b423\b/i.test(String(err || "")); }

  // ---- System check: verifies the Excel + OneDrive round trip really works. ----------------
  // "Check only" is read-only. "Full test" adds a clearly-marked test provider, confirms the
  // Excel row and the OneDrive folder + 6 subfolders were created, confirms it shows on the
  // dashboard, then deletes all of it and verifies the cleanup. Backs up the workbook first.
  function openSelfTest() {
    if (!isAdmin()) { toast("Admins only."); return; }
    const html =
      '<div style="font-size:13px;line-height:1.65;color:var(--ink-2,#475569)">' +
      'Verifies the parts that touch your real files: reading the master Excel, writing to it, and creating/deleting OneDrive folders.' +
      '<ul style="margin:10px 0 0 18px;padding:0">' +
      '<li><b>Check only</b> — reads and reports. Changes nothing.</li>' +
      '<li><b>Full test</b> — also adds a test provider named <b>Sentinel ZZSelftest</b>, verifies it appeared in Excel <i>and</i> OneDrive, then removes it and verifies it is gone. The workbook is backed up first.</li>' +
      '</ul>' +
      '<div style="margin-top:10px"><b>Close the master Excel file first</b> — if it is open, writing to it is blocked.</div></div>' +
      '<div style="display:flex;gap:8px;margin-top:14px;flex-wrap:wrap">' +
      '<button class="btn-primary" id="stDiag" style="flex:1;min-width:130px">Check only</button>' +
      '<button class="btn-primary" id="stFull" style="flex:1;min-width:130px;background:#b45309">Full test</button>' +
      '</div>' +
      // Recovery for "I created a folder / added documents and the app never noticed".
      '<div style="margin-top:16px;padding-top:14px;border-top:1px solid var(--hair,#e2e8f0)">' +
      '<div style="font-weight:700;font-size:13px;margin-bottom:6px">Rescan the documents folder</div>' +
      '<div class="item-sub" style="margin-bottom:8px">Walks the whole Sentinel documents tree again from the start. Use this if you added a provider folder or documents in OneDrive and the app did not pick them up. Safe to run any time — it only reads.</div>' +
      '<button class="btn-primary" id="stRescan" style="min-width:150px">Rescan everything</button>' +
      '<span id="stRescanMsg" class="pf-sub pf-dim" style="margin-left:9px"></span></div>' +
      '<div style="margin-top:14px"><a href="/master-intake.html" target="_blank" rel="noopener">Master-folder intake and coverage</a> — inspect the source folders and verify copies into SharePoint.</div>' +
      // Trace one name through Excel -> baked data -> cache -> dashboard, so "I can't see Dr X"
      // gets a specific answer instead of guesswork.
      '<div style="margin-top:16px;padding-top:14px;border-top:1px solid var(--hair,#e2e8f0)">' +
      '<div style="font-weight:700;font-size:13px;margin-bottom:6px">Find a provider</div>' +
      '<div class="item-sub" style="margin-bottom:8px">Type a surname to see whether they are in the master Excel, and why they may not be showing.</div>' +
      '<div style="display:flex;gap:8px"><input id="stWho" placeholder="e.g. Crespo" style="flex:1;padding:8px 10px;border:1px solid var(--hair,#e2e8f0);border-radius:8px;font-size:13px">' +
      '<button class="btn-primary" id="stWhoGo" style="min-width:96px">Look up</button></div></div>' +
      '<div id="stOut" style="margin-top:14px"></div>';
    // openModal takes an HTML string and returns the live #modalInner node — query from that,
    // not from a detached element, or the buttons below would never be wired up.
    const body = openModal("System check", html);
    const out = body.querySelector("#stOut");
    const run = (mode) => {
      body.querySelector("#stDiag").disabled = true;
      body.querySelector("#stFull").disabled = true;
      out.innerHTML = '<div style="font-size:13px;color:var(--ink-2,#475569)">Running ' +
        (mode === "full" ? "the full round trip — this reads and writes several files, give it up to a minute…" : "checks…") + '</div>';
      fetch("/api/data?selftest=" + mode, { method: "POST" }).then(r => r.json()).then(d => {
        body.querySelector("#stDiag").disabled = false;
        body.querySelector("#stFull").disabled = false;
        if (d.error) { out.innerHTML = '<div style="color:#b91c1c;font-size:13px">' + esc(d.error) + '</div>'; return; }
        const rows = (d.steps || []).map(s =>
          '<div style="display:flex;gap:8px;padding:7px 0;border-bottom:1px solid var(--line,#e2e8f0);align-items:flex-start">' +
          '<div style="flex:0 0 18px;color:' + (s.pass ? "#059669" : "#b91c1c") + ';font-weight:700">' + (s.pass ? "✓" : "✗") + '</div>' +
          '<div style="flex:1"><div style="font-weight:600;font-size:13px">' + esc(s.name) + '</div>' +
          (s.detail ? '<div style="font-size:12px;color:var(--ink-2,#475569);margin-top:2px;word-break:break-word">' + esc(s.detail) + '</div>' : '') +
          '</div></div>').join("");
        const allPass = d.passed === d.total;
        out.innerHTML =
          '<div style="padding:10px 12px;border-radius:8px;margin-bottom:10px;background:' + (allPass ? "#ecfdf5" : "#fef2f2") + ';color:' + (allPass ? "#065f46" : "#991b1b") + ';font-weight:600;font-size:13px">' +
          (allPass ? "✓ All " + d.total + " checks passed" : "⚠ " + d.passed + " of " + d.total + " passed — see below") +
          '<div style="font-weight:400;font-size:12px;margin-top:3px">' + esc(d.mode || "") + (d.cleanup ? " · cleanup: " + esc(d.cleanup) : "") + (d.backup ? " · backup: " + esc(d.backup) : "") + '</div></div>' +
          (d.rosterShifted ? '<div style="padding:8px 12px;border-radius:8px;margin-bottom:10px;background:#fffbeb;color:#92400e;font-size:12px">Note: your roster has an extra column before the names. The app now finds the columns by their headings, so this is handled — but if someone deletes that column it will keep working too.</div>' : '') +
          rows + (d.hint ? '<div style="font-size:12px;color:#92400e;margin-top:10px">' + esc(d.hint) + '</div>' : '');
      }).catch(e => {
        body.querySelector("#stDiag").disabled = false;
        body.querySelector("#stFull").disabled = false;
        out.innerHTML = '<div style="color:#b91c1c;font-size:13px">Could not run: ' + esc(String(e.message || e)) + '</div>';
      });
    };
    const lookup = () => {
      const q = (body.querySelector("#stWho").value || "").trim();
      if (q.length < 2) { toast("Type at least 2 letters."); return; }
      out.innerHTML = '<div class="item-sub">Looking up “' + esc(q) + '” in the master Excel…</div>';
      fetch("/api/data?whois=" + encodeURIComponent(q)).then(r => r.json()).then(d => {
        if (d.error) { out.innerHTML = '<div style="color:#b91c1c;font-size:13px">' + esc(d.error) + '</div>'; return; }
        const list = (arr, label) => arr && arr.length
          ? '<div class="pf-sub"><b>' + label + ':</b> ' + arr.map(x => esc((x.first ? x.first + " " : "") + x.last + " (row " + x.row + ")")).join(", ") + '</div>'
          : '<div class="pf-sub pf-dim">' + label + ': none</div>';
        out.innerHTML =
          '<div style="padding:11px 13px;border-radius:9px;background:var(--bg,#f1f5f9);font-size:13px;font-weight:650;margin-bottom:10px">' + esc(d.verdict) + '</div>' +
          '<div style="font-size:12px;line-height:1.7">' +
          list(d.liveRoster && d.liveRoster.credentialsSheet, "In “WCGTX Credentials” (active)") +
          list(d.liveRoster && d.liveRoster.inactiveSheet, "In “Inactive Providers”") +
          '<div class="pf-sub"><b>Visible on the dashboard:</b> ' + ((d.visibleOnDashboard || []).length ? esc(d.visibleOnDashboard.join(", ")) : "no") + '</div>' +
          '<div class="pf-sub pf-dim">Workbook totals: ' + ((d.counts && d.counts.liveActive) || 0) + ' active, ' + ((d.counts && d.counts.liveInactive) || 0) + ' inactive · cache built ' + esc((d.inCachedDelta && d.inCachedDelta.deltaGeneratedAt) || "never") + '</div>' +
          '</div>';
      }).catch(e => { out.innerHTML = '<div style="color:#b91c1c;font-size:13px">Lookup failed: ' + esc(String(e.message || e)) + '</div>'; });
    };
    // Full re-crawl. The scan is incremental, so it can only ever report a few pages per call —
    // keep calling until it says there is nothing left, rather than making the user click twice.
    const rescanBtn = body.querySelector("#stRescan");
    if (rescanBtn) rescanBtn.onclick = () => {
      const m = body.querySelector("#stRescanMsg");
      rescanBtn.disabled = true;
      let round = 0, totalNew = 0, totalSupp = 0;
      const step = (first) => {
        round++;
        m.textContent = "Scanning… pass " + round;
        fetch("/api/scan" + (first ? "?rescan=1" : "")).then(r => r.json()).then(d => {
          if (!d || d.ok === false || d.error) { m.textContent = "Scan incomplete: " + ((d && (d.message || d.error)) || "Scan failed."); rescanBtn.disabled = false; return; }
          totalNew += (d && d.changed) || 0;
          totalSupp += (d && d.suppChanged) || 0;
          // Bounded so a very large drive can't spin forever in one sitting.
          if (d && (d.moreToScan || d.busy)) { setTimeout(() => step(false), d.busy ? 3000 : 500); return; }
          rescanBtn.disabled = false;
          m.textContent = "Done after " + round + " pass" + (round === 1 ? "" : "es") + " — " +
            totalNew + " document(s) matched, " + totalSupp + " new file record(s)" +
            (d && d.resynced ? " (the scan cursor had expired and was reset)" : "") +
            ". Dashboard refreshes automatically.";
          readUploadsMap().then(u => { applyUploads(u); render(); }).catch(() => {});
        }).catch(e => { rescanBtn.disabled = false; m.textContent = String(e.message || e); });
      };
      step(true);
    };
    body.querySelector("#stWhoGo").onclick = lookup;
    body.querySelector("#stWho").onkeydown = (e) => { if (e.key === "Enter") lookup(); };
    body.querySelector("#stDiag").onclick = () => run("diagnose");
    body.querySelector("#stFull").onclick = () => {
      if (!confirm("Full test will add a test provider called \"Sentinel ZZSelftest\", verify it in Excel and OneDrive, then delete it.\n\nThe workbook is backed up first. Make sure the master Excel file is closed.\n\nRun it?")) return;
      run("full");
    };
  }
  // Pull the latest roster + expiry dates straight from the master Excel on demand.
  function syncFromExcel() {
    if (!isAdmin()) { toast("Admins only."); return; }
    toast("Syncing from the master Excel…");
    // force=1 bypasses the server's 60s regen throttle — a manual click must always do real
    // work, even if an automatic on-open sync just ran a few seconds ago.
    fetch("/api/data?regen=1&force=1", { method: "POST" }).then(r => r.json()).then(d => {
      if (d.error) { toast(isLockError(d.error) ? "⚠ The master Excel is open right now — close it and try again." : ("Sync failed: " + d.error)); return; }
      return fetch("/api/data").then(r => r.json()).then(j => {
        if (j && j.items) {
          window.SENTINEL_SEED = j; buildData(); render();
          var dd = d.delta || {};
          toast('Excel · '+(dd.dates||0)+' dates read · '+(typeof dd.staff==='number'?dd.staff+' staff records':(dd.staff||'Staff refresh unconfirmed')));
        }
      });
    }).catch(e => toast("Sync failed: " + (e.message || e)));
  }
  function addProviderRequest(f, l, em, force) {
    // Put the Add button back if we stop without closing the modal, so a failed attempt can be
    // retried (it is disabled on click to prevent a double-submit rewriting the workbook twice).
    const reEnable = () => { const b = $("#pAddGo"); if (b) { b.disabled = false; b.textContent = "Add to roster"; } };
    fetch("/api/data?roster=add", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ first: f, last: l, email: em || undefined, force: !!force }) })
        // A 504/500 with a non-JSON body would otherwise reject with "Unexpected token '<'",
        // which reads like a client bug and hides that the Excel write may well have committed.
        .then(r => r.json().catch(() => ({ ok: false, error: "The server did not respond properly (HTTP " + r.status + "). The provider MAY have been added — click 'Sync from Excel' and check before retrying." })))
        .then(d => {
          if (!d.ok) {
            reEnable();
            if (isLockError(d.error)) { toast("⚠ The master Excel is open right now — close WCGTX Physician Roster.xlsx in Excel (desktop + any browser tab), wait a few seconds, then try again."); return; }
            // 409: name already present in the active sheet. Offer to add anyway (true duplicate name).
            if (/already present/i.test(d.error || "")) {
              if (confirm('"' + f + " " + l + '" is already in the active roster.\n\nAdd a second row with the same name anyway? (Use this only for true duplicate-named providers — the dashboard will treat them as one entity.)')) {
                addProviderRequest(f, l, em, true);
                return;
              }
              toast("Add cancelled."); return;
            }
            toast("Add failed: " + (d.error || "unknown")); return;
          }
          const folderMsg = d.folder && d.folder.ok ? " folder ✓" : (d.folder ? " folder ✗ " + (d.folder.error || "") : "");
          closeModal(); toast("✓ Added to roster." + folderMsg + " Refreshing dashboard…");
          // Trigger an instant regen so the new provider appears now, not at next cron run.
          return fetch("/api/data?regen=1&force=1", { method: "POST" }).catch(()=>{}).then(()=>{
            // Re-fetch /api/data and rebuild
            return fetch("/api/data").then(r=>r.json()).then(d=>{ if(d&&d.items){window.SENTINEL_SEED=d; buildData(); render(); toast("✓ "+f+" "+l+" added — dashboard updated."); }});
          });
        })
        .catch(e => { reEnable(); toast("Add failed: " + (e.message || e)); });
  }
  function deleteProviderHard(name, entityKey) {
    if (!isAdmin()) { toast("Admins only."); return; }
    const { first, last } = splitName(name);
    if (!confirm('PERMANENTLY DELETE "' + name + '" from the roster?\n\nThis removes them from BOTH WCGTX Credentials and Inactive Providers sheets in the master Excel. The row is logged to the Recycle bin and can be restored within ~200 deletes.\n\nUse "📦 Mark inactive" if you just want to deactivate them.')) return;
    toast("Deleting from the master roster…");
    fetch("/api/data?roster=delete", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ first, last, entityKey: entityKey || "" }) })
      .then(r => r.json())
      .then(d => {
        if (!d.ok) {
          if (isLockError(d.error)) { toast("⚠ The master Excel is open right now — close WCGTX Physician Roster.xlsx in Excel (desktop + any browser tab), wait a few seconds, then try again."); return; }
          let msg = "Delete failed: " + (d.error || "unknown"); if (d.tried) msg += '\nLooked up: last="' + d.tried.last + '", first="' + d.tried.first + '", entityKey="' + d.tried.entityKey + '"'; toast(msg); return;
        }
        console.log("[delete provider]", d);
        const snapMsg = d.snapshot && d.snapshot.ok ? (" backup ✓") : (d.snapshot ? (" backup ✗ " + (d.snapshot.error || "")) : "");
        const folderMsg = d.folder && d.folder.ok ? (d.folder.note ? "" : " folder ✓") : (d.folder ? (" folder ✗ " + (d.folder.status || "") + " " + (d.folder.error || "")) : "");
        var vmsg = (d.trashVerified === undefined || d.trashVerified === null) ? "" : (", verified " + d.trashVerified);
        if (d.warning) toast("⚠ Deleted but " + d.warning + snapMsg + folderMsg);
        else toast("✓ Deleted (" + d.removedRows + " row, trash " + (d.trashEntries || 0) + vmsg + ")" + snapMsg + folderMsg);
        return fetch("/api/data?regen=1&force=1", { method: "POST" }).catch(()=>{}).then(()=>{
          return fetch("/api/data").then(r=>r.json()).then(d=>{ if(d&&d.items){window.SENTINEL_SEED=d; buildData(); navigate([]); render(); toast("✓ " + name + " permanently deleted. Recoverable from Recycle bin."); }});
        });
      })
      .catch(e => toast("Delete failed: " + (e.message || e)));
  }
  function openRecycleBin() {
    if (!isAdmin()) { toast("Admins only."); return; }
    toast("Loading recycle bin…");
    fetch("/api/data?roster=trash&_t=" + Date.now(), { cache: "no-store" }).then(r => r.json()).then(t => {
      console.log("[recycle bin] raw response:", t);
      const entries = (t && t.entries) || [];
      const errLine = (t && t.error) ? '<div class="empty" style="padding:30px"><h3>Couldn\'t load recycle bin</h3><p>Server said: ' + esc(t.error) + '</p></div>' : null;
      const body = entries.length
        ? '<div class="item-sub" style="margin-bottom:12px">Deleted providers. The most recent 200 are listed here. <b>Restore</b> puts each row back in the sheet it was deleted from — so someone deleted while inactive comes back inactive (tick “Show inactive” to see them). Note: their OneDrive folder is not recreated; recover that from the SharePoint recycle bin.</div>' +
          '<div style="display:flex;flex-direction:column;gap:8px">' +
          entries.map(e => '<div style="display:flex;align-items:center;gap:10px;padding:10px 12px;border:1px solid var(--hair);border-radius:10px;background:var(--surface-solid)">' +
            '<div style="flex:1"><div style="font-weight:700">' + esc(e.entity || "(unnamed)") + '</div>' +
            '<div class="item-sub" style="font-size:12px">deleted ' + esc(new Date(e.deletedAt).toLocaleString()) + ' by ' + esc(e.deletedBy || "—") + ' · ' + (e.rows ? e.rows.length : 0) + ' row(s)</div></div>' +
            '<button class="icon-btn" data-rid="' + esc(e.id) + '">↺ Restore</button></div>').join("") +
          '</div>'
        : (errLine || '<div class="empty" style="padding:30px"><h3>Recycle bin is empty</h3><p>No providers have been hard-deleted yet. Deleted providers show up here with a Restore button.</p></div>');
      openModal("Recycle bin (deleted providers)", body);
      [...$("#modalInner").querySelectorAll("[data-rid]")].forEach(b => b.onclick = () => {
        const id = b.dataset.rid;
        if (!confirm("Restore this provider to the active roster?")) return;
        b.disabled = true; b.textContent = "Restoring…";
        fetch("/api/data?roster=restore", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id }) })
          .then(r => r.json()).then(d => {
            if (!d.ok) { toast("Restore failed: " + (d.error || "unknown")); b.disabled = false; b.textContent = "↺ Restore"; return; }
            closeModal(); toast("✓ Restored " + d.entity + ". Refreshing…");
            return fetch("/api/data?regen=1&force=1", { method: "POST" }).catch(()=>{}).then(()=>{
              return fetch("/api/data").then(r=>r.json()).then(d=>{ if(d&&d.items){window.SENTINEL_SEED=d; buildData(); render(); }});
            });
          }).catch(e => toast("Restore failed: " + (e.message || e)));
      });
    }).catch(() => toast("Couldn't load recycle bin."));
  }
  // ---- Facility folder management (admin): add / delete / restore folders in a facility's
  //      SharePoint State Readiness tree. Mirrors the provider Add + Recycle bin experience. ----
  var FAC_INPUT = 'width:100%;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)';
  function openFacilityFolders(facility) {
    if (!isAdmin()) { toast("Admins only."); return; }
    function paint(folders) {
      var list = folders.length
        ? folders.map(function (n) {
            return '<div style="display:flex;align-items:center;gap:10px;padding:9px 12px;border:1px solid var(--hair);border-radius:10px;background:var(--surface-solid)">' +
              '<div style="flex:1;font-weight:600">📁 ' + esc(n) + '</div>' +
              '<button class="icon-btn danger" data-del="' + esc(n) + '">🗑 Delete</button></div>';
          }).join("")
        : '<div class="item-sub">No folders here yet.</div>';
      openModal("Add / manage folders — " + esc(facility),
        '<div class="item-sub" style="margin-bottom:10px">Folders live in SharePoint under <b>State Readiness › ' + esc(facility) + '</b>. A new folder shows on the dashboard within ~45s. Deleting moves it to the Recycle bin (its files are kept and it can be restored).</div>' +
        '<div style="display:flex;gap:8px;margin-bottom:14px"><input id="facNew" placeholder="New folder name" style="' + FAC_INPUT + ';flex:1"><button class="save" id="facAdd" style="white-space:nowrap">＋ Add folder</button></div>' +
        '<div style="display:flex;flex-direction:column;gap:8px">' + list + '</div>');
      $("#facAdd").onclick = function () {
        var name = ($("#facNew").value || "").trim();
        if (!name) { toast("Enter a folder name."); return; }
        $("#facAdd").disabled = true;
        fetch("/api/data?facility=add", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ facility: facility, name: name }) })
          .then(function (r) { return r.json(); }).then(function (d) {
            if (!d.ok) { toast("Add failed: " + (d.error || "unknown")); $("#facAdd").disabled = false; return; }
            toast("✓ Folder created — showing on the dashboard within ~45s."); fetch("/api/scan").catch(function () {}); load();
          }).catch(function (e) { toast("Add failed: " + (e.message || e)); $("#facAdd").disabled = false; });
      };
      [].forEach.call($("#modalInner").querySelectorAll("[data-del]"), function (btn) {
        btn.onclick = function () {
          var name = btn.dataset.del;
          if (!confirm('Delete folder "' + name + '"?\n\nIt moves to the Recycle bin and can be restored. Its files are kept.')) return;
          btn.disabled = true; btn.textContent = "Deleting…";
          fetch("/api/data?facility=delete", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ facility: facility, name: name }) })
            .then(function (r) { return r.json(); }).then(function (d) {
              if (!d.ok) { toast("Delete failed: " + (d.error || "unknown")); btn.disabled = false; btn.textContent = "🗑 Delete"; return; }
              toast("✓ Deleted (recoverable from Recycle bin)."); fetch("/api/scan").catch(function () {}); load();
            }).catch(function (e) { toast("Delete failed: " + (e.message || e)); btn.disabled = false; btn.textContent = "🗑 Delete"; });
        };
      });
    }
    function load() {
      toast("Loading folders…");
      fetch("/api/data?facility=list&_t=" + Date.now(), { method: "POST", cache: "no-store", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ facility: facility }) })
        .then(function (r) { return r.json(); }).then(function (d) { if (d.folders) paint(d.folders); else { toast("Couldn't load: " + (d.error || "")); paint([]); } })
        .catch(function () { toast("Couldn't load folders."); });
    }
    load();
  }
  function openFacilityRecycleBin(facility) {
    if (!isAdmin()) { toast("Admins only."); return; }
    toast("Loading recycle bin…");
    fetch("/api/data?facility=trash&_t=" + Date.now(), { cache: "no-store" }).then(function (r) { return r.json(); }).then(function (t) {
      var entries = ((t && t.entries) || []).filter(function (e) { return !facility || e.facility === facility; });
      var body = entries.length
        ? '<div class="item-sub" style="margin-bottom:12px">Deleted folders for <b>' + esc(facility) + '</b>. Restore puts a folder (and its files) back.</div>' +
          '<div style="display:flex;flex-direction:column;gap:8px">' +
          entries.map(function (e) {
            return '<div style="display:flex;align-items:center;gap:10px;padding:10px 12px;border:1px solid var(--hair);border-radius:10px;background:var(--surface-solid)">' +
              '<div style="flex:1"><div style="font-weight:700">📁 ' + esc(e.name) + '</div>' +
              '<div class="item-sub" style="font-size:12px">deleted ' + esc(new Date(e.deletedAt).toLocaleString()) + ' by ' + esc(e.deletedBy || "—") + '</div></div>' +
              '<button class="icon-btn" data-rid="' + esc(e.id) + '">↺ Restore</button></div>';
          }).join("") + '</div>'
        : '<div class="empty" style="padding:30px"><h3>Recycle bin is empty</h3><p>No deleted folders for ' + esc(facility) + '.</p></div>';
      openModal("Recycle bin — " + esc(facility), body);
      [].forEach.call($("#modalInner").querySelectorAll("[data-rid]"), function (b) {
        b.onclick = function () {
          var id = b.dataset.rid;
          if (!confirm("Restore this folder?")) return;
          b.disabled = true; b.textContent = "Restoring…";
          fetch("/api/data?facility=restore", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: id, facility: facility }) })
            .then(function (r) { return r.json(); }).then(function (d) {
              if (!d.ok) { toast("Restore failed: " + (d.error || "unknown")); b.disabled = false; b.textContent = "↺ Restore"; return; }
              closeModal(); toast("✓ Restored " + d.name + " — showing within ~45s."); fetch("/api/scan").catch(function () {});
            }).catch(function (e) { toast("Restore failed: " + (e.message || e)); b.disabled = false; b.textContent = "↺ Restore"; });
        };
      });
    }).catch(function () { toast("Couldn't load recycle bin."); });
  }
  function removeProviderFromRoster(name, entityKey) {
    if (!isAdmin()) { toast("Admins only."); return; }
    const { first, last } = splitName(name);
    if (!confirm('Move "' + name + '" to Inactive Providers in the master Excel?\n\nTheir records stay in the dashboard but the provider is marked inactive going forward. You can re-activate later by editing the Excel directly.')) return;
    toast("Updating the master roster…");
    // Pass entityKey so the server can match the row regardless of how the display name splits.
    fetch("/api/data?roster=remove", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ first, last, entityKey: entityKey || "" }) })
      .then(r => r.json())
      .then(d => {
        if (!d.ok) {
          if (isLockError(d.error)) { toast("⚠ The master Excel is open right now — close WCGTX Physician Roster.xlsx in Excel (desktop + any browser tab), wait a few seconds, then try again."); return; }
          let msg = "Remove failed: " + (d.error || "unknown");
          if (d.tried) msg += '\nLooked up: last="' + d.tried.last + '", first="' + d.tried.first + '"';
          if (d.sample && d.sample.length) msg += "\nSample rows from sheet: " + d.sample.slice(0, 3).map(r => r.last + ", " + r.first).join(" | ");
          console.warn("[delete provider]", d);
          toast(msg);
          return;
        }
        toast("✓ Moved to inactive. Refreshing dashboard…");
        return fetch("/api/data?regen=1&force=1", { method: "POST" }).catch(()=>{}).then(()=>{
          return fetch("/api/data").then(r=>r.json()).then(d=>{ if(d&&d.items){window.SENTINEL_SEED=d; buildData(); navigate([]); render(); toast("✓ "+name+" marked inactive."); }});
        });
      })
      .catch(e => toast("Remove failed: " + (e.message || e)));
  }
  function renderHierarchy(c, arr, tab) {
    dateStyles();
    if (!state.drill || state._drillTab !== tab) { state.drill = []; state._drillTab = tab; }
    let sg = subgroupsFor(tab);
    if (tab === 'provider' || tab === 'staff' || tab === 'other') {
      const classify = i => {
        if (tab === 'other') return opsGroup(i);
        if (i.supplemental && !i._edited) return 'Scanned dates to verify';
        if (tab === 'staff') return staffGroup(i);
        const idx = PHASE_OF[i.category] == null ? i.phaseIdx : PHASE_OF[i.category];
        return SOP_PHASES[idx] ? SOP_PHASES[idx][0] : 'Other credentials';
      };
      const labels = [...new Set(arr.map(classify))].sort();
      sg = {order:labels.map(s=>[s]), of:{}, other:'Additional records', index:i=>labels.indexOf(classify(i))};
    }
    const tabLabel = tab === "provider" ? "Providers" : tab === "staff" ? "Staff" : tab === "facility" ? "Facilities" : "Operational Readiness";
    const groups = {};
    arr.forEach(i => (groups[cardName(i)] = groups[cardName(i)] || []).push(i));

    // A known site must remain visible even before its first facility document arrives.
    // Do not pretend an empty checklist is survey-ready, or inject it into filtered results.
    if (tab === "facility" && !state.status && !state.category && !(state.search || "").trim()) {
      const sites = (window.SENTINEL_SEED && window.SENTINEL_SEED.facilities) || [];
      sites.filter(n=>!/^Urgent Care (Ennis|Plano)$/i.test(n)).forEach(name => {
        if (state.facility === "all" || state.facility === name) groups[name] = groups[name] || [];
      });
    }

    // flow-chart breadcrumb + back
    const trail = [tabLabel].concat(state.drill);
    const flow = el("div", "flow");
    if (state.drill.length) {
      const back = el("button", "flow-back", "‹ Back");
      back.onclick = () => navigate(state.drill.slice(0, -1));
      flow.appendChild(back);
    }
    trail.forEach((label, i) => {
      if (i) flow.insertAdjacentHTML("beforeend", '<span class="flow-arrow">→</span>');
      const node = el("button", "flow-node" + (i === trail.length - 1 ? " active" : ""), esc(label));
      if (i < trail.length - 1) node.onclick = () => navigate(state.drill.slice(0, i));
      flow.appendChild(node);
    });
    c.appendChild(flow);
    if (!state.search && !state.status && !state.quickView && tab === 'facility' && state.drill.length === 1) reviewPanel(c,state.drill[0]);
    if (tab === 'facility' && !state.drill.length && !state.search) c.appendChild(el('p','item-sub','Review dated Dec 23, 2026 · Expand an item for evidence. Readiness remains unverified.'));
    if (tab === 'other' && !state.drill.length && !state.search) c.appendChild(el('p','item-sub','Select a row for evidence. Past due refers to the tracker date.'));

    const grid = el("div", "hgrid hgrid-wide" + (state._flip ? " flip-in" : ""));
    state._flip = false;

    const searching = (state.search || "").trim().length > 0;
    if (searching) {
      // Search flattens to matching DOCUMENTS within the current scope (whole tab, or the
      // drilled-in entity) so you can find a file without knowing its folder.
      const scoped = state.drill.length ? arr.filter(i => cardName(i) === state.drill[0]) : arr;
      if (state.drill.length) c.appendChild(entityHeader(state.drill[0], groups[state.drill[0]] || [], tab));
      const sh = el("div", "srch-head");
      sh.innerHTML = '<b>' + scoped.length + '</b> result' + (scoped.length === 1 ? "" : "s") + ' for “' + esc(state.search) + '” in ' + esc(state.drill.length ? state.drill[0] : tabLabel);
      c.appendChild(sh);
      sortDocs(scoped).forEach(it => grid.appendChild(docTile(it, !state.drill.length)));
      if (!scoped.length) grid.innerHTML = '<div class="hempty">No matches for “' + esc(state.search) + '”. Try fewer words.</div>';
    } else if (state.drill.length === 0) {
      grid.classList.add("hgrid-wide");
      if (tab === "provider" && isAdmin()) {
        const add = el("div", "tile tile-add");
        add.innerHTML = '<div class="add-plus">＋</div><div class="tile-nm">Add provider</div><div class="tile-meta">Writes a new row to the master Excel roster</div>';
        add.onclick = addProviderToRoster;
        grid.appendChild(add);
        const bin = el("div", "tile tile-add tile-bin");
        bin.innerHTML = '<div class="add-plus">🗑</div><div class="tile-nm">Recycle bin</div><div class="tile-meta">Restore providers you\'ve deleted</div>';
        bin.onclick = openRecycleBin;
        grid.appendChild(bin);
      }
      if(tab==='other'){
        grid.className='sd-grid';
        sortedEntityNames(groups).forEach(name=>{if(groups[name].length)grid.appendChild(operationsCard(name,groups[name]))});
      }else if(tab==='facility'){
        grid.className='sd-grid';
        sortedEntityNames(groups).forEach(name=>{if(!groups[name].length)return;if(!state.status&&!state.search&&!state.quickView)reviewPanel(grid,name,true);else grid.appendChild(expiryList(name,groups[name],true))});
      }else sortedEntityNames(groups).forEach((name, i) => grid.appendChild(entityTile(name, groups[name], tab, i + 1)));
      if (!grid.children.length) grid.innerHTML = '<div class="hempty">No matching items.</div>';
    } else {
      const entity = state.drill[0];
      const items = groups[entity] || [];
      c.appendChild(entityHeader(entity, items, tab));
      if (state.drill.length === 1 && sg) {
        const buckets = sg.order.map(() => []); const extra = [];
        items.forEach(it => {
          // Honor phaseIdx (set by the gap-fill scanner) so supplemental files bucket under
          // their folder section instead of "Other".
          const idx = sg.index ? sg.index(it) : (typeof it.phaseIdx === "number") ? it.phaseIdx : sg.of[it.category];
          if (idx == null || idx >= sg.order.length) extra.push(it); else buckets[idx].push(it);
        });
        sg.order.forEach(([label], idx) => { if (buckets[idx].length) grid.appendChild(sectionTile(label, buckets[idx], entity)); });
        if (extra.length) grid.appendChild(sectionTile(sg.other, extra, entity));
      } else {
        let docs = items;
        if (sg && state.drill.length === 2) {
          const secLabel = state.drill[1];
          docs = items.filter(it => {
            // Use phaseIdx (gap-fill supplementals) first, else fall back to category lookup.
            const idx = sg.index ? sg.index(it) : (typeof it.phaseIdx === "number") ? it.phaseIdx : sg.of[it.category];
            return (idx == null || idx >= sg.order.length ? sg.other : sg.order[idx][0]) === secLabel;
          });
        }
        sortDocs(docs).forEach(it => grid.appendChild(docTile(it)));
        if (!docs.length) grid.innerHTML = '<div class="hempty">No documents here yet.</div>';
      }
    }
    // Facility/Other drill: admin tiles to add folders + recycle bin (OneDrive-synced), scoped
    // to the drilled-in facility. Prepended so they lead the grid.
    if (isAdmin() && state.drill.length === 1 && (tab === "facility" || tab === "other") && !(state.search || "").trim()) {
      const fent = state.drill[0];
      if(tab==='other'){
        const addDate=el('button','tile tile-add','<div class="tile-nm">＋ Add deadline</div><div class="tile-meta">Track a date with or without proof</div>');
        addDate.onclick=()=>openDrawer(null,true);
        grid.appendChild(addDate);
      }
      const fbin = el("div", "tile tile-add tile-bin");
      fbin.innerHTML = '<div class="add-plus">🗑</div><div class="tile-nm">Recycle bin</div><div class="tile-meta">Restore deleted folders</div>';
      fbin.onclick = () => openFacilityRecycleBin(fent);
      grid.appendChild(fbin);
      const fmf = el("div", "tile tile-add");
      fmf.innerHTML = '<div class="add-plus">📁</div><div class="tile-nm">Add / manage folders</div><div class="tile-meta">Create or delete folders in OneDrive</div>';
      const library = el("button", "tile tile-add");
      library.innerHTML = '<div class="tile-nm">All SharePoint files</div><div class="tile-meta">Live inventory including history and ZIP contents</div>';
      const showFiles = async (meetingsOnly) => {
        const title = (meetingsOnly ? 'QAPI meetings · ' : 'All SharePoint files · ') + esc(fent);
        openModal(title, '<div id="liveInventory">Reading facility folders…</div>');
        const host = document.getElementById("liveInventory");
        try {
          const response = await fetch("/api/data?facility=inventory", { method: "POST", cache: "no-store", headers: { "Content-Type": "application/json" }, body: JSON.stringify({facility: fent}) });
          if (!response.ok) throw Error("Inventory unavailable (" + response.status + ")");
          const { files: inventory, errors } = await response.json();
          const files=meetingsOnly ? inventory.filter(f=>/qapi|quality improvement/i.test(f.path) && /agenda|minutes|mtg|meeting|qapi/i.test(f.path.split('/').pop())) : inventory;
          const grouped = new Map();
          for (const f of files.sort((a,b) => a.path.localeCompare(b.path))) {
            const key = f.hash ? f.size + ":" + f.hash : f.url;
            if (!grouped.has(key)) grouped.set(key, []);
            grouped.get(key).push(f);
          }
          host.innerHTML = '<p>Live storage inventory. Historical files are included. Listing a file does not verify a credential. Similar copies are grouped by size and SharePoint hash.</p><input type="search" aria-label="Filter facility files" placeholder="Search files and ZIP contents" style="width:100%;padding:10px"><p role="status"></p><div></div>';
          const field = host.querySelector("input"), list = host.lastElementChild;
          function draw() {
            const q = field.value.trim().toLowerCase();
            const hits = [...grouped.values()].filter(g => g.some(f => [f.path,...(f.members || [])].join(" ").toLowerCase().includes(q)));
            host.querySelector('[role="status"]').textContent = hits.length + " groups · " + files.length + " file paths" + (errors.length ? " · Incomplete listing: " + errors.join(", ") : "");
            const folders=new Map();
            for(const group of hits){
              const name=group[0].path.split('/').pop();
              const short=name.match(/(?:^|\D)\d{1,2}[_.-]\d{1,2}[_.-](2\d)(?:\D|$)/);
              const year=(name.match(/20[12]\d/)||[short?'20'+short[1]:'Undated'])[0];
              const label=meetingsOnly ? /template/i.test(name)?'Templates':year+' · '+(/agenda/i.test(name)?'Agendas':/minutes/i.test(name)?'Minutes':/data|numbers/i.test(name)?'Data':'Reports and attachments') : group[0].path.split('/')[0];
              if(!folders.has(label))folders.set(label,[]);folders.get(label).push(group);
            }
            list.replaceChildren();
            for(const [label,groups] of [...folders].sort((a,b)=>meetingsOnly?Number(/^20/.test(b[0]))-Number(/^20/.test(a[0]))||b[0].localeCompare(a[0]):a[0].localeCompare(b[0]))){
              const d=el('details'); d.style.padding='10px 0';d.open=!!q;
              d.innerHTML='<summary style="cursor:pointer;font-weight:650">'+esc(label)+' · '+groups.length+'</summary>';
              for(const group of groups){
                const row=el('section');row.style.cssText='padding:10px;overflow-wrap:anywhere;border-bottom:1px solid var(--hair)';
                const copies=el('details','','<summary>Additional locations</summary>');
                group.forEach((f,j)=>{const link=el('a','',esc(meetingsOnly&&!j?f.path.split('/').pop():f.path));link.href=f.url;link.target='_blank';link.rel='noopener noreferrer';link.style.cssText='display:block;color:inherit;text-decoration:underline';(j?copies:row).appendChild(link)});
                if(group.length>1)row.appendChild(copies);
                const zip=group.find(f=>f.members&&f.members.length);if(zip)for(const m of zip.members)row.appendChild(el('div','','Inside ZIP · '+esc(m)));
                d.appendChild(row);
              }list.appendChild(d);
            }
          }
          field.oninput = draw; draw();
        } catch (err) { host.textContent = "Could not load live inventory. " + err.message; }
      };
      if (tab === 'facility') {
        library.onclick=()=>showFiles(false);
        const qapi=el('button','tile tile-add','<div class="tile-nm">QAPI meetings</div><div class="tile-meta">Live agendas, minutes and data by year</div>');
        qapi.onclick=()=>showFiles(true);grid.appendChild(qapi);grid.appendChild(library);
      }
      fmf.onclick = () => openFacilityFolders(fent);
      grid.appendChild(fmf);
      // No "Sync documents" tile. Document syncing is automatic — the master folder is pulled
      // in and filed every 15 minutes by tools/sync-master.js, so a button asking someone to
      // trigger it by hand is a chore the system should not be handing back to the user.
    }
    c.appendChild(grid);
    if (state.drill.length === 1 && !searching && !state.status && !state.quickView) fileFolders(c,tab,state.drill[0]);

    if (!window.__hescBound) {
      window.__hescBound = true;
      document.addEventListener("keydown", (e) => {
        if (e.key !== "Escape") return;
        const dr = $("#drawer"); if (dr && dr.getAttribute("aria-hidden") === "false") return;
        const md = $("#modal"); if (md && getComputedStyle(md).display !== "none") return;
        if (state.drill && state.drill.length) { e.preventDefault(); navigate(state.drill.slice(0, -1)); }
      });
    }
  }

  function itemRow(it) {
    const st = computeStatus(it);
    const row = el("div", "item-row" + (state.selection.has(it.id) ? " selected" : ""));
    const sub = [it.authority, it.number ? "#" + it.number : ""].filter(Boolean).join(" · ");
    const proofBadge = it.isFile
      ? '<span class="proof-badge has" title="Proof document attached">📄 Proof</span>'
      : (it.centralProof ? '<span class="proof-badge has" title="Covered by a carrier-level policy from the COI roster">🛡 Via roster</span>'
      : (it.isFile === false ? '<span class="proof-badge no" title="No proof document attached — click to attach">⚠ No proof</span>' : ""));
    const ver = OVERLAY.verified[it.id];
    const verBadge = ver ? '<span class="proof-badge has" title="Reviewed by ' + esc(ver.by || "") + ' on ' + esc(ver.at || "") + '" style="background:#dcfce7;color:#166534;border-color:#bbf7d0">✅ Verified</span>' : "";
    row.innerHTML =
      (state.selectMode ? '<input type="checkbox" class="row-check"' + (state.selection.has(it.id) ? " checked" : "") + '>' : "") +
      '<div class="ico s-' + st.key + '"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div>' +
      '<div class="main"><div class="item-cat">' + esc(it.category) + '</div><div class="item-sub">' + esc(sub || it.notes || "") + '</div></div>' +
      verBadge + proofBadge +
      '<div class="item-when">' + (it.expires ? fmtD(it.expires) : (it.permanent ? "No expiry" : "—")) + (st.startBy && st.key !== "good" && st.key !== "permanent" ? '<small>renew by ' + fmtD(st.startBy.toISOString().slice(0, 10)) + '</small>' : "") + '</div>' +
      '<div class="countdown s-' + st.key + '" style="background:none;border:none;padding:0">' + countdownText(st) + '</div>' +
      '<div class="status-badge s-' + st.key + '">' + st.label + '</div>' +
      (it.scope !== "provider" ? '<button class="star irowmail" title="Email me this item" style="font-size:15px">✉</button>' : "") +
      '<button class="star' + (isWatched(it.id) ? " on" : "") + '" title="Watch this item">' + (isWatched(it.id) ? "★" : "☆") + '</button>';
    const star = row.querySelector(".star:last-child");
    star.onclick = (e) => { e.stopPropagation(); toggleWatch(it.id); render(); };
    const irm = row.querySelector(".irowmail");
    if (irm) irm.onclick = (e) => { e.stopPropagation(); emailGroupToSelf(it.entity + " — " + it.category, [it]); };
    const cb = row.querySelector(".row-check");
    if (cb) cb.onclick = (e) => { e.stopPropagation(); if (state.selection.has(it.id)) state.selection.delete(it.id); else state.selection.add(it.id); renderContent(); };
    row.onclick = () => { if (state.selectMode) { if (state.selection.has(it.id)) state.selection.delete(it.id); else state.selection.add(it.id); renderContent(); } else openDrawer(it, false); };
    return row;
  }

  function renderTimeline(arr) {
    const wrap = el("div", "timeline");
    // Require a PARSEABLE date, not just a truthy one — a single unparseable expiry (an old
    // hand-typed value like "pending") used to throw inside the loop below and blank the whole view.
    const dated = arr.filter(i => i.expires && parseD(i.expires)).sort((a, b) => parseD(a.expires) - parseD(b.expires));
    if (!dated.length) { wrap.innerHTML = '<div class="empty">No dated items to plot.</div>'; return wrap; }
    let curMonth = "";
    dated.forEach(it => {
      const d = parseD(it.expires);
      const mk = d.toLocaleDateString("en-US", { month: "long", year: "numeric" });
      if (mk !== curMonth) { curMonth = mk; wrap.appendChild(el("div", "tl-month", mk)); }
      const st = computeStatus(it);
      const item = el("div", "tl-item");
      item.innerHTML = '<div class="tl-date s-' + st.key + '" style="background:none;border:none">' + d.getDate() + '<small>' + d.toLocaleDateString("en-US", { month: "short" }) + '</small></div>' +
        '<div class="ico s-' + st.key + '"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div>' +
        '<div style="flex:1"><div class="item-cat">' + esc(it.category) + '</div><div class="item-sub">' + esc(it.entity) + '</div></div>' +
        '<div class="status-badge s-' + st.key + '">' + countdownText(st) + '</div>';
      item.onclick = () => openDrawer(it, false);
      wrap.appendChild(item);
    });
    return wrap;
  }

  // ================= DRAWER =================
  let drawerItem = null;
  function encodePath(p) { return p.split("/").map(s => s === ".." || s === "." ? s : encodeURIComponent(s)).join("/"); }
  // Turn a matched local-disk proof path ("../..WCGTX Master Physician File/.../x.pdf")
  // into its SharePoint web link, so it opens from any computer in the cloud.
  function sharePointLink(localRaw) {
    const HOST = "https://wcgtx-my.sharepoint.com", PERS = "/personal/sfarooqui_wcgtx_com";
    const DOC = PERS + "/Documents/WCGTX Phyicians_04.08.2020/";
    const rel = String(localRaw).replace(/^(\.\.\/)+/, "");
    const server = DOC + rel;
    const parent = server.slice(0, server.lastIndexOf("/"));
    return HOST + PERS + "/_layouts/15/onedrive.aspx?id=" + encodeURIComponent(server) + "&parent=" + encodeURIComponent(parent);
  }

  function openDrawer(it, isNew) {
    drawerItem = it;
    const d = $("#drawer"); d.classList.add("show"); $("#drawerBack").classList.add("show");
    if (isNew) return renderDrawerEdit({ scope: state.tab, entity: state.drill[0]||"", category: "", authority: "", number: "", expires: "", issued: "", renewalLeadDays: 60, notes: "", active: true, id: "new-" + Date.now() }, true);
    renderDrawerView(it);
  }
  function closeDrawer() { $("#drawer").classList.remove("show"); $("#drawerBack").classList.remove("show"); drawerItem = null; }

  function docSection(it) {
    let raw = it.fileLink || "";
    // Cloud: a MATCHED proof still pointing at a local-disk path → build its SharePoint
    // web link so it opens from anywhere (instead of the old dead-end "stored locally" note).
    if (CLOUD && it.isFile && raw.indexOf("../") === 0 && !/^https?:/i.test(raw)) {
      raw = sharePointLink(raw);
    }
    const isUrl = /^https?:/i.test(raw);
    const openable = isUrl || (!CLOUD && it.isFile);
    if (!openable) {
      const action = READONLY ? '' : (CLOUD
        ? '<div class="item-sub" style="margin-top:4px">File the renewal in the master folder; Sentinel will attach it automatically.</div>'
        : '<button class="doc-link ghost" id="dAttach">Attach document</button>');
      return '<div class="dfield"><div class="dl">Proof document</div>' +
        '<div class="item-sub" style="margin-bottom:8px">⚠️ No proof document attached yet for this item.</div>' + action + '</div>';
    }
    const fileHref = isUrl ? raw : encodePath(raw);
    // "Open in Outlook" = open in the Microsoft 365 web (Office/OneDrive) viewer, where the user is signed in.
    // The document URL comes from /api/uploads-map. Even though that route is private and pins
    // links to WCGTX SharePoint, treat stored URLs as untrusted input: a malformed value could break
    // out of this href attribute and run script in the admin's authenticated session. Escape it,
    // and only ever emit http(s) or a local file path — never javascript:/data:.
    const safeHref = /^\s*(https?:|\/|[A-Za-z]:|\\)/.test(fileHref) ? fileHref : "#";
    const viewerHref = safeHref === "#" ? "#" : safeHref + (safeHref.indexOf("?") >= 0 ? "&" : "?") + "web=1";
    // Inline preview only works for local PDFs; SharePoint blocks cross-origin framing,
    // so on cloud we skip the (always-blank) iframe and open straight in the M365 viewer.
    const inlinePdf = !CLOUD && /\.pdf(\?|#|$)/i.test(raw);
    const fname = it.uploadName || (isUrl ? "" : decodeURIComponent(raw.split("/").pop()));
    const preview = inlinePdf
      ? '<div class="pdf-frame"><div class="pdf-fallback"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6">' + ICONS.doc + '</svg>If this preview stays blank, click “Open file in Outlook”.</div>' +
        '<iframe src="' + esc(safeHref) + '#view=FitH&toolbar=1" title="Proof document preview" loading="lazy"></iframe></div>'
      : '';
    return '<div class="dfield"><div class="dl">Proof document</div>' +
      (fname ? '<div class="pdf-name">📄 ' + esc(fname) + '</div>' : '') + preview +
      '<div class="doc-btns"><a class="doc-link" href="' + esc(viewerHref) + '" target="_blank" rel="noopener"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>Open file in Outlook</a>' +
      '</div>' +
      '</div>';
  }
  function wireAttach(it) {
    const b = $("#dAttach"); if (!b) return;
    if (READONLY) { b.style.display = "none"; return; }
    b.onclick = () => openAttachPicker(it);
  }

  function renderDrawerView(it) {
    const st = computeStatus(it);
    const logs = (OVERLAY.logs[it.id] || []);
    const task = OVERLAY.tasks[it.id] || {};
    const ver = OVERLAY.verified[it.id];
    const statusOpt = s => '<option' + ((task.status || "none") === s ? " selected" : "") + '>' + s + '</option>';
    const f = (l, v) => '<div class="dfield"><div class="dl">' + l + '</div><div class="dv">' + v + '</div></div>';
    $("#drawer").innerHTML =
      '<div class="drawer-head"><div><div class="status-badge s-' + st.key + '" style="margin-bottom:8px">' + st.label + (st.days != null ? ' · ' + countdownText(st) : '') + '</div>' +
      '<div class="dh-cat">' + esc(it.category) + '</div><div class="dh-ent">' + esc(it.entity) + '</div></div>' +
      '<button class="drawer-close" id="dClose">×</button></div>' +
      '<div class="drawer-body">' +
      (it.authority ? f("Issuing authority", esc(it.authority)) : "") +
      (it.number ? f("ID / License number", esc(it.number)) : "") +
      f(it.scope==='other' ? 'Next due' : it.supplemental && !it._edited ? 'Scanned date · verify' : 'Expires', it.expires ? fmtD(it.expires) : (it.permanent ? "No expiry (permanent / on file)" : "—")) +
      (st.startBy && st.key !== "permanent" ? f(it.scope==='other' ? 'Start follow-up by' : 'Start renewal by', fmtD(st.startBy.toISOString().slice(0, 10)) + ' <span class="item-sub">(lead ' + (it.renewalLeadDays || 60) + ' days)</span>') : "") +
      (it.issued ? f(it.scope==='other' ? 'Original tracker date' : 'Issued / signed', fmtD(it.issued)) : "") +
      (it.docStatus ? f("Document status", esc(it.docStatus)) : "") +
      (it.notes ? f("Notes", esc(it.notes)) : "") +
      f("Scope", esc(it.scope) + (it.active === false ? " · inactive" : "")) +
      docSection(it) +
      '<div class="dfield"><div class="dl">Task / assignment</div>' +
      '<div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center">' +
      '<input id="tAssignee" placeholder="Assignee" value="' + esc(task.assignee || "") + '" style="flex:1;min-width:110px;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)">' +
      '<input id="tDue" type="date" value="' + esc(task.due || "") + '" style="padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)">' +
      '<select id="tStatus" style="padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)">' + ["none", "To-do", "In progress", "Done"].map(statusOpt).join("") + '</select>' +
      '<button class="icon-btn" id="tSave">Save</button></div></div>' +
      '<div class="dfield"><div class="dl">Review</div>' +
      (ver ? '<div class="item-sub" style="margin-bottom:8px">✅ Verified by <b>' + esc(ver.by || "") + '</b> on ' + esc(ver.at || "") + '</div>' : '<div class="item-sub" style="margin-bottom:8px">Not yet reviewed.</div>') +
      (READONLY ? '' : '<div style="display:flex;gap:6px"><button class="icon-btn" id="vMark">' + (ver ? "Re-verify (today)" : "✓ Mark verified") + '</button>' + (ver ? '<button class="icon-btn" id="vClear">Clear</button>' : '') + '</div>') +
      '</div>' +
      '<div class="dfield"><div class="dl">Renewal log</div><div id="logList">' + (logs.length ? logs.map(L => '<div class="log-entry">' + esc(L.text) + ' <small>— ' + L.date + '</small></div>').join("") : '<div class="item-sub">No log entries yet.</div>') + '</div>' +
      '<div style="display:flex;gap:6px;margin-top:8px"><input id="logIn" placeholder="Add a renewal note…" style="flex:1;padding:9px 11px;border-radius:9px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)"><button class="icon-btn" id="logAdd">Add</button></div></div>' +
      '</div>' +
      '<div class="drawer-actions">' + (READONLY ? "" : '<button id="dRenew" class="save">✓ Mark renewed</button><button id="dEdit">Edit</button>') + '<button id="dWatch">' + (isWatched(it.id) ? "★ Watching" : "☆ Watch") + '</button><button id="dIcs">Calendar (.ics)</button>' + (it.scope === "provider" ? '<button id="dEmail">✉️ Email provider</button>' : "") + (READONLY ? "" : '<button id="dDel" class="del">Delete</button>') + '</div>';
    $("#dClose").onclick = closeDrawer;
    if ($("#dEdit")) $("#dEdit").onclick = () => renderDrawerEdit(it, false);
    if ($("#dDel")) $("#dDel").onclick = () => { if (confirm("Delete this item?")) { deleteItem(it); } };
    $("#dIcs").onclick = () => exportICS(it);
    if ($("#dEmail")) $("#dEmail").onclick = () => openEmailTemplate(it);
    $("#dWatch").onclick = () => { toggleWatch(it.id); renderDrawerView(it); render(); };
    if ($("#dRenew")) $("#dRenew").onclick = () => markRenewed(it);
    if ($("#tSave")) $("#tSave").onclick = () => {
      const t = { assignee: $("#tAssignee").value.trim(), due: $("#tDue").value, status: $("#tStatus").value };
      if (!t.assignee && !t.due && (t.status === "none" || !t.status)) delete OVERLAY.tasks[it.id];
      else { if (t.status === "none") t.status = "To-do"; OVERLAY.tasks[it.id] = t; }
      saveOverlay(); render(); toast("Task saved.");
    };
    if ($("#vMark")) $("#vMark").onclick = () => { OVERLAY.verified[it.id] = { by: (CURRENT_USER && CURRENT_USER.label) || "Admin", at: new Date().toISOString().slice(0, 10) }; logAudit("verify", it, "marked reviewed/verified"); saveOverlay(); renderDrawerView(it); render(); toast("Marked verified."); };
    if ($("#vClear")) $("#vClear").onclick = () => { delete OVERLAY.verified[it.id]; saveOverlay(); renderDrawerView(it); render(); toast("Verification cleared."); };
    wireAttach(it);
    $("#logAdd").onclick = () => { const v = $("#logIn").value.trim(); if (!v) return; OVERLAY.logs[it.id] = (OVERLAY.logs[it.id] || []); OVERLAY.logs[it.id].push({ text: v, date: new Date().toISOString().slice(0, 10) }); saveOverlay(); renderDrawerView(it); };
    if (READONLY) {
      const t = $("#tSave"); if (t) t.closest(".dfield").style.display = "none";
      const la = $("#logAdd"); if (la) { la.style.display = "none"; if ($("#logIn")) $("#logIn").style.display = "none"; }
    }
  }

  function renderDrawerEdit(it, isNew) {
    const fld = (l, id, val, type) => '<div class="dfield"><div class="dl">' + l + '</div><input id="' + id + '" type="' + (type || "text") + '" value="' + esc(val == null ? "" : val) + '"></div>';
    $("#drawer").innerHTML =
      '<div class="drawer-head"><div><div class="dh-cat">' + (isNew ? "Add compliance item" : "Edit item") + '</div><div class="dh-ent">' + esc(it.entity || "") + '</div></div><button class="drawer-close" id="dClose">×</button></div>' +
      '<div class="drawer-body">' +
      '<div class="dfield"><div class="dl">Scope</div><select id="eScope"><option value="provider"' + (it.scope === "provider" ? " selected" : "") + '>Provider</option><option value="facility"' + (it.scope === "facility" ? " selected" : "") + '>Facility</option><option value="other"' + (it.scope === "other" ? " selected" : "") + '>Operational Readiness</option></select></div>' +
      fld("Entity (provider or facility name)", "eEntity", it.entity) +
      fld("Category", "eCat", it.category) +
      fld("Issuing authority", "eAuth", it.authority) +
      fld("ID / License number", "eNum", it.number) +
      fld(it.scope==="other"?"Tracker due date":"Expiration date", "eExp", it.expires, "date") +
      fld("Renewal lead days", "eLead", it.renewalLeadDays || 60, "number") +
      fld("Source folder / file (relative path)", "eLink", it.fileLink) +
      '<div class="dfield"><div class="dl">Notes</div><textarea id="eNotes" rows="3">' + esc(it.notes || "") + '</textarea></div>' +
      '</div>' +
      '<div class="drawer-actions"><button class="save" id="eSave">Save</button><button id="eCancel">Cancel</button></div>';
    $("#dClose").onclick = closeDrawer;
    if(isNew && it.scope==='other'){
      $('#eScope').disabled=true;$('#eEntity').readOnly=true;
      $('#eLead').value='30';
    }
    $("#eCancel").onclick = () => isNew ? closeDrawer() : renderDrawerView(it);
    $("#eSave").onclick = () => {
      const get = id => $(id).value.trim();
      const rec = Object.assign({}, it, {
        scope: $("#eScope").value, entity: get("#eEntity"), category: get("#eCat"), authority: get("#eAuth"),
        number: get("#eNum"), expires: get("#eExp") || null, renewalLeadDays: +get("#eLead") || 60,
        fileLink: get("#eLink"), notes: get("#eNotes"), _edited: true
      });
      if (!rec.entity || !rec.category) { toast("Entity and category are required."); return; }
      if(isNew && rec.scope==='other'){
        const norm=v=>String(v||'').toLowerCase().replace(/^inspection\s*[-–—:]\s*/,'').replace(/[^a-z0-9]/g,'');
        if(!rec.expires){toast('Enter the tracker due date.');return;}
        if(DATA.some(i=>i.scope===rec.scope&&i.entity===rec.entity&&norm(i.category)===norm(rec.category))){toast('Already tracked. Edit the existing record.');return;}
        if(!rec.fileLink)rec.isFile=false;
        rec.entityKey=DATA.find(i=>i.scope===rec.scope&&i.entity===rec.entity)?.entityKey||rec.entity;
      }
      saveItem(rec, isNew); logAudit(isNew ? "add" : "edit", rec); closeDrawer(); render(); toast(isNew ? "Item added." : "Changes saved.");
    };
  }

  function saveItem(rec, isNew) {
    const seedIds = new Set(((window.SENTINEL_SEED && window.SENTINEL_SEED.items) || []).map(i => i.id));
    if (isNew || !seedIds.has(rec.id)) {
      const i = OVERLAY.added.findIndex(a => a.id === rec.id);
      if (i >= 0) OVERLAY.added[i] = rec; else OVERLAY.added.push(rec);
    } else { OVERLAY.edits[rec.id] = rec; }
    saveOverlay(); buildData();
  }
  function deleteItem(it) {
    logAudit("delete", it);
    const seedIds = new Set(((window.SENTINEL_SEED && window.SENTINEL_SEED.items) || []).map(i => i.id));
    if (seedIds.has(it.id)) { if (!OVERLAY.deleted.includes(it.id)) OVERLAY.deleted.push(it.id); }
    OVERLAY.added = OVERLAY.added.filter(a => a.id !== it.id);
    delete OVERLAY.edits[it.id];
    saveOverlay(); buildData(); closeDrawer(); render(); toast("Item deleted.");
  }

  // ================= EXPORT =================
  function currentArr() { return sortItems(applyFilters(tabItems(state.tab))); }
  function exportCSV(arr) {
    arr = (arr && arr.length) ? arr : currentArr();
    const rows = [["Scope", "Entity", "Category", "Authority", "Number", "Issued", "Expires", "Status", "Days", "StartRenewalBy", "Notes", "FileLink"]];
    arr.forEach(it => {
      const st = computeStatus(it);
      rows.push([it.scope, it.entity, it.category, it.authority || "", it.number || "", it.issued || "", it.expires || "", st.label, st.days == null ? "" : st.days, st.startBy ? st.startBy.toISOString().slice(0, 10) : "", (it.notes || "").replace(/\s+/g, " "), it.fileLink || ""]);
    });
    const csv = rows.map(r => r.map(c => '"' + String(c).replace(/"/g, '""') + '"').join(",")).join("\r\n");
    download("sentinel-" + state.tab + "-" + new Date().toISOString().slice(0, 10) + ".csv", csv, "text/csv");
    toast("CSV exported (" + (rows.length - 1) + " rows).");
  }
  function exportICS(it) {
    const st = computeStatus(it);
    const when = st.startBy || st.expDate || today();
    const dt = when.toISOString().slice(0, 10).replace(/-/g, "");
    const uid = it.id + "@sentinel";
    const ics = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Sentinel//WCGTX//EN", "BEGIN:VEVENT",
      "UID:" + uid, "DTSTART;VALUE=DATE:" + dt, "DTEND;VALUE=DATE:" + dt,
      "SUMMARY:Renew — " + it.category + " (" + it.entity + ")",
      "DESCRIPTION:" + (it.category + " expires " + (it.expires || "n/a") + ". " + (it.notes || "")).replace(/[\r\n,]/g, " "),
      "BEGIN:VALARM", "TRIGGER:-P7D", "ACTION:DISPLAY", "DESCRIPTION:Sentinel renewal reminder", "END:VALARM",
      "END:VEVENT", "END:VCALENDAR"].join("\r\n");
    download("renew-" + it.id + ".ics", ics, "text/calendar");
    toast("Calendar reminder downloaded.");
  }
  function download(name, content, type) {
    const a = el("a"); a.href = URL.createObjectURL(new Blob([content], { type: type })); a.download = name;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  }
  function doPrint() { Object.keys(state.openGroups).forEach(k => state.openGroups[k] = true); renderContent(); setTimeout(() => window.print(), 200); }

  function emailMe() {
    const scopes = [["provider", "Provider Compliance"], ["facility", "Facility Compliance"], ["other", "Operational Readiness"]].filter(s => !CURRENT_USER || CURRENT_USER.tabs.indexOf(s[0]) >= 0);
    const ip = "width:100%;padding:9px 11px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)";
    const inbox = (window.SENTINEL_AUTH && window.SENTINEL_AUTH.email) || "your inbox";
    const rows = scopes.map(s => '<label class="toggle-pill" style="display:flex;gap:10px;cursor:pointer;border:1px solid var(--hair);border-radius:10px;padding:10px 12px;margin-bottom:8px"><input type="checkbox" class="em-scope" value="' + s[0] + '" checked> <b>' + s[1] + '</b></label>').join("");
    const body = '<div class="item-sub" style="margin-bottom:14px">Email the report for your tab(s) to <b>' + esc(inbox) + '</b> (your signed-in account).</div>' +
      rows + '<div class="auth-msg" id="emMsg" style="color:var(--st-expired);min-height:16px"></div>' +
      '<div class="drawer-actions" style="border:none;padding:6px 0 0"><button class="save" id="emSend">Send email</button></div>';
    openModal("Email a report", body);
    $("#emSend").onclick = () => {
      const sel = [...$("#modalInner").querySelectorAll(".em-scope:checked")].map(c => c.value);
      if (!sel.length) { $("#emMsg").textContent = "Select at least one tab."; return; }
      closeModal(); toast("Sending email…");
      const endpoint = CLOUD ? "/api/digest" : "http://localhost:8765/api/send-digest";
      fetch(endpoint, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ scopes: sel }) })
        .then(r => r.json())
        .then(d => toast(d.ok ? ("✓ Emailed report to " + (d.to || inbox)) : ("Send failed: " + (d.message || "").slice(-120))))
        .catch(() => toast(CLOUD ? "Email function error — check Vercel env vars." : "Email service not running — open via Start-Sentinel.bat, then try again."));
    };
  }

  // ================= TEMPLATED PROVIDER EMAILS =================
  // Built from Cynthia's Word templates. Blanks auto-fill from the item; user can edit.
  // The server sends the preview to the signed-in staff member's own inbox.
  const SIG_CRED = "\nThank You,\nCynthia Wray\nCredentialing Specialist\ncredentialing@wcgtx.com\n21175 Tomball Parkway #504  Houston, TX 77070   Ph# 346-226-6811 ext 1001";
  const SIG_ICCT = "\nThank you,\nCynthia Wray\nCredentialing Specialist\nImmediate Care Centers of Texas\ncwray@wcgtx.com";
  function greetingNow() { const h = new Date().getHours(); return h < 12 ? "morning" : h < 17 ? "afternoon" : "evening"; }
  function lastNameOf(entity) { const p = String(entity || "").replace(/[*]/g, "").trim().split(/\s+/); return p[p.length - 1] || ""; }

  const EMAIL_TEMPLATES = {
    reminder: {
      label: "Reminder — credential expiring",
      fields: [["greeting", "Greeting (morning/afternoon)"], ["drname", "Dr. (last name)"], ["credential", "Credential"], ["date", "Expiry date"]],
      fill: it => ({ greeting: greetingNow(), drname: lastNameOf(it.entity), credential: it.category || "", date: it.expires ? fmtD(it.expires) : "" }),
      subj: v => "Reminder: your " + v.credential + " expires on " + v.date,
      body: v => "Good " + v.greeting + " Dr. " + v.drname + ".  This is a reminder that your " + v.credential + " expires on " + v.date + ".  When you renew, please send a copy of your new certificate so we can update your credentialing file.\n" + SIG_CRED
    },
    thankyou: {
      label: "Thank you — renewal received",
      fields: [["credential", "Credential renewed"]],
      fill: it => ({ credential: it.category || "" }),
      subj: v => "Received: your renewed " + v.credential,
      body: v => "Thank you for sending a copy of your renewed " + v.credential + ".  Your credentialing file has been updated.\n" + SIG_CRED
    },
    onboard_phys: {
      label: "Onboarding — Physician",
      fields: [["greeting", "Greeting (morning/afternoon)"], ["drname", "Dr. (last name)"]],
      fill: it => ({ greeting: greetingNow(), drname: lastNameOf(it.entity) }),
      subj: () => "Welcome to WCGTX — credentialing onboarding",
      body: v => "Good " + v.greeting + " Dr. " + v.drname + " and welcome to WCGTX.  You will be receiving an email from PandaDoc with your Initial Application & Peer Reference Contact Info Form to complete.  Please send current copies of the following documents to begin your credentialing file:\n\n-CV/Resume\n-Texas Medical License Certificate\n-DEA Certificate\n-Certifications (including ACLS, ATLS, PALS, BLS)\n-Board Certification Letter (if applicable)\n-Driver License\n-Social Security Card\n-Diploma and/or ECFMG\n-Residency\n-Recent Flu Documentation\n-Recent TB Skin Test\n-CME (past 2 years, at least 20 hours)\n-TSCA (signed within 90 days or a fillable one has been attached for your convenience)\n" + SIG_CRED
    },
    onboard_rn: {
      label: "Onboarding — RN",
      fields: [["name", "Name"], ["facility", "Facility (ER)"], ["shift", "Shift"]],
      fill: it => ({ name: String(it.entity || "").replace(/[*]/g, "").trim(), facility: "", shift: "" }),
      subj: v => "Welcome to " + (v.facility || "") + " ER",
      body: v => "Good afternoon " + v.name + " and welcome to " + v.facility + " ER as " + v.shift + " shift.  You will be receiving an email from Paycor to register, complete Initial Application, and upload these required documents:\n\n-Resume\n-RN License\n-Driver License\n-Social Security Card\n-ACLS certificate\n-PALS certificate\n-BLS certificate\n-copy of Diploma (education)\n-recent Flu documentation\n-complete TB Questionnaire\n\nAfter you complete your Paycor registration, we will run a background check.  You will also receive an offer letter and employee handbook through PandaDoc to review and sign.  Please let us know if you have any questions.\n" + SIG_ICCT
    },
    onboard_fd: {
      label: "Onboarding — Front Desk",
      fields: [["name", "Name"], ["facility", "Facility (ER)"], ["shift", "Shift"]],
      fill: it => ({ name: String(it.entity || "").replace(/[*]/g, "").trim(), facility: "", shift: "" }),
      subj: v => "Welcome to " + (v.facility || "") + " ER",
      body: v => "Good afternoon " + v.name + " and welcome to " + v.facility + " ER as " + v.shift + " shift.  You will be receiving an email from Paycor to register, complete Initial Application, and upload these required documents:\n\n-Resume\n-Driver License\n-Social Security Card\n-BLS certificate\n-copy of Diploma (education)\n-recent Flu documentation\n\nAfter you complete your Paycor registration, we will run a background check.  You will also receive an offer letter and employee handbook through PandaDoc to review and sign.  Please let us know if you have any questions.\n" + SIG_ICCT
    }
  };

  function tmplToHtml(text) {
    const lines = text.split("\n"); let out = "", ul = false;
    for (const ln of lines) {
      if (/^\s*-/.test(ln)) { if (!ul) { out += '<ul style="margin:6px 0;padding-left:20px">'; ul = true; } out += "<li>" + esc(ln.replace(/^\s*-\s*/, "")) + "</li>"; }
      else { if (ul) { out += "</ul>"; ul = false; } out += ln.trim() === "" ? '<div style="height:10px"></div>' : "<div>" + esc(ln) + "</div>"; }
    }
    if (ul) out += "</ul>";
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#0f172a;line-height:1.55">' + out + '</div>';
  }

  // Email a single group's (facility / other / provider) compliance report to the SIGNED-IN user.
  function emailGroupToSelf(title, items) {
    const inbox = (window.SENTINEL_AUTH && window.SENTINEL_AUTH.email) || "your inbox";
    const rows = sortItems(items).map(it => {
      const st = computeStatus(it);
      const c = st.key === "expired" ? "#dc2626" : st.key === "urgent" ? "#ba1033" : st.key === "critical" ? "#ea580c" : st.key === "due" ? "#ca8a04" : "#0d9488";
      return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc(it.category) + '</td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee">' + (it.expires ? fmtD(it.expires) : (it.permanent ? "No expiry" : "—")) + '</td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee;color:' + c + ';font-weight:700">' + st.label + '</td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee">' + (it.isFile ? "on file" : "—") + '</td></tr>';
    }).join("");
    const html = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#0f172a"><h2 style="color:#0f766e">' + esc(title) + ' — compliance report</h2>' +
      '<table style="border-collapse:collapse;width:100%"><thead><tr style="text-align:left;color:#475569;font-size:12px;text-transform:uppercase"><th style="padding:6px 10px">Item</th><th style="padding:6px 10px">Expires</th><th style="padding:6px 10px">Status</th><th style="padding:6px 10px">Proof</th></tr></thead><tbody>' + rows + '</tbody></table></div>';
    toast("Sending report to " + inbox + "…");
    const endpoint = CLOUD ? "/api/send-template" : "http://localhost:8765/api/send-template";
    fetch(endpoint, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ subject: title + " — compliance report", html: html }) })
      .then(r => r.json())
      .then(d => toast(d.ok ? ("✓ Report emailed to " + (d.to || inbox)) : ("Send failed: " + (d.message || "").slice(-120))))
      .catch(() => toast(CLOUD ? "Email function error." : "Run via Start-Sentinel.bat to send locally."));
  }

  function openEmailTemplate(it) {
    let cur = "reminder";
    const ip = "width:100%;padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)";
    const opts = Object.keys(EMAIL_TEMPLATES).map(k => '<option value="' + k + '">' + EMAIL_TEMPLATES[k].label + '</option>').join("");
    openModal("Email provider (from template)",
      '<div class="item-sub" style="margin-bottom:10px">This goes to the provider\'s email below (auto-detected — edit if needed).</div>' +
      '<div class="dl">To — provider\'s email <span class="req">*</span></div><input id="etTo" value="' + esc(it.email || "") + '" placeholder="provider@email.com" style="' + ip + ';margin-bottom:10px">' +
      '<div class="dl">Template</div><select id="etSel" style="' + ip + ';margin-bottom:10px">' + opts + '</select>' +
      '<div id="etFields"></div>' +
      '<div class="dl" style="margin-top:8px">Preview</div><div id="etPrev" style="border:1px solid var(--hair);border-radius:10px;padding:12px;background:#fff;max-height:300px;overflow:auto"></div>' +
      '<div class="drawer-actions" style="border:none;padding:10px 0 0"><button class="save" id="etSend">Send to provider</button></div>');
    const vals = () => { const o = {}; [...$("#modalInner").querySelectorAll(".etf")].forEach(i => o[i.dataset.k] = i.value); return o; };
    const refreshPrev = () => { $("#etPrev").innerHTML = tmplToHtml(EMAIL_TEMPLATES[cur].body(vals())); };
    const drawFields = () => {
      const t = EMAIL_TEMPLATES[cur], v = t.fill(it);
      $("#etFields").innerHTML = t.fields.map(([k, lab]) => '<div style="margin-bottom:8px"><div class="dl">' + lab + ' <span class="req">*</span></div><input class="etf" data-k="' + k + '" value="' + esc(v[k] || "") + '" style="' + ip + '"></div>').join("");
      [...$("#modalInner").querySelectorAll(".etf")].forEach(i => i.oninput = refreshPrev);
      refreshPrev();
    };
    $("#etSel").onchange = e => { cur = e.target.value; drawFields(); };
    drawFields();
    $("#etSend").onclick = () => {
      const t = EMAIL_TEMPLATES[cur], v = vals();
      const to = ($("#etTo").value || "").trim();
      // Every field is required — flag blanks and block the send.
      const toEl = $("#etTo"); toEl.classList.toggle("err", !to);
      const missing = [];
      [...$("#modalInner").querySelectorAll(".etf")].forEach(i => { const blank = !i.value.trim(); i.classList.toggle("err", blank); if (blank) missing.push(i.dataset.k); });
      if (!to || missing.length) { toast("All fields are required — please fill the highlighted field(s)."); return; }
      const payload = { to: to, subject: t.subj(v), html: tmplToHtml(t.body(v)), text: t.body(v) };
      closeModal(); toast("Sending email to " + to + "…");
      const endpoint = CLOUD ? "/api/send-template" : "http://localhost:8765/api/send-template";
      fetch(endpoint, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) })
        .then(r => r.json())
        .then(d => toast(d.ok ? ("✓ Email sent to " + d.to) : ("Send failed: " + (d.message || "").slice(-120))))
        .catch(() => toast(CLOUD ? "Email function error — check Vercel env vars." : "Run via Start-Sentinel.bat to send locally."));
    };
  }

  // ================= MISC =================
  let toastT;
  function toast(msg) { const t = $("#toast"); t.textContent = msg; t.classList.add("show"); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove("show"), 2600); }
  function showSecurityNote() {
    drawerItem = null; $("#drawer").classList.add("show"); $("#drawerBack").classList.add("show");
    $("#drawer").innerHTML = '<div class="drawer-head"><div class="dh-cat">Security &amp; data notes</div><button class="drawer-close" id="dClose">×</button></div>' +
      '<div class="drawer-body" style="font-size:14px;line-height:1.6;color:var(--ink-2)">' +
      '<p><b>This login is a deterrent, not encryption.</b> Sentinel runs entirely in your browser from a static file. The access codes are stored only as SHA-256 hashes — there is no plaintext password in any file. But anyone who can open these files can read the hashes and, with effort, brute-force a weak code offline. Use long, unique codes.</p>' +
      '<p><b>For true security</b> (real authentication, audit logs, encryption at rest), host Sentinel behind Microsoft 365 / Entra sign-in: put this folder in a SharePoint document library or an Azure Static Web App and require org login. I can help set that up — your data file stays the same.</p>' +
      '<p><b>Your edits</b> (add/edit/delete + renewal log notes) are saved in this browser\'s localStorage, layered over the generated data. To make changes permanent for everyone, update the source spreadsheets and re-run <code>generate_data.py</code>.</p>' +
      '<p><b>Source of truth:</b> <code>data.json</code> / <code>data.js</code>, generated from <i>WCGTX Physician Roster.xlsx</i> and the CHER/Frisco compliance exports.</p></div>';
    $("#dClose").onclick = closeDrawer;
  }

  // ================= MODAL =================
  function openModal(title, bodyHtml, headExtra) {
    const m = $("#modal");
    $("#modalInner").className = "modal";
    $("#modalInner").innerHTML =
      // NOTE: `title` may legitimately contain markup (openListModal appends a count span), and
      // some callers pre-escape, so this is NOT escaped here — callers passing untrusted text
      // MUST esc() it themselves. See openInsights, which reads entity names back out of a
      // data- attribute (the browser decodes entities on read, undoing the original escaping).
      '<div class="modal-head"><h2>' + title + '</h2><span class="spacer"></span>' + (headExtra || "") +
      '<button class="drawer-close" id="mClose">×</button></div>' +
      '<div class="modal-body">' + bodyHtml + '</div>';
    m.classList.add("show");
    $("#mClose").onclick = closeModal;
    return $("#modalInner");
  }
  function closeModal() { $("#modal").classList.remove("show"); $("#modalInner").className = "modal"; }

  // ================= ANALYTICS / INSIGHTS =================
  function barRow(label, val, max, cls) {
    const pct = Math.round(100 * val / (max || 1));
    return '<div class="bar-row"><div class="bl">' + esc(label) + '</div><div class="bar-track"><div class="bar-fill" style="width:' + Math.max(pct, val ? 4 : 0) + '%' + (cls === "risk" ? ";background:linear-gradient(90deg,var(--st-critical),var(--st-expired))" : "") + '"></div></div><div class="bv">' + val + '</div></div>';
  }
  function donutSVG(parts) {
    const total = parts.reduce((a, p) => a + p[1], 0) || 1;
    const r = 52, cx = 70, cy = 70, c = 2 * Math.PI * r; let off = 0, segs = "";
    parts.forEach(p => { if (!p[1]) return; const len = c * p[1] / total;
      segs += '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="' + p[2] + '" stroke-width="16" stroke-dasharray="' + len + ' ' + (c - len) + '" stroke-dashoffset="' + (-off) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"/>'; off += len; });
    const legend = parts.filter(p => p[1]).map(p => '<span class="leg-click" data-status="' + (p[3] || "") + '" style="cursor:pointer"><i style="background:' + p[2] + '"></i>' + p[0] + ' (' + p[1] + ')</span>').join("");
    return '<div style="display:flex;gap:20px;align-items:center;flex-wrap:wrap"><svg width="140" height="140" viewBox="0 0 140 140"><circle cx="70" cy="70" r="52" fill="none" stroke="var(--hair)" stroke-width="16"/>' + segs + '<text x="70" y="77" text-anchor="middle" font-size="24" font-weight="800" fill="currentColor">' + total + '</text></svg><div class="legend" style="flex-direction:column;align-items:flex-start;gap:7px">' + legend + '</div></div>';
  }
  function heatColor(n) {
    if (n === 0) return ["var(--hair)", "var(--ink-3)"];
    if (n <= 2) return ["#99f6e4", "#134e4a"];
    if (n <= 5) return ["#2dd4bf", "#06302c"];
    if (n <= 9) return ["#f59e0b", "#3b2600"];
    return ["#ef4444", "#ffffff"];
  }
  function monthItems(arr, y, m) { return arr.filter(it => { const e = parseD(it.expires); return e && e.getFullYear() === y && e.getMonth() === m; }); }
  function openListModal(title, items) {
    items = sortItems(items);
    const body = items.length ? items.map((it, i) => { const st = computeStatus(it); return '<div class="pal-item" data-i="' + i + '"><div class="ico s-' + st.key + '" style="width:30px;height:30px"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div><div style="flex:1"><div class="pal-cat">' + esc(it.category) + '</div><div class="pal-ent">' + esc(it.entity) + " · " + it.scope + (it.expires ? " · " + fmtD(it.expires) : "") + '</div></div><div class="status-badge s-' + st.key + '">' + st.label + '</div></div>'; }).join("") : '<div class="empty">Nothing here.</div>';
    openModal(title + ' <span style="color:var(--ink-3);font-weight:600;font-size:14px">(' + items.length + ')</span>', body);
    [...$("#modalInner").querySelectorAll(".pal-item")].forEach(r => r.onclick = () => { const it = items[+r.dataset.i]; closeModal(); const go = () => { state.tab = it.scope; render(); openDrawer(it, false); }; if (UNLOCKED.has(it.scope)) go(); else promptTabCode(it.scope, go); });
  }
  function monthBuckets(arr) {
    const start = today(); const b = [];
    for (let i = 0; i < 12; i++) { const d = new Date(start.getFullYear(), start.getMonth() + i, 1); b.push({ y: d.getFullYear(), m: d.getMonth(), label: d.toLocaleDateString("en-US", { month: "short", year: "2-digit" }), n: 0 }); }
    arr.forEach(it => { const e = parseD(it.expires); if (!e) return; for (const x of b) { if (e.getFullYear() === x.y && e.getMonth() === x.m) { x.n++; break; } } });
    return b;
  }
  function openInsights() {
    const all = unlockedItems();
    if (!all.length) { openModal("Analytics & insights", LOCK_MSG); return; }
    const s = statsFor(all);
    const donut = donutSVG([["Expired", s.expired, "var(--st-expired)", "expired"], ["Urgent", s.urgent, "#ba1033", "urgent"], ["Critical", s.critical, "var(--st-critical)", "critical"], ["Upcoming", s.due, "var(--st-due)", "due"], ["Good", s.good, "var(--st-good)", "good"], ["Permanent", s.permanent, "var(--st-perm)", "permanent"], ["Recurring", s.recurring, "var(--st-rec)", "recurring"], ["Pending", s.pending, "var(--st-pend)", "pending"]]);
    const months = monthBuckets(all); const mmax = months.reduce((a, b) => Math.max(a, b.n), 1);
    const monthBar = months.map(m => { const pct = Math.round(100 * m.n / mmax); return '<div class="bar-row clk" data-y="' + m.y + '" data-m="' + m.m + '" style="cursor:pointer"><div class="bl">' + esc(m.label) + '</div><div class="bar-track"><div class="bar-fill" style="width:' + Math.max(pct, m.n ? 4 : 0) + '%"></div></div><div class="bv">' + m.n + '</div></div>'; }).join("");
    const riskMap = {}; all.forEach(it => { const k = computeStatus(it).key; if (k === "expired" || k === "urgent" || k === "critical") riskMap[it.entity] = (riskMap[it.entity] || 0) + 1; });
    const risk = Object.keys(riskMap).map(n => [n, riskMap[n]]).sort((a, b) => b[1] - a[1]).slice(0, 8);
    const topRisk = risk.length ? risk.map(r => { const pct = Math.round(100 * r[1] / risk[0][1]); return '<div class="bar-row clk-ent" data-ent="' + esc(r[0]) + '" style="cursor:pointer"><div class="bl">' + esc(r[0]) + '</div><div class="bar-track"><div class="bar-fill" style="width:' + Math.max(pct, 4) + '%;background:linear-gradient(90deg,var(--st-critical),var(--st-expired))"></div></div><div class="bv">' + r[1] + '</div></div>'; }).join("") : '<div class="item-sub">No expired or critical items 🎉</div>';
    const heat = months.map(x => { const cc = heatColor(x.n); return '<div class="heat-cell clk" data-y="' + x.y + '" data-m="' + x.m + '" style="background:' + cc[0] + ';color:' + cc[1] + '"><div class="hm" style="color:inherit;opacity:.85">' + x.label + '</div><div class="hn">' + x.n + '</div></div>'; }).join("");
    const heatLegend = '<div class="legend" style="margin-top:12px"><span><i style="background:var(--hair)"></i>0</span><span><i style="background:#99f6e4"></i>1–2</span><span><i style="background:#2dd4bf"></i>3–5</span><span><i style="background:#f59e0b"></i>6–9</span><span><i style="background:#ef4444"></i>10+</span></div>';
    const body = '<div class="item-sub" style="margin-bottom:14px">Tip: click any month, segment, or bar to see the items behind it.</div>' +
      '<div class="charts-grid">' +
      '<div class="chart-card"><h3>Status mix (active)</h3>' + donut + '</div>' +
      '<div class="chart-card"><h3>Expirations — next 12 months</h3>' + monthBar + '</div></div>' +
      '<div class="chart-card" style="margin-top:18px"><h3>Highest-risk entities (expired + urgent + critical)</h3>' + topRisk + '</div>' +
      '<div class="chart-card" style="margin-top:18px"><h3>Expiration heatmap — next 12 months</h3><div class="heat">' + heat + '</div>' + heatLegend + '</div>' +
      '<div class="chart-card" style="margin-top:18px"><h3>Compliance score trend (monthly)</h3>' + trendHTML() + '</div>';
    openModal("Analytics & insights", body);
    const root = $("#modalInner");
    root.querySelectorAll(".clk").forEach(e => e.onclick = () => { const y = +e.dataset.y, m = +e.dataset.m; openListModal("Expiring " + new Date(y, m, 1).toLocaleDateString("en-US", { month: "long", year: "numeric" }), monthItems(all, y, m)); });
    // esc() the title: dataset.ent is an entity name from the Excel roster, and reading it back
    // off the attribute returns the DECODED text — so the escaping done when the attribute was
    // written is already undone by the time it reaches openModal, which does not escape.
    root.querySelectorAll(".clk-ent").forEach(e => e.onclick = () => openListModal(esc(e.dataset.ent), all.filter(i => i.entity === e.dataset.ent)));
    root.querySelectorAll(".leg-click").forEach(e => e.onclick = () => { const k = e.dataset.status; openListModal(e.textContent.replace(/\s*\(\d+\)\s*$/, ""), all.filter(i => computeStatus(i).key === k)); });
  }

  // ================= CONTACTS =================
  function openContacts() {
    if (!UNLOCKED.has("facility")) { openModal("Facility contacts directory", LOCK_MSG); return; }
    const cs = (window.SENTINEL_SEED && window.SENTINEL_SEED.contacts) || [];
    if (!cs.length) { openModal("Facility contacts", '<div class="empty">No contacts in the data.</div>'); return; }
    const byF = {}; cs.forEach(c => { (byF[c.facility] = byF[c.facility] || []).push(c); });
    const section = f => '<div class="contact-col"><div class="contact-fac">' + esc(f) + '</div><div class="contact-grid">' +
      byF[f].map(c => '<div class="contact-card"><div class="cc-name">' + esc(c.name) + '</div><div class="cc-role">' + esc(c.role || "") + '</div>' +
        (c.phone ? '<a href="tel:' + esc(c.phone.split("/")[0].trim()) + '">📞 ' + esc(c.phone) + '</a>' : "") +
        (c.email ? '<a href="mailto:' + esc(c.email) + '">✉️ ' + esc(c.email) + '</a>' : "") + '</div>').join("") + '</div></div>';
    // Facilities side by side (Castle Hills left, Frisco right); Help & Support spans full width below.
    const facs = Object.keys(byF).filter(f => !/Help & Support/i.test(f));
    const support = Object.keys(byF).filter(f => /Help & Support/i.test(f));
    const html = '<div class="contact-cols">' + facs.map(section).join("") + '</div>' + support.map(section).join("");
    openModal("Facility contacts directory", html);
  }

  // ================= AUDIT =================
  function openAudit() {
    const a = OVERLAY.audit || [];
    const head = a.length ? '<button class="icon-btn" id="aExport">Export CSV</button>' : "";
    const body = a.length ? a.map(x => '<div class="audit-row"><span class="ac ' + x.action + '">' + x.action + '</span><div><b>' + esc(x.category || "") + '</b> — ' + esc(x.entity || "") + (x.detail ? ' · ' + esc(x.detail) : "") + '</div><span class="at">' + esc(x.at) + '</span></div>').join("")
      : '<div class="empty"><h3>No changes yet</h3><p>Adds, edits, deletes and document attachments you make in Sentinel are logged here with a timestamp.</p></div>';
    openModal("Change log / audit trail", body, head);
    const ex = $("#aExport"); if (ex) ex.onclick = () => { const rows = [["When", "Action", "Entity", "Category", "Detail"]].concat(a.map(x => [x.at, x.action, x.entity, x.category, x.detail])); download("sentinel-audit-" + new Date().toISOString().slice(0, 10) + ".csv", rows.map(r => r.map(c => '"' + String(c || "").replace(/"/g, '""') + '"').join(",")).join("\r\n"), "text/csv"); toast("Audit log exported."); };
  }

  // ================= GAP REPORT =================
  function openGapReport() {
    if (!unlockedItems().length) { openModal("Document gap report", LOCK_MSG); return; }
    const missing = unlockedItems().filter(i => (i.isFile === false && !i.centralProof));
    const byE = {}; missing.forEach(i => { (byE[i.entity] = byE[i.entity] || []).push(i); });
    const head = '<button class="icon-btn" id="gExport">Export CSV</button>';
    let body = '<div class="item-sub" style="margin-bottom:14px">' + missing.length + ' active items have <b>no proof document</b> attached, across ' + Object.keys(byE).length + ' providers/facilities. Use the panel’s “Attach document” to fix any.</div>';
    Object.keys(byE).sort().forEach(e => {
      body += '<div class="contact-fac">' + esc(e) + ' <span class="n">(' + byE[e].length + ')</span></div>' +
        byE[e].map(i => '<div class="audit-row"><span class="ac edit">gap</span><div>' + esc(i.category) + '</div><span class="at">' + (i.expires ? fmtD(i.expires) : "") + '</span></div>').join("");
    });
    openModal("Document gap report", body, head);
    const ex = $("#gExport"); if (ex) ex.onclick = () => { const rows = [["Entity", "Category", "Expires", "Folder"]].concat(missing.map(i => [i.entity, i.category, i.expires || "", i.folderLink || i.fileLink || ""])); download("sentinel-gaps-" + new Date().toISOString().slice(0, 10) + ".csv", rows.map(r => r.map(c => '"' + String(c || "").replace(/"/g, '""') + '"').join(",")).join("\r\n"), "text/csv"); toast("Gap report exported."); };
  }

  // ================= GLOBAL SEARCH / COMMAND PALETTE =================
  function openPalette() {
    const m = $("#modal");
    $("#modalInner").className = "modal palette";
    $("#modalInner").innerHTML = '<input id="palIn" type="search" name="ask-' + Math.random().toString(36).slice(2) + '" autocomplete="off" autocorrect="off" spellcheck="false" readonly data-1p-ignore data-lpignore="true" placeholder="Ask: what expires in March? · who has no DEA? · expired licenses · next 30 days"><div class="results" id="palRes"></div>';
    m.classList.add("show");
    const inp = $("#palIn"); setTimeout(() => { inp.removeAttribute("readonly"); inp.focus(); }, 60);
    let sel = 0, list = [];
    function draw() {
      if (!list.length) { $("#palRes").innerHTML = '<div class="pal-empty">' + (inp.value.trim() ? "No matches." : "Type to search across all tabs…") + '</div>'; return; }
      $("#palRes").innerHTML = list.map((it, i) => { const st = computeStatus(it); return '<div class="pal-item' + (i === sel ? " sel" : "") + '" data-i="' + i + '"><div class="ico s-' + st.key + '" style="width:30px;height:30px"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div><div style="flex:1"><div class="pal-cat">' + esc(it.category) + '</div><div class="pal-ent">' + esc(it.entity) + " · " + it.scope + '</div></div><div class="status-badge s-' + st.key + '">' + st.label + '</div></div>'; }).join("");
      [...$("#palRes").querySelectorAll(".pal-item")].forEach(e => e.onclick = () => pick(+e.dataset.i));
    }
    function run(q) {
      q = q.trim();
      if (!q) { list = []; sel = 0; draw(); return; }
      const sm = smartQuery(q, unlockedItems());
      list = sm ? sortItems(sm).slice(0, 80)
        : unlockedItems().filter(it => (it.entity + " " + it.category + " " + (it.authority || "") + " " + (it.number || "") + " " + (it.notes || "")).toLowerCase().includes(q.toLowerCase())).slice(0, 50);
      sel = 0; draw();
    }
    function pick(i) { const it = list[i]; if (!it) return; closeModal(); const go = () => { state.tab = it.scope; state.quickView = ""; state.status = ""; render(); openDrawer(it, false); }; if (UNLOCKED.has(it.scope)) go(); else promptTabCode(it.scope, go); }
    inp.oninput = () => run(inp.value);
    inp.onkeydown = e => { if (e.key === "ArrowDown") { sel = Math.min(sel + 1, list.length - 1); draw(); e.preventDefault(); } else if (e.key === "ArrowUp") { sel = Math.max(sel - 1, 0); draw(); e.preventDefault(); } else if (e.key === "Enter") pick(sel); else if (e.key === "Escape") closeModal(); };
    run("");
  }

  // ================= PER-PROVIDER / FACILITY BINDER =================
  function printBinder(entity,scope) {
    const items = sortItems(DATA.filter(i => (cardName(i) === entity || i.entity===entity) && (!scope || i.scope===scope) && (scope!=='staff'||state.facility==='all'||i.facility===state.facility)));
    const rows = items.map(it => { const st = computeStatus(it); return '<tr><td>' + esc(it.category) + '</td><td>' + esc(it.authority || "") + '</td><td>' + esc(it.number || "") + '</td><td>' + (it.expires ? fmtD(it.expires) : (it.permanent ? "Permanent" : "—")) + '</td><td>' + st.label + (st.days != null ? " (" + countdownText(st) + ")" : "") + '</td><td>' + (it.isFile ? "✓ on file" : "—") + '</td></tr>'; }).join("");
    const pa = $("#printArea");
    pa.innerHTML = '<div class="binder"><h1>' + esc(entity) + '</h1><div class="bsub">Compliance credential file · Sentinel / WCGTX · printed ' + new Date().toLocaleDateString() + '</div>' +
      '<table class="btable"><thead><tr><th>Item</th><th>Authority</th><th>Number</th><th>Expires</th><th>Status</th><th>Proof</th></tr></thead><tbody>' + rows + '</tbody></table>' +
      '<div class="bfoot">' + items.length + ' tracked items. Generated by Sentinel Compliance Command Center.</div></div>';
    document.body.classList.add("printing");
    window.print();
    setTimeout(() => document.body.classList.remove("printing"), 400);
  }

  // ================= MARK RENEWED =================
  function cycleDays(it) {
    const c = (it.category || "").toLowerCase();
    if (/\bdea\b/.test(c) && c.indexOf("verif") < 0) return 1095;     // individual DEA ~3 yrs
    if (/acls|bls|pals|atls|board|npdb|tsca|clia|cola/.test(c)) return 730;  // 2 yrs
    return 365;
  }
  function markRenewed(it) {
    const exp = parseD(it.expires) || today();
    const base = exp > today() ? exp : today();
    const def = addDays(base, cycleDays(it)).toISOString().slice(0, 10);
    const v = prompt('Mark "' + it.category + '" renewed.\nNew expiry date (YYYY-MM-DD):', def);
    if (!v) return;
    // Validate before saving. An unparseable value (someone typing "pending") was stored as the
    // expiry and later crashed the Timeline render and the .ics export mid-loop, blanking the
    // view for everyone sharing the overlay.
    const dv = v.trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dv) || !parseD(dv)) {
      toast("Please enter the date as YYYY-MM-DD (for example " + def + ").");
      return;
    }
    const rec = Object.assign({}, it, { expires: dv });
    saveItem(rec, false);
    OVERLAY.logs[it.id] = (OVERLAY.logs[it.id] || []);
    OVERLAY.logs[it.id].push({ text: "Renewed — new expiry " + v.trim(), date: new Date().toISOString().slice(0, 10) });
    saveOverlay(); logAudit("renew", rec, "new expiry " + v.trim());
    drawerItem = rec; renderDrawerView(rec); render(); toast("Marked renewed → " + v.trim());
  }

  // ================= TASKS =================
  function openTasks() {
    const ts = Object.keys(OVERLAY.tasks).map(id => ({ id: id, t: OVERLAY.tasks[id], it: DATA.find(x => x.id === id) })).filter(x => x.it);
    const order = { "To-do": 0, "In progress": 1, "Done": 2 };
    ts.sort((a, b) => (order[a.t.status] || 0) - (order[b.t.status] || 0));
    const body = ts.length ? ts.map((x, i) => '<div class="pal-item" data-i="' + i + '"><span class="ac ' + (x.t.status === "Done" ? "renew" : x.t.status === "In progress" ? "edit" : "delete") + '">' + esc(x.t.status || "To-do") + '</span><div style="flex:1"><div class="pal-cat">' + esc(x.it.category) + '</div><div class="pal-ent">' + esc(x.it.entity) + (x.t.assignee ? " · 👤 " + esc(x.t.assignee) : "") + (x.t.due ? " · due " + esc(x.t.due) : "") + '</div></div></div>').join("")
      : '<div class="empty"><h3>No tasks yet</h3><p>Open any item and use the “Task” fields to assign an owner, due date, and status.</p></div>';
    openModal("Tasks &amp; assignments", body);
    ts.length && [...$("#modalInner").querySelectorAll(".pal-item")].forEach(r => r.onclick = () => { const it = ts[+r.dataset.i].it; closeModal(); const go = () => { state.tab = it.scope; render(); openDrawer(it, false); }; if (UNLOCKED.has(it.scope)) go(); else promptTabCode(it.scope, go); });
  }

  // ================= CUSTOM LEAD TIMES (settings) =================
  function openSettings() {
    const cats = [...new Set(DATA.map(i => i.category))].sort();
    const rows = cats.map(c => {
      const sample = DATA.find(i => i.category === c) || {};
      const cur = (OVERLAY.leads[c] != null) ? OVERLAY.leads[c] : (sample.renewalLeadDays || 60);
      return '<div class="bar-row"><div class="bl" style="width:auto;flex:1;text-align:left">' + esc(c) + '</div><input type="number" class="lead-in" data-cat="' + esc(c) + '" value="' + cur + '" style="width:90px;padding:7px 9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)"> <span class="item-sub">days</span></div>';
    }).join("");
    openModal("Renewal lead times", '<div class="item-sub" style="margin-bottom:14px">“Start renewal by” = expiry minus these days. Changes apply instantly and are saved in this browser.</div>' + rows + '<div class="drawer-actions" style="border:none;padding:16px 0 0"><button class="save" id="leadSave">Save</button><button id="leadReset">Reset to defaults</button></div>');
    $("#leadSave").onclick = () => { [...$("#modalInner").querySelectorAll(".lead-in")].forEach(inp => { OVERLAY.leads[inp.dataset.cat] = +inp.value || 0; }); saveOverlay(); closeModal(); render(); toast("Lead times saved."); };
    $("#leadReset").onclick = () => { OVERLAY.leads = {}; saveOverlay(); closeModal(); render(); toast("Lead times reset to defaults."); };
  }

  // ================= BACKUP / RESTORE =================
  function backup() { download("sentinel-backup-" + new Date().toISOString().slice(0, 10) + ".json", JSON.stringify(OVERLAY, null, 2), "application/json"); toast("Backup downloaded."); }
  function restore() {
    const inp = el("input"); inp.type = "file"; inp.accept = "application/json,.json";
    inp.onchange = () => { const f = inp.files[0]; if (!f) return; const rd = new FileReader(); rd.onload = () => { try { const o = JSON.parse(rd.result); OVERLAY = Object.assign({ edits: {}, added: [], deleted: [], logs: {}, watch: [], audit: [], leads: {}, tasks: {}, snapshots: {}, verified: {}, profiles: {} }, o); saveOverlay(); buildData(); render(); toast("Backup restored."); } catch (e) { toast("Invalid backup file."); } }; rd.readAsText(f); };
    inp.click();
  }

  // ================= TREND SNAPSHOTS =================
  function recordSnapshot() {
    const all = DATA.filter(i => i.active !== false); const s = statsFor(all);
    const key = new Date().toISOString().slice(0, 7);
    OVERLAY.snapshots[key] = { score: s.score, expired: s.expired, urgent:s.urgent, critical: s.critical, due: s.due, total: s.total, date: new Date().toISOString().slice(0, 10) };
    saveOverlay();
  }
  function trendHTML() {
    const keys = Object.keys(OVERLAY.snapshots).sort();
    if (keys.length < 2) return '<div class="item-sub">Trend appears after Sentinel has data from at least two different months. (A snapshot is saved automatically each month you open it.)</div>';
    const max = 100;
    return keys.map(k => { const s = OVERLAY.snapshots[k]; return barRow(k, s.score, max); }).join("");
  }

  // ================= NOTIFICATION BELL =================
  function bellCount() { let n = 0; unlockedItems().forEach(i => { const k = computeStatus(i).key; if (k === "expired" || k === "urgent" || k === "critical") n++; }); return n; }
  function updateBell() { const b = $("#bellCount"); if (!b) return; const n = bellCount(); b.textContent = n; b.style.display = n ? "inline-flex" : "none"; }
  async function telegramSetup(){
    openModal('Telegram alerts','<p>Checking connection…</p>');
    try{
      const r=await fetch('/api/digest?telegram=setup',{method:'POST',headers:{'X-Sentinel-Action':'telegram'}});
      const a=await r.json();if(!r.ok||!a.ok)throw Error(a.message||'Connection unavailable.');
      if(a.connected){openModal('Telegram alerts','<p><strong>Sentinel | Compliance Alerts</strong><br>Private group</p><p>'+(a.next?'<b>Every 15 days</b> · Next summary '+esc(a.next)+'<br>Urgency changes checked daily<br>Last check '+esc(a.checked)+' · '+Number(a.tracked)+' dated items':'Schedule awaiting initialization')+'</p><button id="tgTest" class="flow-node">Test 15-day summary</button> <button id="tgChangeTest" class="flow-node">Test Critical → Urgent</button>');
        const preview=action=>async function(){this.disabled=true;try{const result=await fetch('/api/digest?telegram='+action,{method:'POST',headers:{'X-Sentinel-Action':'telegram'}});const info=await result.json();this.textContent=info.ok?'Test sent':info.message||'Check Telegram before retrying'}catch(_){this.textContent='Check Telegram before retrying'}};
        $('#tgTest').onclick=preview('test');
        $('#tgChangeTest').onclick=preview('preview-change');return;}
      throw Error('Group unavailable.');
    }catch(e){openModal('Telegram alerts','<p>'+esc(e.message)+'</p>')}
  }
  function openBell() {
    const all = unlockedItems();
    if (!all.length) { openModal("Alerts &amp; upcoming", LOCK_MSG); return; }
    const urgent = sortItems(all.filter(i => { const k = computeStatus(i).key; return k === "expired" || k === "urgent" || k === "critical"; }));
    const soon = sortItems(all.filter(i => computeStatus(i).key === "due"));
    function list(items) { return items.slice(0, 50).map((it, i) => { const st = computeStatus(it); return '<div class="pal-item" data-id="' + esc(it.id) + '"><div class="ico s-' + st.key + '" style="width:30px;height:30px"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS[iconFor(it)] + '</svg></div><div style="flex:1"><div class="pal-cat">' + esc(it.category) + '</div><div class="pal-ent">' + esc(it.entity) + " · " + it.scope + '</div></div><div class="status-badge s-' + st.key + '">' + countdownText(st) + '</div></div>'; }).join(""); }
    const body = '<h3 style="margin:0 0 8px;font-size:13px;color:var(--st-expired)">Needs attention now (' + urgent.length + ')</h3>' + (urgent.length ? list(urgent) : '<div class="item-sub">None.</div>') +
      '<h3 style="margin:18px 0 8px;font-size:13px;color:var(--st-due)">Coming up — upcoming (' + soon.length + ')</h3>' + (soon.length ? list(soon) : '<div class="item-sub">None.</div>');
    openModal("Alerts &amp; upcoming", (isAdmin()?'<button class="flow-node" id="tgSetup">Telegram alerts</button>':'')+body);
    if($('#tgSetup'))$('#tgSetup').onclick=()=>telegramSetup();
    [...$("#modalInner").querySelectorAll(".pal-item")].forEach(r => r.onclick = () => { const it = DATA.find(x => x.id === r.dataset.id); if (!it) return; closeModal(); const go = () => { state.tab = it.scope; render(); openDrawer(it, false); }; if (UNLOCKED.has(it.scope)) go(); else promptTabCode(it.scope, go); });
  }

  // ================= CALENDAR VIEW =================
  function renderCalendar(c, arr) {
    if (state.calY == null) { const t = today(); state.calY = t.getFullYear(); state.calM = t.getMonth(); }
    const y = state.calY, m = state.calM;
    const first = new Date(y, m, 1), startDow = first.getDay(), days = new Date(y, m + 1, 0).getDate();
    const byDay = {}; arr.forEach(it => { const e = parseD(it.expires); if (e && e.getFullYear() === y && e.getMonth() === m) (byDay[e.getDate()] = byDay[e.getDate()] || []).push(it); });
    const head = el("div"); head.style.cssText = "display:flex;align-items:center;gap:12px;margin-bottom:14px";
    head.innerHTML = '<button class="icon-btn" id="calPrev">‹ Prev</button><b style="font-size:16px;flex:1;text-align:center">' + first.toLocaleDateString("en-US", { month: "long", year: "numeric" }) + '</b><button class="icon-btn" id="calNext">Next ›</button><button class="icon-btn" id="calIcs">Export all upcoming (.ics)</button>';
    c.appendChild(head);
    const grid = el("div"); grid.style.cssText = "display:grid;grid-template-columns:repeat(7,1fr);gap:6px";
    ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"].forEach(d => { const h = el("div", "", d); h.style.cssText = "text-align:center;font-size:11px;font-weight:700;color:var(--ink-3);padding:4px"; grid.appendChild(h); });
    for (let i = 0; i < startDow; i++) grid.appendChild(el("div"));
    for (let d = 1; d <= days; d++) {
      const items = byDay[d] || [];
      const worst = items.length ? items.map(i => computeStatus(i).key).sort((a, b) => STATUS_RANK[a] - STATUS_RANK[b])[0] : null;
      const cell = el("div", "heat-cell"); cell.style.cssText = "min-height:64px;text-align:left;cursor:" + (items.length ? "pointer" : "default");
      cell.innerHTML = '<div style="font-weight:700;font-size:12px">' + d + '</div>' + (items.length ? '<div class="status-badge s-' + worst + '" style="margin-top:4px">' + items.length + ' due</div>' : "");
      if (items.length) cell.onclick = () => openListModal(first.toLocaleDateString("en-US", { month: "short" }) + " " + d + ", " + y, items);
      grid.appendChild(cell);
    }
    c.appendChild(grid);
    head.querySelector("#calPrev").onclick = () => { state.calM--; if (state.calM < 0) { state.calM = 11; state.calY--; } renderContent(); };
    head.querySelector("#calNext").onclick = () => { state.calM++; if (state.calM > 11) { state.calM = 0; state.calY++; } renderContent(); };
    head.querySelector("#calIcs").onclick = () => exportAllICS(arr);
  }
  function exportAllICS(arr) {
    const items = arr.filter(i => i.expires && computeStatus(i).key !== "expired");
    // Skip items with no usable date instead of throwing partway through the export.
    const ev = items.map(it => { const st = computeStatus(it); const when = st.startBy || st.expDate; if (!when || isNaN(when)) return null; const dt = when.toISOString().slice(0, 10).replace(/-/g, ""); return ["BEGIN:VEVENT", "UID:" + it.id + "@sentinel", "DTSTART;VALUE=DATE:" + dt, "DTEND;VALUE=DATE:" + dt, "SUMMARY:Renew - " + (it.category + " (" + it.entity + ")").replace(/[\r\n,]/g, " "), "BEGIN:VALARM", "TRIGGER:-P7D", "ACTION:DISPLAY", "DESCRIPTION:Sentinel reminder", "END:VALARM", "END:VEVENT"].join("\r\n"); });
    const events = ev.filter(Boolean);
    download("sentinel-calendar.ics", ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Sentinel//WCGTX//EN"].concat(events).concat(["END:VCALENDAR"]).join("\r\n"), "text/calendar");
    toast(events.length + " renewals exported to calendar.");
  }

  // ================= FULL PDF REPORT =================
  function fullReport() {
    if (!unlockedItems().length) { toast("Unlock a tab first — the report only covers unlocked tabs."); return; }
    const scopes = [["provider", "Providers"], ["facility", "Facilities"], ["other", "Other / Operational"]].filter(x => UNLOCKED.has(x[0]));
    let html = '<div class="binder"><h1>WCGTX Compliance Report</h1><div class="bsub">Sentinel · generated ' + new Date().toLocaleString() + '</div>';
    const all = unlockedItems(); const s = statsFor(all);
    html += '<p style="font-size:14px"><b>' + s.total + '</b> tracked · <b style="color:#dc2626">' + s.expired + '</b> expired · <b style="color:#ea580c">' + s.urgent + '</b> urgent · <b>' + s.critical + '</b> critical · <b style="color:#ca8a04">' + s.due + '</b> upcoming · health <b>' + s.score + '</b></p>';
    scopes.forEach(([sc, label]) => {
      const items = sortItems(DATA.filter(i => i.scope === sc && i.active !== false));
      if (!items.length) return;
      html += '<h2 style="margin:18px 0 6px">' + label + ' (' + items.length + ')</h2><table class="btable"><thead><tr><th>Entity</th><th>Item</th><th>Expires</th><th>Status</th><th>Proof</th></tr></thead><tbody>' +
        items.map(it => { const st = computeStatus(it); return '<tr><td>' + esc(it.entity) + '</td><td>' + esc(it.category) + '</td><td>' + (it.expires ? fmtD(it.expires) : (it.permanent ? "Permanent" : "—")) + '</td><td>' + st.label + '</td><td>' + (it.isFile ? "on file" : "-") + '</td></tr>'; }).join("") + '</tbody></table>';
    });
    html += '</div>';
    $("#printArea").innerHTML = html;
    document.body.classList.add("printing"); window.print();
    setTimeout(() => document.body.classList.remove("printing"), 500);
  }

  // ================= ATTACH PICKER (auto-detect available docs) =================
  function openAttachPicker(it) {
    const files = ((window.SENTINEL_SEED && window.SENTINEL_SEED.entityFiles) || {})[it.entityKey] || [];
    const fileRows = files.length ? files.map((f, i) => '<div class="pal-item" data-i="' + i + '"><div class="ico s-good" style="width:30px;height:30px"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">' + ICONS.doc + '</svg></div><div style="flex:1"><div class="pal-cat" style="font-size:13px">' + esc(f.name) + '</div></div></div>').join("")
      : '<div class="item-sub">No documents detected in this entity’s folder.</div>';
    openModal("Attach proof document — " + esc(it.entity), '<div class="item-sub" style="margin-bottom:12px">Pick the file that proves <b>' + esc(it.category) + '</b>, or paste a path below.</div>' + fileRows +
      '<div class="drawer-actions" style="border:none;padding:14px 0 0"><input id="attachPath" placeholder="…or paste a relative path to a PDF" style="flex:2;padding:10px;border-radius:9px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)"><button class="save" id="attachManual">Attach</button></div>');
    function apply(link) { const rec = Object.assign({}, it, { fileLink: link, isFile: /\.(pdf|jpe?g|png|webp|gif|tiff?|heif?c?|docx?)$/i.test(link) }); saveItem(rec, false); logAudit("edit", rec, "attached document"); drawerItem = rec; closeModal(); renderDrawerView(rec); render(); toast("Document attached."); }
    [...$("#modalInner").querySelectorAll(".pal-item")].forEach(r => r.onclick = () => apply(files[+r.dataset.i].link));
    $("#attachManual").onclick = () => { const v = $("#attachPath").value.trim(); if (v) apply(v); };
  }

  // ================= BACKEND (local service) ACTIONS =================
  function svc(path, okMsg, confirmMsg) {
    if (confirmMsg && !confirm(confirmMsg)) return;
    toast("Working…");
    fetch("http://localhost:8765" + path, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ items: DATA }) })
      .then(r => r.json()).then(d => toast(d.ok ? okMsg : ("Failed: " + (d.message || "").slice(-140))))
      .catch(() => toast("Local service not running — open via Start-Sentinel.bat."));
  }
  function exportXlsx() { svc("/api/export-xlsx", "✓ Excel written: sentinel-export.xlsx (in the dashboard folder)."); }
  function emailProviders() { svc("/api/email-providers", "✓ Reminder emails sent to providers.", "Email each provider their own expiring credentials now? Only providers with an email on file and items due within 90 days will be contacted."); }

  // ================= MANAGE ACCESS (Microsoft accounts + per-tab permissions) =================
  const TAB_DEFS = [["provider", "Provider"], ["staff", "Staff"], ["facility", "Facility"], ["other", "Operational Readiness"]];
  function openAccessPanel() {
    openModal("Manage access", '<div class="item-sub">Loading…</div>');
    let me = "";
    const ip = "padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)";
    const tabBoxes = (id, tabs) => TAB_DEFS.map(([k, lab]) => '<label style="font-size:12px;display:inline-flex;align-items:center;gap:4px;margin-right:8px"><input type="checkbox" class="tb-' + id + '" data-t="' + k + '"' + (tabs.indexOf(k) >= 0 ? " checked" : "") + '>' + lab + '</label>').join("");
    const draw = (users) => {
      const rows = users.map((u, i) => {
        const isMe = u.email === (me || "").toLowerCase();
        return '<div style="border:1px solid var(--hair);border-radius:10px;padding:10px 12px;margin-bottom:8px">' +
          '<div style="display:flex;align-items:center;gap:8px;margin-bottom:6px"><b style="flex:1">' + esc(u.email) + '</b>' +
          (u.admin ? '<span class="ac renew">admin</span>' : '') + (isMe ? '<span class="item-sub">(you)</span>' : '') +
          (u.admin ? '' : '<button class="icon-btn arem" data-e="' + esc(u.email) + '">Remove</button>') + '</div>' +
          '<div>' + tabBoxes(i, u.tabs) +
          '<label style="font-size:12px;display:inline-flex;align-items:center;gap:4px;margin-right:8px;border-left:1px solid var(--hair);padding-left:8px" title="Admins can add, edit and delete. Unchecked = view only."><input type="checkbox" class="adm-' + i + '"' + (u.admin ? " checked" : "") + (isMe ? " disabled" : "") + '> Admin (can edit)</label>' +
          '<button class="icon-btn asave" data-e="' + esc(u.email) + '" data-i="' + i + '" style="margin-left:6px">Save</button></div></div>';
      }).join("");
      openModal("Manage access — accounts &amp; tabs",
        '<div class="item-sub" style="margin-bottom:10px">Each Microsoft account below can sign in and see <b>only the ticked tabs</b>. Add a coworker’s <b>@wcgtx.com</b> email and choose their tabs.</div>' +
        rows +
        '<div style="border-top:1px solid var(--hair);margin-top:10px;padding-top:10px"><div class="dl">Add someone</div>' +
        '<div style="display:flex;gap:6px;margin:6px 0"><input id="aEmail" type="email" placeholder="name@wcgtx.com" style="flex:1;' + ip + '"></div>' +
        '<div id="newTabs">' + TAB_DEFS.map(([k, lab]) => '<label style="font-size:12px;display:inline-flex;align-items:center;gap:4px;margin-right:8px"><input type="checkbox" class="tb-new" data-t="' + k + '" checked>' + lab + '</label>').join("") +
        '<label style="font-size:12px;display:inline-flex;align-items:center;gap:4px;margin-right:8px;border-left:1px solid var(--hair);padding-left:8px" title="Admins can add, edit and delete. Leave unchecked for view-only access."><input type="checkbox" id="aAdmin"> Admin (can edit)</label></div>' +
        '<button class="btn-primary" id="aAdd" style="max-width:160px;margin-top:8px">Add account</button></div>' +
        '<div class="auth-msg" id="aMsg" style="min-height:16px;margin-top:6px"></div>');
      [...$("#modalInner").querySelectorAll(".arem")].forEach(b => b.onclick = () => post({ action: "remove", email: b.dataset.e }));
      [...$("#modalInner").querySelectorAll(".asave")].forEach(b => b.onclick = () => {
        const tabs = [...$("#modalInner").querySelectorAll(".tb-" + b.dataset.i + ":checked")].map(c => c.dataset.t);
        const admBox = $("#modalInner").querySelector(".adm-" + b.dataset.i);
        post({ action: "save", email: b.dataset.e, tabs: tabs, admin: admBox ? admBox.checked : false });
      });
      $("#aAdd").onclick = () => {
        const v = $("#aEmail").value.trim(); if (!v) { $("#aMsg").textContent = "Enter an email."; return; }
        const tabs = [...$("#modalInner").querySelectorAll(".tb-new:checked")].map(c => c.dataset.t);
        post({ action: "save", email: v, tabs: tabs, admin: $("#aAdmin") ? $("#aAdmin").checked : false });
      };
    };
    const post = (body) => {
      $("#aMsg") && ($("#aMsg").textContent = "Saving…");
      fetch("/api/allowed", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) })
        .then(r => r.json()).then(d => { if (d.users) { toast("Access updated."); draw(d.users); } else toast(d.error || "Failed"); })
        .catch(() => toast("Couldn’t reach the server."));
    };
    fetch("/api/allowed").then(r => r.json()).then(d => {
      if (d.error) { openModal("Manage access", '<div class="empty"><h3>Admins only</h3><p>' + esc(d.error) + '</p></div>'); return; }
      me = d.me || ""; draw(d.users || []);
    }).catch(() => openModal("Manage access", '<div class="empty"><h3>Unavailable</h3><p>This is only available on the signed-in cloud app.</p></div>'));
  }

  // ================= STAFF LOGINS / ROLES =================
  function lsUsers() { try { return JSON.parse(localStorage.getItem(USERS_KEY) || "[]"); } catch (e) { return []; } }
  function openUsers() {
    if (!CURRENT_USER || CURRENT_USER.role !== "admin") { openModal("Staff logins", LOCK_MSG); return; }
    const users = lsUsers();
    const list = users.length ? users.map((u, i) => '<div class="audit-row"><span class="ac ' + (u.readonly ? "edit" : "renew") + '">' + (u.readonly ? "view-only" : "staff") + '</span><div style="flex:1"><b>' + esc(u.label || "") + '</b> — tabs: ' + esc((u.tabs || ["all"]).join(", ")) + '</div><button class="icon-btn udel" data-i="' + i + '">Remove</button></div>').join("")
      : '<div class="item-sub">No extra logins yet. The main login (iaijaz) is the administrator.</div>';
    const ip = "padding:9px;border-radius:8px;border:1px solid var(--hair);background:var(--surface-solid);color:var(--ink)";
    const form = '<h3 style="margin:20px 0 10px;font-size:13px">Add a staff login</h3><div style="display:grid;gap:8px">' +
      '<input id="uLabel" placeholder="Name / label (e.g. Frisco DON, or Inspector)" style="' + ip + '">' +
      '<input id="uId" placeholder="Login ID" style="' + ip + '"><input id="uPw" type="password" placeholder="Password" style="' + ip + '">' +
      '<div style="display:flex;gap:14px;flex-wrap:wrap">' + ["provider", "staff", "facility", "other"].map(t => '<label class="toggle-pill"><input type="checkbox" class="uTab" value="' + t + '" checked> ' + t + '</label>').join("") + '</div>' +
      '<label class="toggle-pill"><input type="checkbox" id="uRO"> Read-only (can view, cannot edit) — use this for a share/inspector login</label>' +
      '<button class="save" id="uAdd" style="padding:10px;border-radius:9px;border:none;color:var(--accent-ink);background:var(--accent);font-weight:700">Add login</button></div>' +
      '<div class="item-sub" style="margin-top:10px">Stored in this browser (hashes only). To use these on other PCs, click “Download config.js” and replace the file.</div>' +
      '<button class="icon-btn" id="uDownload" style="margin-top:8px">Download config.js</button>';
    openModal("Staff logins & roles", list + form);
    [...$("#modalInner").querySelectorAll(".udel")].forEach(b => b.onclick = () => { const a = lsUsers(); a.splice(+b.dataset.i, 1); localStorage.setItem(USERS_KEY, JSON.stringify(a)); openUsers(); toast("Login removed."); });
    $("#uAdd").onclick = () => {
      const id = $("#uId").value.trim(), pw = $("#uPw").value, label = $("#uLabel").value.trim();
      if (!id || !pw) { toast("Login ID and password are required."); return; }
      const tabs = [...$("#modalInner").querySelectorAll(".uTab:checked")].map(c => c.value);
      const a = lsUsers(); a.push({ label: label || id, idHash: hash(id), pwHash: hash(pw), tabs: tabs, readonly: $("#uRO").checked });
      localStorage.setItem(USERS_KEY, JSON.stringify(a)); openUsers(); toast("Login added: " + (label || id));
    };
    $("#uDownload").onclick = () => {
      const cfg = { configured: true, loginIdHash: CFG.loginIdHash, loginPwHash: CFG.loginPwHash, tabHashes: CFG.tabHashes, users: lsUsers() };
      download("config.js", "/* Sentinel config with staff logins (hashes only). */\nwindow.SENTINEL_CONFIG = " + JSON.stringify(cfg, null, 2) + ";\n", "text/javascript");
      toast("config.js downloaded — replace the one in the folder.");
    };
  }

  function applyUploads(u) {
    if (!u) return;
    // /api/uploads-map answers HTTP 200 with { ok:false, message } when Graph errors. Treating
    // that error object as the attachment map made EVERY document on the board disappear (no
    // item id matches, supplemental empties) — and the sync still toasted "Documents updated."
    // A failed read must change nothing at all.
    if (u.ok === false) return;
    // /api/uploads-map now returns { attachments, supplemental }. Old shape (a flat map
    // keyed by item id) is still accepted for the local Python relay.
    ATTACHMENTS = (u && u.attachments) ? u.attachments : u;
    // Replace LIVE_SUPP with the freshly received supplementals (handles adds + deletes).
    LIVE_SUPP = (u && Array.isArray(u.supplemental)) ? u.supplemental : [];
    supportingIndexLoaded = Array.isArray(u.supplemental);
    buildData();          // rebuilds DATA and re-applies ATTACHMENTS via attachUploads()
  }
  function handleDeepLink() {
    const alert=new URLSearchParams(location.search).get('alerts');
    if(['provider','staff','facility','other'].includes(alert)&&UNLOCKED.has(alert)&&(!CURRENT_USER||CURRENT_USER.tabs.includes(alert))){
      const severity=new URLSearchParams(location.search).get('severity');
      state.tab=alert;state.status=['expired','urgent','critical','due'].includes(severity)?severity:'';
      state.view='list';state.sort='status';state.showInactive=false;state.facility='all';state.quickView='';state.category='';state.search='';
      const site=new URLSearchParams(location.search).get('site');
      state.drill=['facility','other'].includes(alert)&&['Castle Hills ER','Frisco ER'].includes(site)?[site]:[];
      render();return;
    }
    const m = /[#&]item=([^&]+)/.exec(location.hash); if (!m) return;
    const id = decodeURIComponent(m[1]); const it = DATA.find(x => x.id === id);
    try { history.replaceState(null, "", location.href.split("#")[0]); } catch (e) {}
    if (!it) return;
    if (CURRENT_USER && CURRENT_USER.tabs.indexOf(it.scope) < 0) return;
    const go = () => { state.tab = it.scope; render(); openDrawer(it, false); };
    if (UNLOCKED.has(it.scope)) go(); else promptTabCode(it.scope, go);
  }

  // ================= ASK-A-QUESTION (smart query) =================
  const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
  function smartQuery(q, pool) {
    q = q.toLowerCase(); let used = false, arr = pool.slice();
    const has = w => q.indexOf(w) >= 0;
    if (has("provider")) { arr = arr.filter(i => i.scope === "provider"); used = true; }
    if (has("facilit")) { arr = arr.filter(i => i.scope === "facility"); used = true; }
    if (has("expired")) { arr = arr.filter(i => computeStatus(i).key === "expired"); used = true; }
    else if (has("urgent")) {arr=arr.filter(i=>computeStatus(i).key==="urgent");used=true;} else if (has("critical")) { arr = arr.filter(i => computeStatus(i).key === "critical"); used = true; }
    else if (has("due") || has("expiring") || has("soon")) { arr = arr.filter(i => ["due", "critical", "urgent", "expired"].indexOf(computeStatus(i).key) >= 0); used = true; }
    if (has("missing") && (has("proof") || has("document") || has("doc"))) { arr = arr.filter(i => (i.isFile === false && !i.centralProof)); used = true; }
    // month
    const mi = MONTHS.findIndex(m => has(m.slice(0, 4)) && (has(m) || true) && new RegExp(m.slice(0, 3)).test(q));
    const monthHit = MONTHS.findIndex(m => has(m));
    if (monthHit >= 0) { const now = today(); let y = now.getFullYear(); if (monthHit < now.getMonth()) y++; arr = arr.filter(i => { const e = parseD(i.expires); return e && e.getMonth() === monthHit && e.getFullYear() === y; }); used = true; }
    // next N days
    const nd = /next\s+(\d+)\s*day/.exec(q); if (nd) { const n = +nd[1]; arr = arr.filter(i => { const s = computeStatus(i); return s.days != null && s.days >= 0 && s.days <= n; }); used = true; }
    if (has("this month")) { const now = today(); arr = arr.filter(i => { const e = parseD(i.expires); return e && e.getMonth() === now.getMonth() && e.getFullYear() === now.getFullYear(); }); used = true; }
    // category keyword (dea, license, cme, bls, acls, clia, cola, board, oig, npdb, tsca, flu, tb, malpractice, pharmacy, x-ray)
    const cats = ["dea", "license", "cme", "bls", "acls", "pals", "atls", "board", "oig", "npdb", "tsca", "flu", "tb", "malpractice", "pharmacy", "x-ray", "clia", "cola", "occupancy", "npi"];
    const catHit = cats.find(c => has(c));
    if (catHit) {
      if (/\b(no|without|missing)\b/.test(q) && !has("proof")) {
        // entities lacking this category entirely
        const haveCat = new Set(pool.filter(i => i.category.toLowerCase().indexOf(catHit) >= 0).map(i => i.entityKey));
        const ents = [...new Set(pool.map(i => i.entityKey))].filter(k => !haveCat.has(k));
        arr = pool.filter(i => ents.indexOf(i.entityKey) >= 0);
        // collapse to one row per entity
        const seen = {}; arr = arr.filter(i => seen[i.entityKey] ? false : (seen[i.entityKey] = true));
        used = true;
      } else { arr = arr.filter(i => i.category.toLowerCase().indexOf(catHit) >= 0); used = true; }
    }
    return used ? arr : null;
  }

  if(typeof module!=='undefined' && module.exports && typeof document==='undefined'){
    window.SentinelEvidence=require('./lib/evidence');
    module.exports=function alertRows(items,overlay,attachments,supplemental,day,includeCurrent=false){
      window.SENTINEL_SEED={items};window.alertDay=day;
      OVERLAY=Object.assign({edits:{},added:[],deleted:[],leads:{}},overlay);
      ATTACHMENTS=attachments;LIVE_SUPP=supplemental;supportingIndexLoaded=true;
      buildData();
      return ['provider','staff','facility','other'].flatMap(scope=>tabItems(scope).map(i=>{
        const st=computeStatus(i);
        return {id:i.id,scope,entity:cardName(i),category:i.category,date:i.expires,key:st.key,days:st.days};
      }).filter(r=>['expired','urgent','critical','due'].includes(r.key)||(includeCurrent&&r.key==='good')));
    };return;
  }
  // ---------- boot ----------
  if ("serviceWorker" in navigator && location.protocol.indexOf("http") === 0) {
    try { navigator.serviceWorker.register("service-worker.js").catch(() => {}); } catch (e) {}
  }
  document.addEventListener("DOMContentLoaded", bootSentinel);
  if (document.readyState !== "loading") bootSentinel();
})(typeof window==='undefined'?{}:window);
