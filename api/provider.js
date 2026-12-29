// Private provider self-service portal and photo delivery.
// Staff issue a signed, seven-day link. Opening it creates a private provider cookie, after
// which the provider can see and upload only their own credential checklist.
const data = require("../data.json");
const { applyRosterDelta } = require("../lib/delta");
const {
  getSession, getProviderSession, signProviderAccess, verifyProviderAccess,
  providerCookieHeader,
} = require("../lib/session");
const {
  accessToken, readJsonAt, drivePath, docsPathFromUrl, docsRoot, encPath,
} = require("../lib/graph");

const SUPP = drivePath("_Sentinel/supplemental_detected.json");
const PORTAL_SECONDS = 60 * 60 * 24 * 7;
let photoRecordsCache = null, photoRecordsPending = null;
async function photoRecords() {
  if (photoRecordsCache && photoRecordsCache.until > Date.now()) return photoRecordsCache.items;
  if (!photoRecordsPending) photoRecordsPending = (async () => {
    const token = await accessToken();
    const live = Object.values((await readJsonAt(token, SUPP)) || {}).filter(photoLike);
    const items = live.concat((data.items || []).filter(photoLike)).sort((a,b)=>Number(/\.pdf(?:$|[?#])/i.test(a.fileLink))-Number(/\.pdf(?:$|[?#])/i.test(b.fileLink)));
    photoRecordsCache = { items, until: Date.now() + 60000 };
    return items;
  })();
  try { return await photoRecordsPending; } finally { photoRecordsPending = null; }
}

function slim(i) {
  return {
    id: i.id, category: i.category, authority: i.authority, expires: i.expires,
    isFile: i.isFile, entity: i.entity, entityKey: i.entityKey, active: i.active,
  };
}
function canUseProviders(session) {
  return !!(session && (session.admin || (Array.isArray(session.tabs) && session.tabs.includes("provider"))));
}
function photoLike(i) {
  if(!i||i.scope!=='provider'||!i.isFile||!i.fileLink)return false;
  let path=String(i.fileLink).split(/[?#]/)[0];
  try{path=decodeURIComponent(path)}catch(_){return false}
  const name=path.split('/').pop().replace(/[_-]/g,' ');
  return !/outlook.files|thumbnail|passport|driver.?s? license|do not use|photo id|photo identification|badge id|waiver|release|consent/i.test(path.replace(/[_-]/g,' ')) && /\b(photo|headshot|portrait|picture)\b/i.test(name) && /\.(pdf|png|jpe?g|webp)$/i.test(name);
}
async function readBody(req) {
  if (req.body && typeof req.body === "object") return req.body;
  if (typeof req.body === "string") { try { return JSON.parse(req.body); } catch (e) { return {}; } }
  let raw = "";
  await new Promise(resolve => { req.on("data", c => raw += c); req.on("end", resolve); });
  try { return JSON.parse(raw || "{}"); } catch (e) { return {}; }
}
async function providerItems() {
  // Newly scanned files (including photos) should reach the portal without waiting for a deploy.
  // If Microsoft is briefly unavailable, keep serving the baked roster instead of blanking it.
  const [baseAll, live] = await Promise.all([
    applyRosterDelta(data.items || []),
    (async () => {
      try {
        const token = await accessToken();
        return Object.values((await readJsonAt(token, SUPP)) || {}).filter(i => i && i.scope === "provider");
      } catch (e) { return []; }
    })(),
  ]);
  const base = baseAll.filter(i => i && i.scope === "provider");
  const byId = new Map();
  base.concat(live).forEach(i => { if (i && i.id) byId.set(i.id, i); });
  const evidence = await require("../lib/live-evidence").readEvidence(await accessToken());
  return Array.from(byId.values()).map(i => require("../lib/evidence").apply(i, evidence[i.id]));
}
function sendRedirect(res, location, cookie) {
  if (cookie) res.setHeader("Set-Cookie", cookie);
  res.writeHead(302, { Location: location, "Cache-Control": "no-store" });
  res.end();
}
async function sendPhoto(res, input) {
  const records = Array.isArray(input) ? input : [input];
  const paths = [...new Set(records.filter(photoLike).map(i=>docsPathFromUrl(i.fileLink)).filter(Boolean))].slice(0,5);
  if(!paths.length){ res.status(404).end(); return; }
  const headers = { Authorization: 'Bearer ' + await accessToken() };
  for(const path of paths){
    const base = docsRoot()+'/root:/'+encPath(path)+':/';
    const variants = ['thumbnails/0/large/content','thumbnails/0/medium/content'];
    if(/\.(png|jpe?g|webp)$/i.test(path))variants.push('content');
    for(const suffix of variants){
      try {
        const r=await fetch(base+suffix,{headers});
        if(r.status===429){res.status(503).end();return;}
        if(!r.ok)continue;
        const type=r.headers.get('content-type')||'';
        const bytes=Buffer.from(await r.arrayBuffer());
        if(!bytes.length)continue;
        const mime=bytes[0]===255&&bytes[1]===216?'image/jpeg':bytes[0]===137&&bytes[1]===80?'image/png':/^image\/(webp|gif)$/i.test(type)?type:null;
        if(!mime)continue;
        res.setHeader('Content-Type',mime);
        res.setHeader('Cache-Control','private, max-age=300');
        res.setHeader('X-Content-Type-Options','nosniff');
        res.status(200).send(bytes);return;
      }catch(_){continue;}
    }
  }
  res.status(404).end();
}

module.exports = async (req, res) => {
  res.setHeader("Cache-Control", "no-store");
  res.setHeader("X-Content-Type-Options", "nosniff");
  const u = new URL(req.url, "http://localhost");

  // Redeem the signed URL once, then remove its secret from the browser address bar.
  const portalToken = u.searchParams.get("portal");
  if (portalToken) {
    const access = verifyProviderAccess(portalToken);
    if (!access) { sendRedirect(res, "/provider.html?expired=1"); return; }
    sendRedirect(res, "/provider.html", providerCookieHeader(portalToken, PORTAL_SECONDS));
    return;
  }

  const staff = getSession(req);
  const provider = getProviderSession(req);

  // Staff-only link creation. The link contains no Microsoft or SharePoint credentials.
  if (req.method === "POST" && u.searchParams.get("issue") === "1") {
    if (!canUseProviders(staff)) { res.status(403).json({ error: "provider access required" }); return; }
    const body = await readBody(req);
    const entityKey = String(body.entityKey || "").trim();
    const all = await providerItems();
    const first = all.find(i => i.entityKey === entityKey);
    if (!first) { res.status(404).json({ error: "provider not found" }); return; }
    const token = signProviderAccess(entityKey, PORTAL_SECONDS);
    res.status(200).json({
      ok: true, entity: first.entity, expiresInDays: 7,
      path: "/api/provider?portal=" + encodeURIComponent(token),
    });
    return;
  }

  if (!staff && !provider) { res.status(401).json({ error: "private link required" }); return; }
  if (staff && !canUseProviders(staff)) { res.status(403).json({ error: "provider access required" }); return; }

  try {
    // An avatar must not download and merge every provider's full evidence/roster data.
    // A dashboard of 100 avatars otherwise generates hundreds of Microsoft requests.
    if (u.searchParams.get("photo") === "1") {
      const key = provider ? provider.entityKey : String(u.searchParams.get("e") || "").trim();
      if (!key) { res.status(400).end(); return; }
      const photo = (await photoRecords()).filter(i => i.entityKey === key);
      await sendPhoto(res, photo);
      return;
    }
    const all = await providerItems();
    const requested = String(u.searchParams.get("e") || "").trim();
    const itemId = String(u.searchParams.get("item") || "").trim();
    let ekey = provider ? provider.entityKey : requested;
    let current = null;
    if (itemId) {
      current = all.find(i => i.id === itemId) || null;
      if (current && !ekey) ekey = current.entityKey;
    }
    // A provider cookie is permanently locked to its own entity, regardless of query strings.
    if (provider) ekey = provider.entityKey;
    if (!ekey) { res.status(400).json({ error: "provider not specified" }); return; }
    if (current && current.entityKey !== ekey) current = null;

    const mine = all.filter(i => i.entityKey === ekey);
    if (!mine.length) { res.status(404).json({ error: "provider not found" }); return; }
    const photo = mine.find(photoLike) || null;
    if (u.searchParams.get("photo") === "1") { await sendPhoto(res, photo); return; }

    res.status(200).json({
      entity: mine[0].entity || "", entityKey: ekey, hasPhoto: !!photo,
      items: mine.map(slim), current: current ? slim(current) : null,
    });
  } catch (e) {
    res.status(500).json({ error: String(e.message || e) });
  }
};

module.exports.photoLike = photoLike;
module.exports.providerItems = providerItems;
