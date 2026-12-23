// Apply roster_delta.json on top of the baked data.json items, so newly-added providers
// (added via the dashboard "+ Add provider" or by a new Provider/<Name>/ folder) appear
// immediately without a full Python regenerate. Shared by /api/data and /api/provider.
const { accessToken, drivePath, readJsonAt } = require("./graph");
const { cellText } = require("./excel");

function slug(l, f) { return (l + "-" + (f || "")).replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "").toLowerCase(); }
function spUrl(name) {
  return "https://wcgtx.sharepoint.com/sites/CorporateArchivesDirectory/Shared%20Documents/Sama%20Farooqui/Sentinel/Provider/"
    + name.split("/").map(encodeURIComponent).join("/");
}

const CRED = [
  ["State Medical License","Texas Medical Board",90], ["Individual DEA Registration","DEA",60],
  ["ACLS Certification","AHA",60], ["ATLS Certification","ACS",60], ["PALS Certification","AHA",60],
  ["BLS Certification","AHA",60], ["Board Certification","Specialty Board",180],
  ["Driver's License","Texas DPS",30], ["Medical Diploma","Medical School",0],
  ["Influenza Vaccination","Employee Health",14], ["TB Screening","Employee Health",60],
  ["CME (20 hrs / 2 yrs)","TMB / CME",60], ["TSCA Documents","WCGTX",60],
  ["NPDB Query (2 yrs)","NPDB",60], ["OIG / SAM Exclusion Check","OIG",14],
  ["NPI Verification","NPPES",0], ["Initial Application","WCGTX",0],
  ["CV / Resume","WCGTX",0], ["Delineation of Privileges (DOP)","WCGTX",0],
  ["Peer References","WCGTX",0], ["Malpractice / COI Insurance","Carrier",60],
];

async function applyRosterDelta(items) {
  // COPY each item, don't just copy the array. `items` is the module-cached require("../data.json")
  // array, which lives for the whole lifetime of a warm serverless instance. The merge below sets
  // `active`, `expires` and `pending` on these objects — with a shallow slice() those writes stuck
  // to the shared cache, so a date later corrected or cleared in Excel kept showing on the
  // dashboard (nothing resets a field the new delta simply omits), and two instances served
  // different data. Only provider items are mutated, so only those need cloning.
  let out = items.map(i => (i && i.scope === "provider") ? Object.assign({}, i) : i);
  try {
    const token = await accessToken();
    const delta = await readJsonAt(token, drivePath("_Sentinel/roster_delta.json"));
    if (!delta) return out;

    // ---- Corruption guard --------------------------------------------------------------------
    // A delta produced by a mis-read roster (e.g. a stray leading column shifting the layout, so
    // the "last name" cell reads a status value like "THHS Email Sent") can list almost every
    // real provider as "removed" and inject a junk "new provider" per row. That wipes the real
    // board and floods it with blank stubs. Detect that shape and skip the provider-side merge
    // entirely, falling back to the clean baked data.json. Staff sync (below) is unaffected.
    const bakedKeys = new Set(out.filter(i => i.scope === "provider").map(i => i.entityKey));
    // A "junk" name is spreadsheet text that cannot be a person: a status/column label, or an
    // all-digits cell. Deliberately NOT "contains a digit" — a single odd row must never be able
    // to suppress every legitimately-added provider.
    const isJunkName = s => {
      const n = String(s || "").trim().toLowerCase();
      if (!n) return false;
      return /\b(thhs|email sent|requested|rqstd|verify|verifiy|yrly|exp date)\b/.test(n) || /^\d+$/.test(n.replace(/\s+/g, ""));
    };
    const newList = delta.newProviders || [];
    const junkCount = newList.filter(p => isJunkName(p.last) || isJunkName(p.first)).length;
    // Systematic misparse (not one bad row): most of the "new" names are unusable label text.
    const newBad = newList.length >= 2 && junkCount > newList.length * 0.3;
    // Count UNIQUE provider keys — a delta written by an older build could repeat a key once per
    // credential row, which would make this look like a mass deletion when it is not.
    const removedHit = new Set((delta.removed || []).filter(k => bakedKeys.has(k))).size;
    // 60%, not 30%: the baked data.json is a point-in-time bake and the workbook is edited daily,
    // so a fair number of providers legitimately disappear from it over time. Only a near-total
    // mismatch means the roster misparsed. Too tight a threshold here silently suppressed the
    // whole provider merge, which hid every newly added provider.
    const removesTooMany = bakedKeys.size > 0 && removedHit > bakedKeys.size * 0.6;
    const deltaCorrupt = newBad || removesTooMany;
    // Surface the suppression to callers. Silently falling back to baked data is exactly how a
    // stale board went unnoticed: newly added providers simply never appeared and nothing said
    // why. Attached to the returned array so no call site's signature changes.
    if (deltaCorrupt) {
      out.deltaSuppressed = {
        reason: newBad
          ? junkCount + " of " + newList.length + " new provider names read as column labels, so the roster layout has probably changed"
          : removedHit + " of " + bakedKeys.size + " known providers would have been dropped at once",
        generatedAt: delta.generatedAt || null,
      };
    }

    if (!deltaCorrupt) {
      const inactSet = new Set(delta.inactivated || []);
      const goneSet = new Set(delta.removed || []);
      out = out.filter(i => !(i.scope === "provider" && goneSet.has(i.entityKey)));
      out.forEach(i => { if (i.scope === "provider" && inactSet.has(i.entityKey)) i.active = false; });
      const existingKeys = new Set(out.filter(i => i.scope === "provider").map(i => i.entityKey));
      newList.forEach(p => {
        // Older roster deltas may still contain Excel rich-text/hyperlink objects. Normalize
        // them while reading so deploying this fix removes the phantom card immediately,
        // without waiting for the next roster regeneration.
        const last = cellText(p.last).replace(/[\*,()]+/g, "").trim();
        const first = cellText(p.first).trim();
        // Skip individual unusable rows (a stray label in the name column) even when the delta
        // as a whole looks healthy — one bad row shouldn't become a phantom provider card.
        if (!last || isJunkName(last) || isJunkName(first)) return;
        const ekey = slug(last, first);
        if (existingKeys.has(ekey)) return;
        const entity = (first + " " + last).trim();
        const folder = spUrl(entity);
        CRED.forEach(([cat, auth, lead]) => {
          out.push({
            id: slug(ekey, cat), scope: "provider", entity, entityKey: ekey,
            category: cat, authority: auth, renewalLeadDays: lead,
            expires: null, pending: true, isFile: false, active: true,
            fileLink: folder, folderLink: folder, owner: entity,
            notes: "New provider — awaiting roster data + uploads",
            liveAdded: true,
          });
        });
      });
    }
    // Apply expiry dates read straight from the Excel Credentials cells (so dates a human
    // types directly into the sheet show on the dashboard). Keyed by entityKey|category.
    // Skipped when the delta is corrupt — those keys/dates came from a mis-read layout.
    if (!deltaCorrupt && Array.isArray(delta.dates) && delta.dates.length) {
      const dmap = {};
      delta.dates.forEach(d => { if (d && d.entityKey && d.category && d.expires) dmap[d.entityKey + "|" + d.category] = d.expires; });
      out.forEach(i => {
        if (i.scope !== "provider") return;
        const hit = dmap[i.entityKey + "|" + i.category];
        if (hit) { i.expires = hit; i.pending = false; i.fromExcel = true; }
      });
    }
    // Contact details from the COI Roster sheet (degree/title + email). Applied to every one of a
    // provider's items so any view can read them off the first item it has. Safe regardless of the
    // corruption guard above: these only ADD fields, they never remove or reassign a provider.
    if (delta.contacts && typeof delta.contacts === "object") {
      out.forEach(i => {
        if (i.scope !== "provider") return;
        const c = delta.contacts[i.entityKey];
        if (!c) return;
        if (c.email && !i.email) i.email = c.email;
        if (c.title) i.providerTitle = c.title;
      });
    }
    // Live staff: when a staff_delta exists (written by Sync from Excel / daily regen), drop the
    // baked scope:staff items and use the fresh ones — so staff stay in sync with the RN/FD sheets.
    try {
      const sd = await readJsonAt(token, drivePath("_Sentinel/staff_delta.json"));
      if (sd && Array.isArray(sd.items) && sd.items.length) {
        // Same corruption guard the provider side gets. This REPLACES all baked staff data, so a
        // misparsed RN/FD workbook (the same leading-column edit that broke the physician roster)
        // would otherwise wipe the Staff tab and fill it with label text. Only swap in the live
        // staff when the names look like names and the count is in the right ballpark.
        const sites = ['Castle Hills ER','Frisco ER'];
        const roles = ['RN','Front Desk'];
        const covered = i=>i.scope==='staff' && sites.includes(i.staffFacility||i.facility) && roles.includes(i.role);
        const complete = sites.every(site=>roles.every(role=>sd.items.some(i=>covered(i) && (i.staffFacility||i.facility)===site && i.role===role && i.active && !i.training)));
        const bakedStaff = out.filter(covered).length;
        const names = [...new Set(sd.items.map(i => String(i.entity || "").trim()))].filter(Boolean);
        const junk = names.filter(isJunkName).length;
        const sane = names.length > 0 && junk <= names.length * 0.3 &&
                     (bakedStaff === 0 || sd.items.length >= bakedStaff * 0.5);
        if (sane && complete) {
          const current = new Map(sd.items.filter(covered).map(i=>[i.id,i]));
          out = out.filter(i=>!covered(i) && !(i.scope==='staff' && current.has(i.id))).concat([...current.values()]);
        }
      }
    } catch (e2) { /* keep baked staff if the live staff delta can't be read */ }
  } catch (e) { /* delta is optional; failures don't break the response */ }
  return out;
}

module.exports = { applyRosterDelta };
