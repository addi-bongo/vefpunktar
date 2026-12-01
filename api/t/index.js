// Verkpunktar – tímaskráning starfsmanna (persónulegur tengill, án innskráningar).
//   GET  /api/t/{token}        -> starfsmaður, verkefni, opin færsla og nýlegar færslur
//   POST /api/t/{token}/inn    -> {pid, loc, note}  byrja vinnu á verkefni
//   POST /api/t/{token}/hle    -> byrja / ljúka hléi
//   POST /api/t/{token}/ut     -> {loc, note}  hætta
// Gögn: Verkpunktar/_gogn/timar/stillingar.json (starfsmenn + staðsetning verkefna, appið skrifar)
//       Verkpunktar/_gogn/timar/faerslur-YYYY-MM.json (færslur, bæði appið og þessi bakendi skrifa)
// Staðsetning er aðeins skráð við inn- og útstimplun. Tími er alltaf tími þjónsins.
"use strict";

const GRAPH = "https://graph.microsoft.com/v1.0";
const ROOT = process.env.VP_ROOT || "Verkpunktar";
const DATA = "_gogn";
// Tvö aðskilin svæði: hvort með sína starfsmenn, tímaskráningu og verkefnamöppu.
const AREAS = [
  { key: "verktakar", dir: "Verktakar", tdir: DATA + "/timar" },
  { key: "bygg", dir: "Byggingafélag", tdir: DATA + "/timar-bygg" },
];
const AREA_DIRS = AREAS.map((a) => a.dir);
const TOKEN_RE = /^[A-Za-z0-9]{20,40}$/;
const DEFAULT_TASKS = ["Gluggaskipti", "Smíði", "Frágangur", "Niðurrif", "Viðgerðir", "Akstur", "Annað"];
const needGps = (st, w) => w.gps === "krafist" || (!!(st && st.gpsAll) && w.gps !== "valfrjalst");
const tasksOf = (st) => (Array.isArray(st && st.tasks) && st.tasks.length ? st.tasks : DEFAULT_TASKS).map((x) => String(x).slice(0, 40));

let appTok = null;
async function graphToken() {
  if (appTok && appTok.exp > Date.now() + 60000) return appTok.t;
  const body = new URLSearchParams({
    client_id: process.env.VP_CLIENT_ID,
    client_secret: process.env.VP_CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const r = await fetch(`https://login.microsoftonline.com/${process.env.VP_TENANT_ID}/oauth2/v2.0/token`, { method: "POST", body });
  if (!r.ok) {
    let c = ""; try { const e = await r.json(); c = (e.error_codes && e.error_codes[0]) || e.error || ""; } catch (x) {}
    throw new Error("Auðkenning við Microsoft mistókst (" + r.status + (c ? " AADSTS" + c : "") + ")");
  }
  const j = await r.json();
  appTok = { t: j.access_token, exp: Date.now() + j.expires_in * 1000 };
  return appTok.t;
}
async function g(path, opt = {}) {
  const t = await graphToken();
  return fetch(path.startsWith("http") ? path : GRAPH + path, { ...opt, headers: { Authorization: "Bearer " + t, ...(opt.headers || {}) } });
}
const drive = () => `/drives/${process.env.VP_DRIVE_ID}`;
const enc = (s) => s.split("/").map(encodeURIComponent).join("/");
const itemPath = (rel) => `${drive()}/root:/${enc(ROOT + (rel ? "/" + rel : ""))}`;
async function gErr(r, what) {
  let c = ""; try { const e = await r.json(); c = (e.error && e.error.code) || ""; } catch (x) {}
  return new Error(what + " " + r.status + (c ? " " + c : ""));
}

async function readJson(rel) {
  const r = await g(itemPath(rel) + "?$select=id,eTag");
  if (r.status === 404) return null;
  if (!r.ok) throw await gErr(r, "Graph");
  const it = await r.json();
  const c = await g(`${drive()}/items/${it.id}/content`);
  if (!c.ok) throw new Error("Graph content " + c.status);
  let d = {};
  try { d = await c.json(); } catch (e) {}
  return { d, eTag: it.eTag };
}
async function writeJson(rel, d, eTag) {
  const h = { "Content-Type": "application/json" };
  if (eTag) h["If-Match"] = eTag; else h["If-None-Match"] = "*";
  return g(itemPath(rel) + ":/content", { method: "PUT", headers: h, body: JSON.stringify(d) });
}
// Uppfærir (eða stofnar) JSON-skrá með eTag-vörn.
async function updateJson(rel, fn, init) {
  for (let a = 0; a < 6; a++) {
    const cur = await readJson(rel);
    const base = cur ? cur.d : init();
    const next = fn(base);
    if (next === undefined) return base;
    const r = await writeJson(rel, next, cur && cur.eTag);
    if (r.ok) return next;
    if (![409, 412].includes(r.status)) throw new Error("Vistun mistókst (" + r.status + ")");
    await new Promise((s) => setTimeout(s, 250 + Math.random() * 500));
  }
  throw new Error("Vistun mistókst – reyndu aftur");
}

const json = (status, body) => ({
  status,
  headers: { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" },
  body: JSON.stringify(body),
});
class UErr extends Error { constructor(s, m) { super(m); this.s = s; } }
const clean = (s, n) => String(s == null ? "" : s).replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, " ").trim().slice(0, n);
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const monthKey = (t) => new Date(t).toISOString().slice(0, 7);
const prevMonth = (t) => { const d = new Date(t); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() - 1); return monthKey(d.getTime()); };
const fileOf = (m, A) => `${A.tdir}/faerslur-${m}.json`;
const emptyMonth = () => ({ v: 1, entries: {} });

function cleanLoc(l) {
  if (!l || typeof l !== "object") return null;
  const lat = +l.lat, lng = +l.lng, acc = +l.acc;
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return null;
  return { lat: Math.round(lat * 1e6) / 1e6, lng: Math.round(lng * 1e6) / 1e6, acc: isFinite(acc) ? Math.round(acc) : null };
}
function dist(a, b) {
  const R = 6371000, r = Math.PI / 180;
  const dLat = (b.lat - a.lat) * r, dLng = (b.lng - a.lng) * r;
  const h = Math.sin(dLat / 2) ** 2 + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.sin(dLng / 2) ** 2;
  return Math.round(2 * R * Math.asin(Math.sqrt(h)));
}
const worked = (e, now) => {
  const end = e.end || now;
  let br = 0;
  for (const b of e.breaks || []) br += (b.e || end) - b.s;
  return Math.max(0, end - e.start - br);
};

async function loadSettings(A) {
  const s = await readJson(`${A.tdir}/stillingar.json`);
  return (s && s.d) || {};
}
async function projectList(st, A) {
  let r = await g(itemPath(A.dir) + ":/children?$select=id,name,folder&$top=500");
  if (r.status === 404) r = await g(itemPath("") + ":/children?$select=id,name,folder&$top=500");
  if (!r.ok) throw await gErr(r, "Graph verkefni");
  const j = await r.json();
  const P = (st && st.projects) || {};
  const out = (j.value || [])
    .filter((i) => i.folder && i.name !== DATA && !AREA_DIRS.includes(i.name) && !(P[i.id] && P[i.id].hidden))
    .map((i) => { const p = P[i.id] || {}; return { id: i.id, name: i.name, lat: p.lat ?? null, lng: p.lng ?? null, radius: p.radius || 200 }; })
    .sort((a, b) => a.name.localeCompare(b.name, "is"));
  out.push({ id: "annad", name: "Annað", lat: null, lng: null, radius: 0 });
  return out;
}
async function monthEntries(m, A) {
  const f = await readJson(fileOf(m, A));
  return (f && f.d && f.d.entries) || {};
}
function pubEntry(e, now) {
  return {
    id: e.id, pid: e.pid, pname: e.pname, start: e.start, end: e.end || null,
    breaks: e.breaks || [], onBreak: !!(e.breaks || []).find((b) => !b.e),
    startDist: e.startDist ?? null, endDist: e.endDist ?? null, startLoc: !!e.startLoc, endLoc: !!e.endLoc,
    radius: e.radius || null, note: e.note || "", status: e.status, workedMs: worked(e, now), task: e.task || "", endManual: !!e.endManual,
  };
}

module.exports = async function (context, req) {
  try {
    const token = String((req.params && req.params.token) || "");
    const action = String((req.params && req.params.action) || "");
    if (!TOKEN_RE.test(token)) { context.res = json(404, { error: "Tengill fannst ekki" }); return; }
    let A = null, st = {}, wid = null;
    for (const a of AREAS) {
      const s = await loadSettings(a);
      const k = Object.keys(s.workers || {}).find((x) => s.workers[x] && s.workers[x].token === token && !s.workers[x].deleted);
      if (k) { A = a; st = s; wid = k; break; }
    }
    const w = wid && st.workers[wid];
    if (!w) { context.res = json(404, { error: "Tengill fannst ekki" }); return; }
    if (w.active === false) { context.res = json(410, { error: "Aðgangurinn er óvirkur – hafðu samband við verkstjóra" }); return; }

    const now = Date.now();
    const cm = monthKey(now), pm = prevMonth(now);
    const findOpen = async () => {
      for (const m of [cm, pm]) {
        const E = await monthEntries(m, A);
        const o = Object.values(E).find((e) => e && e.wid === wid && !e.end && !e.deleted);
        if (o) return { e: o, m };
      }
      return null;
    };

    if (req.method === "GET") {
      const [projects, Ec, Ep] = await Promise.all([projectList(st, A), monthEntries(cm, A), monthEntries(pm, A)]);
      const mine = [...Object.values(Ep), ...Object.values(Ec)].filter((e) => e && e.wid === wid && !e.deleted).sort((a, b) => b.start - a.start);
      const open = mine.find((e) => !e.end) || null;
      const d = new Date(now); const wd = (d.getUTCDay() + 6) % 7; d.setUTCHours(0, 0, 0, 0); const weekStart = d.getTime() - wd * 864e5;
      const weekMs = mine.filter((e) => e.start >= weekStart).reduce((s, e) => s + worked(e, now), 0);
      context.res = json(200, {
        worker: { name: w.name, company: w.company || "", gps: needGps(st, w), area: A.key },
        projects, tasks: tasksOf(st), open: open ? pubEntry(open, now) : null,
        recent: mine.filter((e) => e.end).slice(0, 12).map((e) => pubEntry(e, now)),
        weekMs, now,
      });
      return;
    }
    if (req.method !== "POST") { context.res = json(405, { error: "Óleyfileg aðgerð" }); return; }
    const b = req.body && typeof req.body === "object" ? req.body : {};
    const loc = cleanLoc(b.loc);
    const note = clean(b.note, 500);
    const GPS_MSG = "Staðsetning er skilyrði fyrir stimplun hjá þér. Leyfðu staðsetningu fyrir þessa síðu í símanum og reyndu aftur.";

    if (action === "inn") {
      if (!loc && needGps(st, w)) throw new UErr(400, GPS_MSG);
      if (await findOpen()) throw new UErr(409, "Þú ert þegar skráð(ur) inn – hættu fyrst á fyrra verkefni");
      const projects = await projectList(st, A);
      const p = projects.find((x) => x.id === String(b.pid || ""));
      if (!p) throw new UErr(400, "Veldu verkefni");
      let task = clean(b.task, 40);
      if (task && !tasksOf(st).includes(task)) task = "";
      const e = {
        id: uid(), wid, wname: w.name, wco: w.company || "", pid: p.id, pname: p.name,
        start: now, startLoc: loc, startDist: loc && p.lat != null ? dist(loc, p) : null, radius: p.lat != null ? p.radius : null,
        end: null, endLoc: null, endDist: null, breaks: [], note, task, status: "opin", createdAt: now, updatedAt: now, src: "starfsmadur",
      };
      await updateJson(fileOf(cm, A), (d) => { d.entries = d.entries || {}; d.entries[e.id] = e; return d; }, emptyMonth);
      context.res = json(200, { ok: true, open: pubEntry(e, now) });
      return;
    }
    if (action === "hle" || action === "ut") {
      const o = await findOpen();
      if (!o) throw new UErr(409, "Engin opin skráning – byrjaðu fyrst");
      let out = null;
      await updateJson(fileOf(o.m, A), (d) => {
        const e = d.entries && d.entries[o.e.id];
        if (!e || e.end) throw new UErr(409, "Skráningin er þegar lokuð");
        e.breaks = e.breaks || [];
        const ob = e.breaks.find((x) => !x.e);
        if (action === "hle") {
          if (ob) ob.e = now; else e.breaks.push({ s: now, e: null });
        } else {
          let endAt = now, manual = false;
          const want = +b.endAt;
          if (want && isFinite(want)) {
            if (want <= e.start + 60000 || want > now) throw new UErr(400, "Lokatíminn verður að vera eftir að þú byrjaðir og ekki seinna en núna");
            endAt = Math.round(want); manual = true;
          }
          if (!manual && !loc && needGps(st, w)) throw new UErr(400, GPS_MSG);
          e.breaks = e.breaks.filter((x) => x.s < endAt).map((x) => (!x.e || x.e > endAt ? { ...x, e: endAt } : x));
          e.end = endAt; e.endLoc = manual ? null : loc; if (manual) e.endManual = true;
          const P = (st.projects || {})[e.pid];
          e.endDist = e.endLoc && P && P.lat != null ? dist(e.endLoc, P) : null;
          if (note) e.note = e.note ? e.note + "\n" + note : note;
          e.status = "lokid";
        }
        e.updatedAt = now;
        out = e;
        return d;
      }, emptyMonth);
      context.res = json(200, { ok: true, entry: pubEntry(out, now) });
      return;
    }
    context.res = json(404, { error: "Óþekkt aðgerð" });
  } catch (e) {
    if (e instanceof UErr) { context.res = json(e.s, { error: e.message }); return; }
    context.log.error && context.log.error(e);
    context.res = json(500, { error: "Villa kom upp. Reyndu aftur síðar.", kodi: String((e && e.message) || e).slice(0, 120) });
  }
};
