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
// Staðsetning: verkstjórar hafa val sjálfgefið (nema stillt sé sérstaklega á „krafist“)
// Skráning eftir á: leyfð fyrir alla (st.eftiraAll) eða einstaka (w.eftira = "ja" | "nei")
const canBack = (st, w) => w.eftira === "ja" || (!!(st && st.eftiraAll) && w.eftira !== "nei");
const backDays = (st) => Math.max(1, Math.min(62, +(st && st.eftiraDays) || 7));
const needGps = (st, w) => w.gps === "krafist" || (!!(st && st.gpsAll) && w.gps !== "valfrjalst" && !(!w.gps && w.kind === "verkstjori"));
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
    .filter((i) => i.folder && i.name !== DATA && !i.name.startsWith("_") && !AREA_DIRS.includes(i.name) && !(P[i.id] && P[i.id].hidden))
    .map((i) => { const p = P[i.id] || {}; return { id: i.id, name: i.name, lat: p.lat ?? null, lng: p.lng ?? null, radius: p.radius || 200 }; })
    .sort((a, b) => a.name.localeCompare(b.name, "is"));
  // tímaverkefni: stofnuð í tímaskráningunni, óháð möppum í SharePoint
  const TP = (st && st.tproj) || {};
  for (const [id, t] of Object.entries(TP).sort((x, y) => String(x[1] && x[1].name).localeCompare(String(y[1] && y[1].name), "is"))) {
    if (!t || t.deleted || t.hidden || !t.name) continue;
    const p = P[id] || {};
    out.push({ id, name: String(t.name), lat: p.lat ?? null, lng: p.lng ?? null, radius: p.radius || 200 });
  }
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
    radius: e.radius || null, note: e.note || "", status: e.status, rejectReason: e.rejectReason || "", workedMs: worked(e, now), task: e.task || "", endManual: !!e.endManual, src: e.src || "",
  };
}

// ---------------- Verkaðgangur: teikningar, punktar, skjöl, tímalína ----------------
const VERK_ACTIONS = ["verk", "teikning", "skra", "punktur", "mynd", "upp", "nymal", "gat", "gatsign", "fundur", "fverk"];
// Fagmöppur: efsta mappa í verki ákvarðar fag skráar (t.d. Verk/Lagnir/L-101.pdf)
const FAGS = ["Arkitekt", "Burðarþol", "Lagnir", "Rafmagn", "Loftræsing", "Landslag"];
const lcs = (x) => String(x || "").trim().toLowerCase();
const FAG_LC = new Set(FAGS.map(lcs));
const fagList = (a) => (Array.isArray(a && a.fag) ? a.fag.map(String).filter(Boolean) : []);
// Má notandinn sjá skrá í þessari efstu möppu? Fagmöppur sjást aðeins þeim sem hafa það fag; aðrar möppur sjá allir.
function fagOk(a, top) {
  const L = fagList(a); if (!L.length) return true;
  const t = lcs(top); if (!t || !FAG_LC.has(t)) return true;
  return L.map(lcs).includes(t);
}
// Mál = fyrirspurnir (rfi) og ágallar (agalli) sem eru punktar á teikningum.
// Ágalla sér: sá sem hann er úthlutaður á, þeir sem hafa fag hans, og þeir sem hafa engin fög (verkstjórar, eigin starfsmenn).
function malVisible(p, a, w) {
  if (!p || p.kind !== "agalli") return true;
  if (p.wid && p.wid === w.id) return true;
  const L = fagList(a); if (!L.length) return true;
  return !!p.fag && L.map(lcs).includes(lcs(p.fag));
}
const isLead = (w) => w.kind === "verkstjori";
function gatSum(l) {
  const items = (l.items || []).filter((i) => i && !i.deleted), r = l.res || {};
  return { id: l.id, name: l.name || "", fag: l.fag || "", total: items.length, done: items.filter((i) => r[i.id] && r[i.id].s).length, nok: items.filter((i) => r[i.id] && r[i.id].s === "nok").length, signed: l.signed || null, at: l.createdAt || 0 };
}
const REV = (i) => (i < 26 ? String.fromCharCode(65 + i) : "R" + (i + 1));
const HIDE_DIRS = ["Myndir punkta", "Dagbók myndir", "Myndir"];
const PHOTO_DIR = "Myndir punkta";
const isDraw = (n) => /\.(png|jpe?g|webp|gif|pdf)$/i.test(n || "");
const accOf = (w) => (w.access && typeof w.access === "object" ? w.access : {});
const STAGES = { maeling: "Mæling", tilbod: "Tilboð sent", framleidsla: "Í framleiðslu", uppsetning: "Uppsetning", lokid: "Lokið", hafnad: "Hafnað" };
// Verktakar: sitt eigið stöðukerfi (Á lager / Á verkstað / Í vinnslu í stað Uppsetningar)
const STAGES_V = { ...STAGES, lager: "Á lager", verkstad: "Á verkstað", uppsetning: "Í vinnslu" };
const stagesOf = (A) => (A && A.key === "verktakar" ? STAGES_V : STAGES);
async function accessList(w, A, projects) {
  const acc = accOf(w), ids = Object.keys(acc);
  if (!ids.length) return [];
  const names = new Map((projects || []).map((p) => [p.id, p.name]));
  let tl = null; try { tl = await readJson(`${DATA}/timalina/allt.json`); } catch (e) {}
  const stages = (tl && tl.d && tl.d.stages) || {};
  const out = [];
  for (const id of ids) {
    let name = names.get(id);
    if (!name) { const r = await g(`${drive()}/items/${encodeURIComponent(id)}?$select=id,name`); if (!r.ok) continue; name = (await r.json()).name; }
    const SG = stagesOf(A), s = stages[id] && SG[stages[id].s] ? SG[stages[id].s] : "";
    out.push({ id, name, stage: s, edit: !!acc[id].edit, docs: !!acc[id].docs, tl: !!acc[id].tl || !!acc[id].tlo, tlo: !!acc[id].tlo, up: !!acc[id].up, fag: fagList(acc[id]) });
  }
  return out.sort((a, b) => a.name.localeCompare(b.name, "is"));
}
async function inProject(item, pid) {
  let p = item.parentReference && item.parentReference.id;
  for (let i = 0; i < 8 && p; i++) {
    if (p === pid) return true;
    const r = await g(`${drive()}/items/${encodeURIComponent(p)}?$select=id,parentReference`);
    if (!r.ok) return false;
    const j = await r.json(); p = j.parentReference && j.parentReference.id;
  }
  return false;
}
// Skilar nafni efstu möppu skráar innan verksins ("" ef hún er beint í verkinu), eða null ef skráin er utan verksins.
async function relTop(item, pid) {
  let p = item.parentReference && item.parentReference.id, last = "";
  for (let i = 0; i < 8 && p; i++) {
    if (p === pid) return last;
    const r = await g(`${drive()}/items/${encodeURIComponent(p)}?$select=id,name,parentReference`);
    if (!r.ok) return null;
    const j = await r.json(); last = j.name; p = j.parentReference && j.parentReference.id;
  }
  return null;
}
async function listTree(id, depth, out, rel) {
  const r = await g(`${drive()}/items/${encodeURIComponent(id)}/children?$select=id,name,file,folder,size,lastModifiedDateTime&$top=500`);
  if (!r.ok) return;
  const j = await r.json();
  for (const i of j.value || []) {
    if (i.folder) { if (HIDE_DIRS.includes(i.name) || i.name.startsWith(".") || depth >= 3) continue; await listTree(i.id, depth + 1, out, rel ? rel + " / " + i.name : i.name); }
    else if (i.file) out.push({ id: i.id, name: i.name, size: i.size || 0, mime: i.file.mimeType || "", folder: rel || "", mod: i.lastModifiedDateTime });
  }
}
// Hönnuður hleður upp teikningu. Sama heiti í sömu fagmöppu = ný útgáfa (SharePoint geymir eldri útgáfur).
async function upload(context, b, a, pid, who, now, getFile) {
  if (!a.up) throw new UErr(403, "Þú hefur ekki heimild til að hlaða upp skjölum í þetta verk");
  const m = String(b.data || "").match(/^data:([\w.+-]+\/[\w.+-]+)?;base64,(.+)$/);
  if (!m) throw new UErr(400, "Skrá vantar");
  const buf = Buffer.from(m[2], "base64");
  if (buf.length > 40 * 1024 * 1024) throw new UErr(413, "Skráin er of stór (hámark 40 MB)");
  const mime = m[1] || "application/octet-stream", note = clean(b.note, 300);
  let target = null;
  if (b.replace) {
    target = await getFile(String(b.replace));
  } else {
    const name = clean(b.name, 180).replace(/["*:<>?/\\|]/g, "-").replace(/^\.+/, "");
    if (!name || !/\.[a-z0-9]{2,5}$/i.test(name)) throw new UErr(400, "Skráarheiti vantar");
    const fag = clean(b.fag, 60);
    const allowed = fagList(a).length ? fagList(a) : FAGS;
    const folder = fag ? allowed.find((x) => lcs(x) === lcs(fag)) : "";
    if (fag && !folder) throw new UErr(403, "Þú mátt ekki hlaða upp í þessa möppu");
    if (!fag && fagList(a).length) throw new UErr(400, "Veldu fagmöppu");
    let dirId = pid;
    if (folder) {
      const dr = await g(`${drive()}/items/${encodeURIComponent(pid)}:/${encodeURIComponent(folder)}?$select=id,folder`);
      if (dr.ok) dirId = (await dr.json()).id;
      else {
        const c = await g(`${drive()}/items/${encodeURIComponent(pid)}/children`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name: folder, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }) });
        if (c.ok) dirId = (await c.json()).id;
        else { const d2 = await g(`${drive()}/items/${encodeURIComponent(pid)}:/${encodeURIComponent(folder)}?$select=id`); if (!d2.ok) throw await gErr(c, "Graph mappa"); dirId = (await d2.json()).id; }
      }
    }
    const ex = await g(`${drive()}/items/${encodeURIComponent(dirId)}:/${encodeURIComponent(name)}?$select=id,name,file,lastModifiedDateTime,parentReference`);
    if (ex.ok) { const j = await ex.json(); if (j.file) target = await getFile(j.id); }
    if (!target) {
      const up = await g(`${drive()}/items/${encodeURIComponent(dirId)}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=fail`, { method: "PUT", headers: { "Content-Type": mime }, body: buf });
      if (!up.ok) throw await gErr(up, "Graph upphal");
      const it = await up.json();
      await revLog(it, null, who, note || "Fyrsta útgáfa", now, buf.length);
      context.res = json(200, { ok: true, id: it.id, name: it.name, rev: "A", ny: true }); return;
    }
  }
  const prevMod = target.lastModifiedDateTime ? Date.parse(target.lastModifiedDateTime) : 0;
  const up = await g(`${drive()}/items/${encodeURIComponent(target.id)}/content`, { method: "PUT", headers: { "Content-Type": mime }, body: buf });
  if (!up.ok) throw await gErr(up, "Graph upphal");
  const it = await up.json();
  const v = await revLog(it, prevMod, who, note, now, buf.length);
  context.res = json(200, { ok: true, id: it.id, name: it.name, rev: v, ny: false });
}
// Skráir útgáfu í punktaskrá teikningarinnar og biður um yfirferð punkta.
async function revLog(it, prevMod, who, note, now, size) {
  const rel = `${DATA}/${it.id}.json`;
  const path = ((it.parentReference && it.parentReference.path) || "").replace(/^.*?root:/, "");
  let v = "A";
  const fn = (d) => {
    d.rev = d.rev && Array.isArray(d.rev.log) ? d.rev : { log: [] };
    if (prevMod != null && !d.rev.log.length) d.rev.log.push({ v: "A", at: prevMod || now, by: "", note: "Upphafleg útgáfa" });
    v = REV(d.rev.log.length);
    d.rev.log.push({ v, at: now, by: who, note: note || "", size });
    if (prevMod != null && Object.values(d.pins || {}).some((p) => p && !p.deleted)) d.revCheck = { v, at: now, by: who };
    d.updatedAt = now;
    return d;
  };
  const init = () => ({ v: 1, fileId: it.id, name: it.name, path: (path ? decodeURIComponent(path) : "") + "/" + it.name, folderId: it.parentReference && it.parentReference.id, pins: {}, notes: {} });
  await updateJson(rel, fn, init);
  return v;
}
const livePins = (d) => Object.entries((d && d.pins) || {}).filter(([, p]) => p && !p.deleted);
async function verk(context, req, action, q, A, st, w, now) {
  const acc = accOf(w), b = req.body && typeof req.body === "object" ? req.body : {};
  const pid = String(q.pid || b.pid || "");
  const a = acc[pid];
  if (!a) throw new UErr(403, "Þú hefur ekki aðgang að þessu verki");
  // „Aðeins tímalína“: engar teikningar, punktar eða skjöl
  if (a.tlo && action !== "verk") throw new UErr(403, "Þú hefur aðeins aðgang að tímalínu þessa verks");
  const pr = await g(`${drive()}/items/${encodeURIComponent(pid)}?$select=id,name,folder,parentReference`);
  if (!pr.ok) throw new UErr(404, "Verkið fannst ekki");
  const proj = await pr.json();
  const who = w.name + (w.company ? " (" + w.company + ")" : "");
  const getFile = async (id) => {
    const r = await g(`${drive()}/items/${encodeURIComponent(id)}?$select=id,name,file,size,parentReference,lastModifiedDateTime`);
    if (!r.ok) throw new UErr(404, "Skráin fannst ekki");
    const f = await r.json();
    const top = f.file ? await relTop(f, pid) : null;
    if (!f.file || top === null || !fagOk(a, top)) throw new UErr(403, "Þú hefur ekki aðgang að þessari skrá");
    f.top = top;
    return f;
  };
  if (action === "verk" && req.method === "GET") {
    const all = [], mal = []; if (!a.tlo) await listTree(pid, 0, all, "");
    const files = all.filter((x) => fagOk(a, x.folder.split(" / ")[0]));
    const drawings = [];
    for (const f of files.filter((x) => isDraw(x.name))) {
      let pins = 0, open = 0, rev = null;
      try {
        const sc = await readJson(`${DATA}/${f.id}.json`);
        for (const [pidk, p] of livePins(sc && sc.d)) {
          if (!malVisible(p, a, w)) continue;
          pins++; if (p.status !== "lokid") open++;
          if (p.kind === "rfi" || p.kind === "agalli") mal.push({ fid: f.id, fname: f.name, pin: pidk, n: p.n, page: p.page || 1, kind: p.kind, title: p.title || "", status: p.status || "opid", due: p.due || "", fag: p.fag || "", mine: p.wid === w.id || p.byWid === w.id, wname: p.wname || "", at: p.createdAt || 0, upd: p.updatedAt || 0 });
        }
        const lg = sc && sc.d && sc.d.rev && Array.isArray(sc.d.rev.log) ? sc.d.rev.log : [];
        if (lg.length) { const l = lg[lg.length - 1]; rev = { v: l.v, at: l.at, by: l.by || "", note: l.note || "", n: lg.length }; }
      } catch (e) {}
      const top = f.folder.split(" / ")[0];
      drawings.push({ ...f, pins, open, rev, fag: FAG_LC.has(lcs(top)) ? top : "" });
    }
    const fl = fagList(a);
    const res = { project: { id: proj.id, name: proj.name }, perm: { edit: !a.tlo && !!a.edit, docs: !a.tlo && !!a.docs, tl: !!a.tl || !!a.tlo, tlo: !!a.tlo, up: !a.tlo && !!a.up, fag: fl }, upFolders: a.up ? (fl.length ? fl : FAGS) : [], drawings: drawings.sort((x, y) => (x.folder + x.name).localeCompare(y.folder + y.name, "is")) };
    {
      let gq = null; try { gq = await readJson(`${DATA}/gaedi/${pid}.json`); } catch (e) {}
      const gd = (gq && gq.d) || {};
      res.gat = a.tlo ? [] : Object.values(gd.lists || {}).filter((l) => l && !l.deleted && fagOk(a, l.fag)).map((l) => gatSum(l)).sort((x, y) => (!!x.signed - !!y.signed) || (y.at - x.at));
      const ms = Object.values(gd.meetings || {}).filter((m) => m && !m.deleted);
      res.fverk = [];
      for (const m of ms) for (const x of m.actions || []) if (x && !x.deleted && x.wid === w.id) res.fverk.push({ mid: m.id, aid: x.id, text: x.text || "", due: x.due || "", done: !!x.done, mtitle: m.title || "", mdate: m.date || "" });
      if (a.tl && !a.tlo) res.fundir = ms.map((m) => ({ id: m.id, date: m.date || "", title: m.title || "", open: (m.actions || []).filter((x) => x && !x.deleted && !x.done).length })).sort((x, y) => String(y.date).localeCompare(String(x.date)));
    }
    res.mal = mal.sort((x, y) => (x.status === "lokid") - (y.status === "lokid") || (y.upd - x.upd));
    res.me = { id: w.id, kind: w.kind || "", lead: isLead(w) };
    if (isLead(w)) res.team = Object.entries(st.workers || {}).filter(([id, x]) => x && !x.deleted && x.active !== false && accOf(x)[pid]).map(([id, x]) => ({ id, name: x.name, company: x.company || "", kind: x.kind || "", fag: fagList(accOf(x)[pid]) }));
    if (a.docs && !a.tlo) res.docs = files.filter((x) => !isDraw(x.name) && !/\.json$/i.test(x.name)).sort((x, y) => (x.folder + x.name).localeCompare(y.folder + y.name, "is"));
    let tl = null; try { tl = await readJson(`${DATA}/timalina/allt.json`); } catch (e) {}
    const sg = tl && tl.d && tl.d.stages && tl.d.stages[pid];
    res.stage = sg && stagesOf(A)[sg.s] ? stagesOf(A)[sg.s] : "";
    if (a.tl || a.tlo) {
      res.timeline = Object.values((tl && tl.d && tl.d.items) || {}).filter((x) => x && x.pid === pid && !x.deleted && x.date)
        .map((x) => ({ type: x.type, date: x.date, label: x.label || "", note: x.note || "", qty: x.qty || "", done: !!x.done })).sort((x, y) => x.date.localeCompare(y.date));
      let db = null; try { db = await readJson(`${DATA}/dagbok/${pid}.json`); } catch (e) {}
      res.dagbok = Object.values((db && db.d && db.d.entries) || {}).filter((x) => x && !x.deleted)
        .map((x) => ({ date: x.date, text: x.text || "", by: x.by || "", weather: x.weather || null, onsite: x.onsite || [], photos: (x.photos || []).map((p) => ({ id: p.id, name: p.name })) }))
        .sort((x, y) => String(y.date).localeCompare(String(x.date))).slice(0, 60);
    }
    context.res = json(200, res); return;
  }
  if ((action === "gat" || action === "fundur") && req.method === "GET") {
    const gq = await readJson(`${DATA}/gaedi/${pid}.json`); const gd = (gq && gq.d) || {};
    if (action === "gat") {
      const l = (gd.lists || {})[String(q.id || "")];
      if (!l || l.deleted || !fagOk(a, l.fag)) throw new UErr(404, "Gátlistinn fannst ekki");
      context.res = json(200, { list: { id: l.id, name: l.name || "", fag: l.fag || "", items: (l.items || []).filter((i) => i && !i.deleted).map((i) => ({ id: i.id, text: i.text || "", sec: i.sec || "" })), res: l.res || {}, signed: l.signed || null }, edit: !!a.edit }); return;
    }
    const m = (gd.meetings || {})[String(q.id || "")];
    if (!m || m.deleted || !(a.tl || (m.actions || []).some((x) => x && x.wid === w.id))) throw new UErr(404, "Fundurinn fannst ekki");
    context.res = json(200, { meeting: { id: m.id, date: m.date || "", title: m.title || "", place: m.place || "", attendees: m.attendees || "", notes: a.tl ? m.notes || "" : "", decisions: a.tl ? m.decisions || "" : "", actions: (m.actions || []).filter((x) => x && !x.deleted && (a.tl || x.wid === w.id)).map((x) => ({ id: x.id, text: x.text || "", who: x.wname || x.who || "", due: x.due || "", done: !!x.done, mine: x.wid === w.id })) } }); return;
  }
  if (action === "teikning" && req.method === "GET") {
    const f = await getFile(String(q.id || ""));
    if (!isDraw(f.name)) throw new UErr(400, "Ekki teikning");
    const sc = await readJson(`${DATA}/${f.id}.json`);
    const d = (sc && sc.d) || {};
    const notes = {};
    for (const [, n] of Object.entries(d.notes || {})) if (n && !n.deleted && n.pinId) (notes[n.pinId] = notes[n.pinId] || []).push({ text: n.text || "", by: n.by || "", at: n.createdAt || 0, ans: !!n.ans });
    const pins = livePins(d).filter(([, p]) => malVisible(p, a, w)).map(([id, p]) => ({ id, n: p.n, kind: p.kind || "", fag: p.fag || "", wid: p.wid || "", wname: p.wname || "", by: p.createdBy || "", at: p.createdAt || 0, mine: p.wid === w.id || p.byWid === w.id, x: p.x, y: p.y, page: p.page || 1, title: p.title || "", desc: p.desc || "", status: p.status || "opid", due: p.due || "",
      wKind: p.wKind || "", wSash: p.wSash || "", malB: p.malB || "", malH: p.malH || "", wOrdB: p.wOrdB || "", wOrdH: p.wOrdH || "", wGroup: p.wGroup || "", wDone: !!p.wDone,
      photos: (p.photos || []).map((x) => ({ id: x.id, name: x.name || "" })), notes: (notes[id] || []).sort((x, y) => x.at - y.at) })).sort((x, y) => x.n - y.n);
    context.res = json(200, { id: f.id, name: f.name, mime: f.file.mimeType || "", pdf: /\.pdf$/i.test(f.name), pins, edit: !!a.edit, top: f.top || "", me: { id: w.id, kind: w.kind || "", lead: isLead(w) } }); return;
  }
  if (action === "skra" && req.method === "GET") {
    const f = await getFile(String(q.id || ""));
    const thumb = q.thumb === "1" && /^image\//.test(f.file.mimeType || "");
    const r = await g(`${drive()}/items/${encodeURIComponent(f.id)}` + (thumb ? "/thumbnails/0/medium/content" : "/content"));
    if (!r.ok) throw new UErr(502, "Gat ekki sótt skrána");
    const buf = Buffer.from(await r.arrayBuffer());
    context.res = { status: 200, isRaw: true, body: buf, headers: { "Content-Type": thumb ? "image/jpeg" : f.file.mimeType || "application/octet-stream",
      "Content-Disposition": (q.dl === "1" ? "attachment" : "inline") + "; filename*=UTF-8''" + encodeURIComponent(f.name), "Cache-Control": "private, max-age=600" } };
    return;
  }
  if (req.method !== "POST") throw new UErr(405, "Óleyfileg aðgerð");
  if (action === "upp") { await upload(context, b, a, pid, who, now, getFile); return; }
  if (action === "gat" || action === "gatsign") {
    if (!a.edit) throw new UErr(403, "Þú hefur aðeins skoðunaraðgang að þessu verki");
    const lid = String(b.id || ""), item = String(b.item || ""), sv = ["ok", "nok", "na", ""].includes(b.s) ? b.s : null, note = clean(b.note, 600);
    let out = null;
    await updateJson(`${DATA}/gaedi/${pid}.json`, (d) => {
      const l = d.lists && d.lists[lid];
      if (!l || l.deleted || !fagOk(a, l.fag)) throw new UErr(404, "Gátlistinn fannst ekki");
      if (action === "gatsign") {
        if (b.undo) { if (!isLead(w)) throw new UErr(403, "Aðeins verkstjóri getur afturkallað undirritun"); l.signed = null; }
        else l.signed = { by: who, at: now };
      } else {
        if (l.signed) throw new UErr(409, "Gátlistinn hefur verið undirritaður");
        if (!(l.items || []).some((i) => i && i.id === item && !i.deleted) || sv === null) throw new UErr(400, "Ógildur liður");
        l.res = l.res || {};
        if (!sv && !note) delete l.res[item]; else l.res[item] = { s: sv, note, by: who, at: now };
      }
      l.updatedAt = now; out = gatSum(l);
      return d;
    }, () => { throw new UErr(404, "Gátlistinn fannst ekki"); });
    context.res = json(200, { ok: true, sum: out }); return;
  }
  if (action === "fverk") {
    const mid = String(b.mid || ""), aid = String(b.aid || "");
    await updateJson(`${DATA}/gaedi/${pid}.json`, (d) => {
      const m = d.meetings && d.meetings[mid]; const x = m && !m.deleted && (m.actions || []).find((y) => y && y.id === aid && !y.deleted);
      if (!x) throw new UErr(404, "Verkefnið fannst ekki");
      if (x.wid !== w.id && !isLead(w)) throw new UErr(403, "Þetta verkefni er á öðrum");
      x.done = !!b.done; x.doneBy = x.done ? who : ""; x.doneAt = x.done ? now : 0; m.updatedAt = now;
      return d;
    }, () => { throw new UErr(404, "Fundurinn fannst ekki"); });
    context.res = json(200, { ok: true }); return;
  }
  if (action === "nymal") {
    if (!a.edit) throw new UErr(403, "Þú hefur aðeins skoðunaraðgang að þessu verki");
    const kind = b.kind === "agalli" ? "agalli" : "rfi";
    if (kind === "agalli" && !isLead(w)) throw new UErr(403, "Aðeins verkstjóri skráir ágalla");
    const f = await getFile(String(b.fid || ""));
    const x = +b.x, y = +b.y, page = Math.max(1, Math.min(999, +b.page || 1));
    if (!(x >= 0 && x <= 1 && y >= 0 && y <= 1)) throw new UErr(400, "Staðsetning vantar");
    const title = clean(b.title, 140); if (!title) throw new UErr(400, kind === "rfi" ? "Skrifaðu spurninguna" : "Lýstu ágallanum");
    const fag = clean(b.fag, 60), due = /^\d{4}-\d{2}-\d{2}$/.test(b.due || "") ? b.due : "";
    let wid2 = "", wname = "";
    if (kind === "agalli" && b.wid) { const t = st.workers && st.workers[String(b.wid)]; if (t && accOf(t)[pid]) { wid2 = String(b.wid); wname = t.name + (t.company ? " (" + t.company + ")" : ""); } }
    const id = uid(); let n = 1;
    await updateJson(`${DATA}/${f.id}.json`, (d) => {
      d.pins = d.pins || {};
      n = 1 + Math.max(0, ...Object.values(d.pins).filter((p) => p && !p.deleted && (p.page || 1) === page).map((p) => +p.n || 0));
      d.pins[id] = { n, x, y, page, title, desc: clean(b.desc, 2000), status: "opid", due, kind, fag, wid: wid2, wname, byWid: w.id, photos: [], createdAt: now, createdBy: who, updatedAt: now, updatedBy: who };
      if (!d.path) { const pth = ((f.parentReference && f.parentReference.path) || "").replace(/^.*?root:/, ""); d.path = decodeURIComponent(pth) + "/" + f.name; d.name = f.name; d.fileId = f.id; }
      return d;
    }, () => ({ v: 1, fileId: f.id, name: f.name, pins: {}, notes: {} }));
    context.res = json(200, { ok: true, pin: id, n }); return;
  }
  if (!a.edit) throw new UErr(403, "Þú hefur aðeins skoðunaraðgang að þessu verki");
  const fid = String(b.fid || ""), pin = String(b.pin || "");
  const f = await getFile(fid);
  if (action === "punktur") {
    const status = ["opid", "vinnsla", "lokid"].includes(b.status) ? b.status : "";
    const note = clean(b.note, 1000);
    if (!status && !note) throw new UErr(400, "Ekkert til að vista");
    let out = null;
    await updateJson(`${DATA}/${f.id}.json`, (d) => {
      const p = d.pins && d.pins[pin];
      if (!p || p.deleted || !malVisible(p, a, w)) throw new UErr(404, "Punkturinn fannst ekki");
      if (status === "lokid" && p.kind === "agalli" && !isLead(w)) throw new UErr(403, "Verkstjóri samþykkir lagfæringu – merktu „Lagað“");
      if (status === "lokid" && p.kind === "rfi" && !(isLead(w) || w.kind === "honnudur" || p.byWid === w.id)) throw new UErr(403, "Aðeins sá sem spurði eða hönnuður getur lokað fyrirspurn");
      if (status && status !== p.status) { p.status = status; p.updatedAt = now; p.updatedBy = who; }
      if (note) {
        const ans = p.kind === "rfi" && w.kind === "honnudur";
        d.notes = d.notes || {}; d.notes[uid()] = { pinId: pin, text: note, by: who, createdAt: now, updatedAt: now, ans, byWid: w.id };
        if (ans && p.status === "opid" && !status) { p.status = "vinnsla"; p.updatedBy = who; }
        p.updatedAt = now;
      }
      out = { status: p.status };
      return d;
    }, () => { throw new UErr(404, "Teikningin fannst ekki"); });
    context.res = json(200, { ok: true, ...out }); return;
  }
  if (action === "mynd") {
    const m = String(b.data || "").match(/^data:image\/(jpeg|png);base64,(.+)$/);
    if (!m) throw new UErr(400, "Mynd vantar");
    const buf = Buffer.from(m[2], "base64");
    if (buf.length > 12 * 1024 * 1024) throw new UErr(413, "Myndin er of stór");
    let dir = null;
    const PD = A && A.key === "verktakar" ? "Myndir" : PHOTO_DIR; // Verktakar: myndir í „Myndir“ í rót verksins
    const dr = await g(`${drive()}/items/${encodeURIComponent(pid)}:/${encodeURIComponent(PD)}?$select=id`);
    if (dr.ok) dir = await dr.json();
    else {
      const c = await g(`${drive()}/items/${encodeURIComponent(pid)}/children`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name: PD, folder: {}, "@microsoft.graph.conflictBehavior": "replace" }) });
      if (!c.ok) throw await gErr(c, "Graph mappa");
      dir = await c.json();
    }
    const sc0 = await readJson(`${DATA}/${f.id}.json`);
    const p0 = sc0 && sc0.d && sc0.d.pins && sc0.d.pins[pin];
    if (!p0 || p0.deleted) throw new UErr(404, "Punkturinn fannst ekki");
    const base = f.name.replace(/\.[^.]+$/, "");
    const name = `${base} – punktur ${p0.n} – ${new Date(now).toISOString().slice(0, 16).replace("T", " ").replace(":", "")}.${m[1] === "png" ? "png" : "jpg"}`;
    const up = await g(`${drive()}/items/${dir.id}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=rename`, { method: "PUT", headers: { "Content-Type": "image/" + m[1] }, body: buf });
    if (!up.ok) throw await gErr(up, "Graph upphal");
    const it = await up.json();
    await updateJson(`${DATA}/${f.id}.json`, (d) => {
      const p = d.pins && d.pins[pin];
      if (!p || p.deleted) throw new UErr(404, "Punkturinn fannst ekki");
      p.photos = [...(p.photos || []), { id: it.id, name: it.name, by: who, at: now }];
      p.updatedAt = now;
      return d;
    }, () => { throw new UErr(404, "Teikningin fannst ekki"); });
    context.res = json(200, { ok: true, photo: { id: it.id, name: it.name } }); return;
  }
  throw new UErr(404, "Óþekkt aðgerð");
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
    const q = req.query || {};
    // Tímalína starfsmanns: allar dagsetningar í verkum sem hann hefur tímalínuaðgang að
    if (action === "tlall" && req.method === "GET") {
      const acc = accOf(w), ids = Object.keys(acc).filter((id) => acc[id] && (acc[id].tl || acc[id].tlo));
      const L = await accessList({ ...w, access: Object.fromEntries(ids.map((id) => [id, acc[id]])) }, A, null);
      const P = new Map(L.map((p) => [p.id, p]));
      let tl = null; try { tl = await readJson(`${DATA}/timalina/allt.json`); } catch (e) {}
      const items = Object.values((tl && tl.d && tl.d.items) || {}).filter((x) => x && !x.deleted && x.date && P.has(x.pid))
        .map((x) => ({ pid: x.pid, pname: P.get(x.pid).name, stage: P.get(x.pid).stage || "", type: x.type, date: x.date, label: x.label || "", note: x.note || "", qty: x.qty || "", done: !!x.done }))
        .sort((x, y) => x.date.localeCompare(y.date));
      context.res = json(200, { items, projects: L.map((p) => ({ id: p.id, name: p.name, stage: p.stage })) }); return;
    }
    if (VERK_ACTIONS.includes(action)) { await verk(context, req, action, q, A, st, { ...w, id: wid }, now); return; }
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
      const weekMs = mine.filter((e) => e.start >= weekStart && e.status !== "hafnad").reduce((s, e) => s + worked(e, now), 0);
      context.res = json(200, {
        worker: { name: w.name, company: w.company || "", gps: needGps(st, w), eftira: canBack(st, w), eftiraDays: backDays(st), area: A.key, kind: w.kind || "starfsmadur", clock: w.clock !== false },
        access: await accessList(w, A, projects),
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
    if (action === "eftira") {
      if (!canBack(st, w)) throw new UErr(403, "Skráning eftir á er ekki leyfð hjá þér – hafðu samband við verkstjóra");
      const dm = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(b.date || "")), tf = /^(\d{1,2}):(\d{2})$/.exec(String(b.from || "")), tt = /^(\d{1,2}):(\d{2})$/.exec(String(b.to || ""));
      if (!dm || !tf || !tt) throw new UErr(400, "Veldu dag, hvenær þú byrjaðir og hvenær þú hættir");
      const start = Date.UTC(+dm[1], +dm[2] - 1, +dm[3], +tf[1], +tf[2]);
      let end = Date.UTC(+dm[1], +dm[2] - 1, +dm[3], +tt[1], +tt[2]);
      if (end <= start) end += 864e5; // yfir miðnætti
      const d0 = new Date(now); d0.setUTCHours(0, 0, 0, 0);
      if (end > now + 5 * 60000) throw new UErr(400, "Ekki er hægt að skrá tíma fram í tímann");
      if (start < d0.getTime() - backDays(st) * 864e5) throw new UErr(400, `Aðeins er hægt að skrá allt að ${backDays(st)} daga aftur í tímann`);
      if (end - start > 16 * 36e5) throw new UErr(400, "Skráningin má ekki vera lengri en 16 klst");
      const brk = Math.max(0, Math.min(Math.round(+b.brk || 0), Math.floor((end - start) / 60000) - 1));
      const projects = await projectList(st, A);
      const p = projects.find((x) => x.id === String(b.pid || ""));
      if (!p) throw new UErr(400, "Veldu verkefni");
      let task = clean(b.task, 40);
      if (task && !tasksOf(st).includes(task)) task = "";
      const bs = brk ? Math.round(start + (end - start) / 2 - brk * 30000) : 0;
      const e = {
        id: uid(), wid, wname: w.name, wco: w.company || "", pid: p.id, pname: p.name, start, end,
        startLoc: null, endLoc: null, startDist: null, endDist: null, radius: p.lat != null ? p.radius : null,
        breaks: brk ? [{ s: bs, e: bs + brk * 60000 }] : [], note, task, status: "lokid", createdAt: now, updatedAt: now, src: "eftira",
      };
      await updateJson(fileOf(monthKey(start), A), (d) => {
        d.entries = d.entries || {};
        const clash = Object.values(d.entries).find((x) => x && x.wid === wid && !x.deleted && x.start < end && (x.end || now) > start);
        if (clash) throw new UErr(409, "Þú ert þegar með skráningu á þessum tíma");
        d.entries[e.id] = e; return d;
      }, emptyMonth);
      context.res = json(200, { ok: true, entry: pubEntry(e, now) });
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
