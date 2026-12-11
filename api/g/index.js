// Verkpunktar – deiling teikningar til viðskiptavinar (án innskráningar).
//   GET  /api/g/{token}       -> titill, stærð og punktar (gluggar) á teikningunni
//   GET  /api/g/{token}/img<k> -> mynd af teikningu nr. k (img = eldri, ein teikning)
//   POST /api/g/{token}       -> viðskiptavinur sendir merkta glugga
// Gögn eru í SharePoint (sama safn og appið): Verkpunktar/_gogn/...
// Stillingar (Azure Static Web App → Environment variables):
//   VP_TENANT_ID, VP_CLIENT_ID, VP_CLIENT_SECRET, VP_DRIVE_ID, (VP_ROOT=Verkpunktar)
//   valfrjálst: VP_WIX_CLIENT_ID, VP_WIX_FORM_ID – tilkynning í Wix-form „Gluggaval“
"use strict";

const GRAPH = "https://graph.microsoft.com/v1.0";
const ROOT = process.env.VP_ROOT || "Verkpunktar";
const DATA = "_gogn";
const SHARE_DIR = "deilingar";
const TOKEN_RE = /^[A-Za-z0-9]{20,40}$/;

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
const itemPath = (rel) => `${drive()}/root:/${enc(ROOT + "/" + rel)}`;

// Les JSON-skrá; skilar {d, eTag} eða null ef hún er ekki til.
async function readJson(rel) {
  const r = await g(itemPath(rel) + "?$select=id,eTag");
  if (r.status === 404) return null;
  if (!r.ok) {
    let c = ""; try { const e = await r.json(); c = (e.error && e.error.code) || ""; } catch (x) {}
    throw new Error("Graph " + r.status + (c ? " " + c : ""));
  }
  const it = await r.json();
  const c = await g(`${drive()}/items/${it.id}/content`);
  if (!c.ok) throw new Error("Graph content " + c.status);
  let d = {};
  try { d = await c.json(); } catch (e) {}
  return { d, eTag: it.eTag };
}
async function writeJson(rel, d, eTag) {
  const h = { "Content-Type": "application/json" };
  if (eTag) h["If-Match"] = eTag;
  return g(itemPath(rel) + ":/content", { method: "PUT", headers: h, body: JSON.stringify(d) });
}
// Uppfærir JSON-skrá með eTag-vörn (endurreynir ef appið vistaði á sama tíma).
async function updateJson(rel, fn) {
  for (let a = 0; a < 6; a++) {
    const cur = await readJson(rel);
    if (!cur) throw new Error("Skrá fannst ekki");
    const next = fn(cur.d);
    const r = await writeJson(rel, next, cur.eTag);
    if (r.ok) return next;
    if (r.status !== 412 && r.status !== 409) throw new Error("Vistun mistókst (" + r.status + ")");
    await new Promise((s) => setTimeout(s, 300 + Math.random() * 500));
  }
  throw new Error("Vistun mistókst – reyndu aftur");
}

const json = (status, body, extra = {}) => ({
  status,
  headers: { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store", ...extra },
  body: JSON.stringify(body),
});
const clean = (s, n) => String(s == null ? "" : s).replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, n);
const label = (p) => clean(p.title, 40) || String(p.n || "");

async function loadShare(token) {
  const sh = await readJson(`${DATA}/${SHARE_DIR}/${token}.json`);
  if (!sh || !sh.d || sh.d.token !== token) return null;
  return sh.d;
}
// Tengill getur náð yfir eina teikningu (eldri) eða margar (share.sheets).
const sheetsOf = (share) => (Array.isArray(share.sheets) && share.sheets.length)
  ? share.sheets
  : [{ fileId: share.fileId, page: share.page || 1, sheet: share.sheet || "", w: share.w, h: share.h, legacy: true }];
function pagePins(sc, share) {
  const pg = share.page || 1;
  return Object.entries((sc && sc.pins) || {})
    .filter(([, p]) => p && !p.deleted && (p.page || 1) === pg)
    .sort((a, b) => (a[1].n || 0) - (b[1].n || 0));
}

async function notifyWix(share, info, labels) {
  const cid = process.env.VP_WIX_CLIENT_ID, fid = process.env.VP_WIX_FORM_ID;
  if (!cid || !fid) return;
  try {
    const t = await fetch("https://www.wixapis.com/oauth2/token", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ clientId: cid, grantType: "anonymous" }) });
    if (!t.ok) return;
    const tok = (await t.json()).access_token;
    const s = {
      fornafn_h9kui0: info.nafn,
      netfang_1qm3ub: info.netfang,
      verk_tgvxq7: share.title || "Teikning",
      valdir_gluggar_gyazro: labels.length ? labels.join(", ") + `\n(${labels.length} gluggar)` : "Engir gluggar merktir",
    };
    if (info.fyrirtaeki) s.fyrirtaeki_g8fmon = info.fyrirtaeki;
    if (info.athugasemd) s.athugasemd_eb4mwk = info.athugasemd;
    await fetch("https://www.wixapis.com/form-submission-service/v4/submissions", { method: "POST", headers: { "Content-Type": "application/json", Authorization: tok }, body: JSON.stringify({ submission: { formId: fid, submissions: s } }) });
  } catch (e) { /* tilkynning er aukaatriði */ }
}

module.exports = async function (context, req) {
  try {
    const token = String((req.params && req.params.token) || "");
    const part = String((req.params && req.params.part) || "");
    if (!TOKEN_RE.test(token)) { context.res = json(404, { error: "Tengill fannst ekki" }); return; }
    const share = await loadShare(token);
    if (!share) { context.res = json(404, { error: "Tengill fannst ekki" }); return; }
    if (share.active === false) { context.res = json(410, { error: "Þessum tengli hefur verið lokað" }); return; }

    const SH = sheetsOf(share);
    const mi = /^img(\d{0,2})$/.exec(part);
    if (req.method === "GET" && mi) {
      const k = mi[1] === "" ? 0 : +mi[1];
      if (!SH[k]) { context.res = json(404, { error: "Mynd fannst ekki" }); return; }
      const r = await g(itemPath(`${DATA}/${SHARE_DIR}/${SH[k].legacy ? token : token + "-" + k}.jpg`) + ":/content");
      if (!r.ok) { context.res = json(404, { error: "Mynd fannst ekki" }); return; }
      const buf = Buffer.from(await r.arrayBuffer());
      context.res = { status: 200, isRaw: true, headers: { "Content-Type": "image/jpeg", "Cache-Control": "private, max-age=600" }, body: buf };
      return;
    }
    // Viðskiptavinur hleður upp mynd af glugga (valfrjálst). Fer í „Myndir punkta“ við hlið teikningarinnar.
    if (req.method === "POST" && part === "mynd") {
      const b = typeof req.body === "object" && req.body ? req.body : (() => { try { return JSON.parse(req.rawBody || "{}"); } catch (e) { return {}; } })();
      const sid = String(b.pin || ""), mm = /^(\d{1,2}):(.+)$/.exec(sid), k = mm ? +mm[1] : 0, pinId = mm ? mm[2] : sid;
      const m = String(b.data || "").match(/^data:image\/(jpeg|png);base64,(.+)$/);
      if (!SH[k] || !pinId || !m) { context.res = json(400, { error: "Mynd vantar" }); return; }
      const buf = Buffer.from(m[2], "base64");
      if (buf.length > 8 * 1024 * 1024) { context.res = json(413, { error: "Myndin er of stór" }); return; }
      const sc = await readJson(`${DATA}/${SH[k].fileId}.json`);
      const p = sc && sc.d && sc.d.pins && sc.d.pins[pinId];
      if (!p || p.deleted || (p.page || 1) !== (SH[k].page || 1)) { context.res = json(404, { error: "Glugginn fannst ekki" }); return; }
      const n0 = Object.keys(share.uploads || {}).length;
      if (n0 >= 300) { context.res = json(429, { error: "Of margar myndir á þessum tengli" }); return; }
      const fr = await g(`${drive()}/items/${encodeURIComponent(SH[k].fileId)}?$select=id,name,parentReference`);
      if (!fr.ok) { context.res = json(404, { error: "Teikningin fannst ekki" }); return; }
      const fi = await fr.json();
      let parent = fi.parentReference && fi.parentReference.id, PHOTO_DIR = "Myndir punkta";
      // Armaþing verktakar: myndir fara í „Myndir“ í rót verksins
      try {
        const segs = String((fi.parentReference && fi.parentReference.path) || "").replace(/^.*?root:\/?/, "").split("/").filter(Boolean).map((x) => decodeURIComponent(x));
        const vi = segs.indexOf("Verktakar");
        if (vi >= 0 && segs[vi + 1]) {
          const pr = await g(`${drive()}/root:/${segs.slice(0, vi + 2).map(encodeURIComponent).join("/")}?$select=id`);
          if (pr.ok) { parent = (await pr.json()).id; PHOTO_DIR = "Myndir"; }
        }
      } catch (e) {}
      let dir = null;
      const dr = await g(`${drive()}/items/${encodeURIComponent(parent)}:/${encodeURIComponent(PHOTO_DIR)}?$select=id`);
      if (dr.ok) dir = await dr.json();
      else {
        const c = await g(`${drive()}/items/${encodeURIComponent(parent)}/children`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name: PHOTO_DIR, folder: {}, "@microsoft.graph.conflictBehavior": "replace" }) });
        if (!c.ok) throw new Error("Graph mappa " + c.status);
        dir = await c.json();
      }
      const now = Date.now();
      const name = `${String(fi.name || "Teikning").replace(/\.[^.]+$/, "")} – punktur ${p.n || ""} – viðskiptavinur – ${new Date(now).toISOString().slice(0, 16).replace("T", " ").replace(":", "")}.${m[1] === "png" ? "png" : "jpg"}`;
      const up = await g(`${drive()}/items/${dir.id}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=rename`, { method: "PUT", headers: { "Content-Type": "image/" + m[1] }, body: buf });
      if (!up.ok) throw new Error("Graph upphal " + up.status);
      const it = await up.json();
      await updateJson(`${DATA}/${SHARE_DIR}/${token}.json`, (d) => { d.uploads = d.uploads || {}; d.uploads[it.id] = { pin: sid, name: it.name, at: now }; return d; });
      context.res = json(200, { ok: true, id: it.id });
      return;
    }
    if (part) { context.res = json(404, { error: "Ekki til" }); return; }

    const scCache = new Map();
    const readSc = async (fid) => { if (!scCache.has(fid)) scCache.set(fid, readJson(`${DATA}/${fid}.json`)); return scCache.get(fid); };
    const multi = SH.length > 1;

    if (req.method === "GET") {
      const sheets = [];
      for (let k = 0; k < SH.length; k++) {
        const sc = await readSc(SH[k].fileId);
        const pins = pagePins(sc && sc.d, SH[k]).map(([id, p]) => ({ id: k + ":" + id, label: label(p), x: p.x, y: p.y, merkt: !!(p.cust && p.cust.skipta) }));
        sheets.push({ name: clean(SH[k].sheet, 80), w: SH[k].w, h: SH[k].h, img: `/api/g/${token}/img${k}`, pins });
      }
      const s0 = sheets[0];
      context.res = json(200, { title: share.title || "", lysing: share.lysing || "", sheets, w: s0.w, h: s0.h, img: s0.img, pins: s0.pins });
      return;
    }

    if (req.method === "POST") {
      const b = typeof req.body === "object" && req.body ? req.body : (() => { try { return JSON.parse(req.rawBody || "{}"); } catch (e) { return {}; } })();
      const info = {
        nafn: clean(b.nafn, 80), netfang: clean(b.netfang, 120), fyrirtaeki: clean(b.fyrirtaeki, 120), athugasemd: clean(b.athugasemd, 2000),
      };
      if (clean(b.simi, 30)) info.simi = clean(b.simi, 30);
      // Óskir: gerð glugga og litir (valfrjálst)
      const gerd = clean(b.gerd, 20);
      if (["Timbur", "Ál/Timbur", "Veit ekki"].includes(gerd)) info.gerd = gerd;
      if (clean(b.liturInni, 80)) info.liturInni = clean(b.liturInni, 80);
      if (clean(b.liturUti, 80)) info.liturUti = clean(b.liturUti, 80);
      // Myndir sem viðskiptavinur hlóð upp (aðeins þær sem fóru í gegnum /mynd á þessum tengli)
      const ups = (share.uploads && typeof share.uploads === "object") ? share.uploads : {};
      const myndBy = new Map();
      if (b.myndir && typeof b.myndir === "object") for (const [sid, L] of Object.entries(b.myndir).slice(0, 200)) {
        const ok = (Array.isArray(L) ? L : []).map(String).filter((id) => ups[id] && ups[id].pin === sid).slice(0, 3);
        if (ok.length) myndBy.set(String(sid), ok.map((id) => ({ id, name: ups[id].name, by: "Viðskiptavinur: " + info.nafn, at: ups[id].at, cust: true })));
      }
      let nMynd = 0;
      // Hvað þarf á hverjum glugga: gler eða allan gluggann (tómt = veit ekki, metið við mælingu)
      const thorfBy = new Map();
      if (b.thorf && typeof b.thorf === "object") for (const [sid, v] of Object.entries(b.thorf).slice(0, 1000)) if (v === "gler" || v === "gluggi") thorfBy.set(String(sid), v);
      const thAll = { gler: [], gluggi: [] };
      if (!info.nafn || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(info.netfang)) { context.res = json(400, { error: "Vantar nafn og gilt netfang" }); return; }
      // val: "k:pinId" (ný síða) eða "pinId" (eldri síða, teikning 0)
      const selBy = new Map();
      for (const v of (Array.isArray(b.sel) ? b.sel.map(String).slice(0, 1000) : [])) {
        const m = /^(\d{1,2}):(.+)$/.exec(v); const k = m ? +m[1] : 0, id = m ? m[2] : v;
        if (!selBy.has(k)) selBy.set(k, new Set()); selBy.get(k).add(id);
      }
      const now = Date.now();
      const all = [];
      for (let k = 0; k < SH.length; k++) {
        const sh = SH[k], sel = selBy.get(k) || new Set(), pre = multi && sh.sheet ? clean(sh.sheet, 40) + ": " : "";
        let labels = [], th = { gler: [], gluggi: [] }, nm0 = 0;
        await updateJson(`${DATA}/${sh.fileId}.json`, (d) => {
          d.pins = d.pins || {};
          labels = []; th = { gler: [], gluggi: [] }; nm0 = 0;
          for (const [id, p] of pagePins(d, sh)) {
            const was = !!(p.cust && p.cust.skipta);
            if (sel.has(id)) {
              labels.push(label(p));
              const nm = (myndBy.get(k + ":" + id) || (k === 0 ? myndBy.get(id) : null) || []).filter((m) => !(p.photos || []).some((x) => x.id === m.id));
              nm0 += nm.length;
              const tv = thorfBy.get(k + ":" + id) || (k === 0 ? thorfBy.get(id) : null) || "";
              if (tv) th[tv].push(label(p));
              d.pins[id] = { ...p, ...(tv && !p.wKind ? { wKind: tv } : {}), cust: { skipta: true, ...info, thorf: tv, myndir: nm.length + ((p.cust && p.cust.myndir) || 0), at: now, token }, photos: [...(p.photos || []), ...nm], updatedAt: now, updatedBy: "Viðskiptavinur: " + info.nafn };
            } else if (was) {
              d.pins[id] = { ...p, cust: { ...p.cust, skipta: false, at: now }, updatedAt: now, updatedBy: "Viðskiptavinur: " + info.nafn };
            }
          }
          if (labels.length || (k === 0 && !all.length && !SH.slice(1).some((x, i) => (selBy.get(i + 1) || new Set()).size)))
            d.custSvor = (d.custSvor || []).concat([{ ...info, gluggar: labels, myndir: nm0, thorf: th, at: now, token, title: (share.title || "") + (multi && sh.sheet ? " · " + sh.sheet : "") }]).slice(-50);
          return d;
        });
        all.push(...labels.map((l) => pre + l));
        nMynd += nm0;
        for (const t of ["gler", "gluggi"]) thAll[t].push(...th[t].map((l) => pre + l));
      }
      await updateJson(`${DATA}/${SHARE_DIR}/${token}.json`, (d) => {
        d.svor = (d.svor || []).concat([{ ...info, gluggar: all, at: now }]).slice(-50);
        d.lastAt = now;
        return d;
      });
      const wInfo = { ...info, athugasemd: [info.athugasemd, info.gerd && "Gerð glugga: " + info.gerd, info.liturInni && "Litur inni: " + info.liturInni, info.liturUti && "Litur úti: " + info.liturUti, thAll.gler.length && "Skipta um gler: " + thAll.gler.join(", "), thAll.gluggi.length && "Skipta um allan gluggann: " + thAll.gluggi.join(", "), nMynd && nMynd + " myndir fylgja"].filter(Boolean).join("\n") };
      await notifyWix(share, wInfo, all);
      context.res = json(200, { ok: true, fjoldi: all.length, gluggar: all });
      return;
    }
    context.res = json(405, { error: "Óleyfileg aðgerð" });
  } catch (e) {
    context.log.error(e);
    context.res = json(500, { error: "Villa kom upp. Reyndu aftur síðar.", kodi: String((e && e.message) || e).slice(0, 120) });
  }
};
