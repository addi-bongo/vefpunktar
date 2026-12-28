// Verkpunktar – gluggabeiðni til gluggaframleiðanda í gegnum Wix
//   POST /api/gluggabeidni  (X-Graph-Token: Microsoft Graph lykill innskráðs notanda)
//   { action: "upload", fileName, mimeType, data(base64) }  -> { url }   skrá í Wix Media (opinber slóð)
//   { action: "send", fields: { verknumer, verkefni, fjoldi, gluggalisti, excel, pdf, athugasemd } } -> { id }
//                                                            sendir formið „Gluggabeiðni frá Armaþingi“ (Wix-automation sendir póstinn)
//   { action: "svor", nr: ["AR-2612-01", ...] } -> { items: [{ nr, at, athugasemdir, excel:[{url,name}], teikningar:[...] }] }
// Stillingar (Azure Static Web App → Environment variables):
//   WIX_API_KEY (krafist; heimildir: Wix Forms og Media Manager), WIX_SITE_ID, GB_FORM_ID, GB_SVAR_FORM_ID, GB_REPLY_TO, GB_SVARSIDA, ALLOWED_DOMAINS
"use strict";

const SITE = process.env.WIX_SITE_ID || "2913720e-2109-4045-8ca7-d0a4227d1a5c";
const FORM = process.env.GB_FORM_ID || "33b50f69-b1e2-4635-92f0-154bcfb958ef";
const SVAR = process.env.GB_SVAR_FORM_ID || "1362950f-02ca-4be7-a0e3-6ba57eda4f32";
const REPLY = process.env.GB_REPLY_TO || "armathing@armathing.is";
const SVARSIDA = process.env.GB_SVARSIDA || "https://www.armathing.is/gluggasvar";
const json = (status, obj) => ({ status, headers: { "Content-Type": "application/json", "Cache-Control": "no-store" }, body: JSON.stringify(obj) });
const clean = (k) => String(k || "").replace(/[^\x21-\x7e]/g, "").replace(/^["']+|["']+$/g, "");
const s = (v, n) => String(v == null ? "" : v).slice(0, n);
const nrN = (v) => String(v || "").trim().toUpperCase().replace(/\s+/g, "");
const wix = (path, body, method = "POST") => fetch("https://www.wixapis.com" + path, {
  method, headers: { Authorization: clean(process.env.WIX_API_KEY), "wix-site-id": SITE, "Content-Type": "application/json" },
  body: body ? JSON.stringify(body) : undefined,
});
async function wixErr(r, what) { let t = ""; try { t = (await r.text()).slice(0, 200); } catch (e) {} return json(502, { error: what + " – Wix svaraði með villu " + r.status, kodi: t }); }
const files = (v) => (Array.isArray(v) ? v : v ? [v] : []).map((f) => typeof f === "string" ? { url: f, name: f.split("/").pop() } : { url: f && (f.url || f.fileUrl) || "", name: f && (f.displayName || f.fileName || f.name) || "Skjal" }).filter((f) => f.url);

module.exports = async function (context, req) {
  try {
    if (req.method !== "POST") { context.res = json(405, { error: "Aðeins POST" }); return; }
    if (!process.env.WIX_API_KEY) { context.res = json(503, { error: "Wix-tenging ekki uppsett", ekkiUppsett: true }); return; }
    const h = req.headers || {}, tok = h["x-graph-token"] || "";
    if (!tok) { context.res = json(401, { error: "Vantar innskráningu" }); return; }
    const me = await fetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName", { headers: { Authorization: "Bearer " + tok } });
    if (!me.ok) { context.res = json(401, { error: "Innskráning ógild" }); return; }
    const u = await me.json(), email = String(u.mail || u.userPrincipalName || "").toLowerCase();
    const domains = String(process.env.ALLOWED_DOMAINS || "armathing.is").toLowerCase().split(",").map((x) => x.trim()).filter(Boolean);
    if (!domains.some((d) => email.endsWith("@" + d))) { context.res = json(403, { error: "Enginn aðgangur" }); return; }
    const b = typeof req.body === "string" ? JSON.parse(req.body || "{}") : (req.body || {});

    if (b.action === "upload") {
      const fileName = s(b.fileName, 120).replace(/[^\w.\-]+/g, "_") || "skjal";
      const mimeType = s(b.mimeType, 100) || "application/octet-stream";
      const data = Buffer.from(String(b.data || ""), "base64");
      if (!data.length || data.length > 25e6) { context.res = json(400, { error: "Skrá vantar eða er of stór" }); return; }
      const g = await wix("/site-media/v1/files/generate-upload-url", { mimeType, fileName });
      if (!g.ok) { context.res = await wixErr(g, "Upphleðsla"); return; }
      const { uploadUrl } = await g.json();
      const sep = uploadUrl.includes("?") ? "&" : "?";
      const p = await fetch(uploadUrl + sep + "filename=" + encodeURIComponent(fileName), { method: "PUT", headers: { "Content-Type": mimeType }, body: data });
      if (!p.ok) { context.res = await wixErr(p, "Upphleðsla skráar"); return; }
      const f = (await p.json()).file || {};
      context.res = json(200, { url: f.url || "", id: f.id || "" });
      return;
    }
    if (b.action === "send") {
      const f = b.fields || {};
      if (!nrN(f.verknumer)) { context.res = json(400, { error: "Verknúmer vantar" }); return; }
      const sub = {
        netfang_53bd: REPLY, verknumer_12f0: s(f.verknumer, 40), verkefni_00c0: s(f.verkefni, 200), fjoldi_00fb: s(f.fjoldi, 20),
        gluggalisti_b84d: s(f.gluggalisti, 9000), svarsida_ed5c: SVARSIDA, athugasemd_f68b: s(f.athugasemd, 2000),
      };
      if (/^https?:\/\//.test(f.excel || "")) sub.excel_slod_ba82 = s(f.excel, 1000);
      if (/^https?:\/\//.test(f.pdf || "")) sub.pdf_slod_2203 = s(f.pdf, 1000);
      const r = await wix("/form-submission-service/v4/submissions", { submission: { formId: FORM, submissions: sub } });
      if (!r.ok) { context.res = await wixErr(r, "Sending"); return; }
      const d = await r.json();
      context.res = json(200, { id: d.submission && d.submission.id || "" });
      return;
    }
    if (b.action === "svor") {
      const want = new Set((Array.isArray(b.nr) ? b.nr : [b.nr]).map(nrN).filter(Boolean));
      const out = []; let cursor = null;
      for (let i = 0; i < 5; i++) {
        const r = await wix("/form-submission-service/v4/submissions/namespace/query", { query: { filter: { namespace: "wix.form_app.form", formId: SVAR }, sort: [{ fieldName: "createdDate", order: "DESC" }], cursorPaging: cursor ? { limit: 100, cursor } : { limit: 100 } } });
        if (!r.ok) { context.res = await wixErr(r, "Svör"); return; }
        const d = await r.json();
        for (const x of d.submissions || []) {
          const v = x.submissions || {}, nr = nrN(v.verknumer_40e3);
          if (want.size && !want.has(nr)) continue;
          out.push({ nr, at: Date.parse(x.createdDate) || 0, athugasemdir: s(v.athugasemdir_736c, 4000), excel: files(v.excel_skjal_5474), teikningar: files(v.teikningar_de70) });
        }
        cursor = d.metadata && d.metadata.hasNext && d.metadata.cursors && d.metadata.cursors.next;
        if (!cursor) break;
      }
      out.sort((a, b2) => a.at - b2.at);
      context.res = json(200, { items: out });
      return;
    }
    context.res = json(400, { error: "Óþekkt aðgerð" });
  } catch (e) {
    context.log.error && context.log.error(e);
    context.res = json(500, { error: "Villa í gluggabeiðni", kodi: String((e && e.message) || e).slice(0, 200) });
  }
};
