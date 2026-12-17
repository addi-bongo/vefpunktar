// Verkpunktar – sækir beiðnir af vefnum (Wix-eyðublaðið „Fá verðtilboð“) inn í Fyrirspurnir
//   GET /api/wix-beidnir   (X-Graph-Token: Microsoft Graph lykill innskráðs notanda)
//   -> { items: [ { wixId, area: "verktakar"|"bygg", name, phone, email, company, address, postcode, city, work, notes, files, source, createdAt } ] }
// Stillingar (Azure Static Web App → Environment variables):
//   WIX_API_KEY   (krafist) – API-lykill úr Wix (Account Settings → API Keys) með heimild á Wix Forms
//   WIX_SITE_ID   (valfrjálst) – sjálfgefið vefur Armaþings
//   WIX_FORM_ID   (valfrjálst) – sjálfgefið eyðublaðið „Fá verðtilboð“
//   ALLOWED_DOMAINS (valfrjálst) – sjálfgefið "armathing.is"
"use strict";

const SITE = process.env.WIX_SITE_ID || "2913720e-2109-4045-8ca7-d0a4227d1a5c";
const FORM = process.env.WIX_FORM_ID || "466d0952-7b65-4c3d-9c51-bd2f85cc105e";
const json = (status, obj) => ({ status, headers: { "Content-Type": "application/json", "Cache-Control": "no-store" }, body: JSON.stringify(obj) });
const clean = (k) => String(k || "").replace(/[^\x21-\x7e]/g, "").replace(/^["']+|["']+$/g, "");
const str = (v) => (v == null ? "" : Array.isArray(v) ? v.map(str).filter(Boolean).join(", ") : typeof v === "object" ? String(v.url || v.fileName || v.displayName || "") : String(v)).trim();

function mapSub(s) {
  const v = s.submissions || {};
  const files = (Array.isArray(v.teikningar_d6af) ? v.teikningar_d6af : []).map((f) => (f && (f.url || f.fileUrl)) || "").filter(Boolean);
  let address = str(v.stadsetning_a37c), postcode = "", city = "";
  const m = address.match(/^(.*?),?\s*(\d{3})\s+([^,\d][^,]*)$/);
  if (m) { address = m[1].replace(/,\s*$/, "").trim(); postcode = m[2]; city = m[3].trim(); }
  const tegund = str(v.tegund_verks_e15a), hvad = str(v.vidhald_hvad_f26b), gerd = str(v.gerd_glugga_7c1e);
  const glugga = /glugg|gler/i.test(hvad) || !!gerd;
  const notes = [
    str(v.lysing_c59e) && "Lýsing: " + str(v.lysing_c59e),
    tegund && "Tegund verks: " + tegund,
    gerd && "Gerð glugga: " + gerd,
    str(v.tharf_honnun_b48d) && "Þarf hönnun: " + str(v.tharf_honnun_b48d),
    str(v.fyrirtaeki_b72e) && "Fyrirtæki: " + str(v.fyrirtaeki_b72e),
    files.length ? "Teikningar/myndir: " + files.join(" ") : "",
  ].filter(Boolean).join("\n");
  return {
    wixId: s.id, area: glugga ? "verktakar" : "bygg",
    name: str(v.nafn_a1c4), phone: str(v.simi_d04f), email: str(v.netfang_c93d), company: str(v.fyrirtaeki_b72e),
    address, postcode, city, work: [hvad, tegund].filter(Boolean).join(" · "), notes, files,
    source: "Vefsíða (Fá verðtilboð)", createdAt: Date.parse(s.createdDate) || Date.now(),
  };
}

module.exports = async function (context, req) {
  try {
    if (!process.env.WIX_API_KEY) { context.res = json(503, { error: "Wix-tenging ekki uppsett", ekkiUppsett: true }); return; }
    const h = req.headers || {};
    const tok = h["x-graph-token"] || "";
    if (!tok) { context.res = json(401, { error: "Vantar innskráningu" }); return; }
    const me = await fetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName", { headers: { Authorization: "Bearer " + tok } });
    if (!me.ok) { context.res = json(401, { error: "Innskráning ógild" }); return; }
    const u = await me.json();
    const email = String(u.mail || u.userPrincipalName || "").toLowerCase();
    const domains = String(process.env.ALLOWED_DOMAINS || "armathing.is").toLowerCase().split(",").map((s) => s.trim()).filter(Boolean);
    if (!domains.some((d) => email.endsWith("@" + d))) { context.res = json(403, { error: "Enginn aðgangur" }); return; }

    const out = []; let cursor = null;
    for (let i = 0; i < 5; i++) {
      const r = await fetch("https://www.wixapis.com/form-submission-service/v4/submissions/namespace/query", {
        method: "POST",
        headers: { Authorization: clean(process.env.WIX_API_KEY), "wix-site-id": SITE, "Content-Type": "application/json" },
        body: JSON.stringify({ query: { filter: { namespace: "wix.form_app.form", formId: FORM }, sort: [{ fieldName: "createdDate", order: "DESC" }], cursorPaging: cursor ? { limit: 100, cursor } : { limit: 100 } } }),
      });
      if (!r.ok) { context.res = json(502, { error: "Wix svaraði með villu " + r.status }); return; }
      const d = await r.json();
      for (const s of d.submissions || []) out.push(mapSub(s));
      cursor = d.metadata && d.metadata.hasNext && d.metadata.cursors && d.metadata.cursors.next;
      if (!cursor) break;
    }
    context.res = json(200, { items: out });
  } catch (e) {
    context.log.error && context.log.error(e);
    context.res = json(500, { error: "Villa við að sækja beiðnir af vef", kodi: String((e && e.message) || e).slice(0, 200) });
  }
};
