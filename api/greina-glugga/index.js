// Verkpunktar – sjálfvirk greining glugga og hurða á teikningu
//   POST /api/greina-glugga   { image: <base64>, media_type, what: "wd"|"w"|"gler", views: "all"|"utlit" }
//   Authorization: Bearer <Microsoft Graph aðgangslykill innskráðs notanda>
//   -> { items: [ { type: "window"|"door"|"pane", x: 0..1, y: 0..1, label: "G3" } ] }
// Stillingar (Azure Static Web App → Environment variables):
//   ANTHROPIC_API_KEY  (krafist)  – lykill frá console.anthropic.com. ALDREI í index.html.
//   ALLOWED_DOMAINS    (valfrjálst) – kommuaðskilin lén, sjálfgefið "armathing.is"
//   GREINA_MODEL       (valfrjálst) – sjálfgefið claude-sonnet-5-5
"use strict";

const MODEL = process.env.GREINA_MODEL || "claude-sonnet-5-5";
function buildPrompt(what, views) {
  const target = what === "gler"
    ? `Find EVERY individual GLASS PANE: each separately glazed area of glass in windows and glazed doors (a window divided by mullions, transoms or sash frames has several panes; count each one). Use type "p".`
    : what === "w"
      ? `Find EVERY window. Use type "w". Do not include doors.`
      : `Find EVERY window (type "w") and EVERY door (type "d").`;
  const where = views === "utlit"
    ? `Only use ELEVATION / FACADE views (Icelandic: "útlit" – the building seen from outside, from the front/side). Completely IGNORE floor plans (grunnmynd – seen from above, walls as thick lines, door swing arcs), sections (snið) and details: return nothing from those.`
    : what === "gler"
      ? `Glass panes are only visible in elevation/facade views and window details; ignore floor plans.`
      : `In a floor plan windows are thin parallel lines set into an exterior wall and doors are wall openings, usually with a quarter-circle swing arc. In an elevation or section, windows and doors are the rectangles in the facade/wall.`;
  return `This image is part of an architectural/construction drawing. ${target}
${where}
Do not include furniture, stairs, dimension lines, text, hatching or symbols. Include items cut off at the image edge.
Return ONLY compact JSON, nothing else:
{"items":[["w",0.123,0.456,"G3"],["d",0.5,0.6,""]]}
Each item is [type, x, y, label]: x and y are the CENTER as a fraction of THIS image's width and height (0,0 = top-left), 3 decimals, be precise; label is the tag written next to it if readable (e.g. G3, H1, Ú2), else "".`;
}

const json = (status, obj) => ({ status, headers: { "Content-Type": "application/json", "Cache-Control": "no-store" }, body: JSON.stringify(obj) });
const clamp01 = (v) => Math.max(0, Math.min(1, +v || 0));

module.exports = async function (context, req) {
  try {
    if (req.method !== "POST") { context.res = json(405, { error: "Aðeins POST" }); return; }
    if (!process.env.ANTHROPIC_API_KEY) { context.res = json(503, { error: "Greining er ekki uppsett (ANTHROPIC_API_KEY vantar í stillingar)." }); return; }

    // 1) Er notandinn innskráður hjá Armaþingi?
    // Azure Static Web Apps getur skipt út Authorization-hausnum, því sendir appið lykilinn líka í X-Graph-Token
    const h = req.headers || {};
    const xt = h["x-graph-token"] || h["X-Graph-Token"] || "";
    const auth = xt ? "Bearer " + xt : (h.authorization || h.Authorization || "");
    if (!/^Bearer\s+\S+/.test(auth)) { context.res = json(401, { error: "Vantar innskráningu" }); return; }
    const me = await fetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName", { headers: { Authorization: auth } });
    if (!me.ok) { context.res = json(401, { error: "Innskráning ógild" }); return; }
    const u = await me.json();
    const email = String(u.mail || u.userPrincipalName || "").toLowerCase();
    const domains = String(process.env.ALLOWED_DOMAINS || "armathing.is").toLowerCase().split(",").map((s) => s.trim()).filter(Boolean);
    if (!domains.some((d) => email.endsWith("@" + d))) { context.res = json(403, { error: "Enginn aðgangur" }); return; }

    // 2) Mynd úr appinu
    const body = typeof req.body === "string" ? JSON.parse(req.body || "{}") : (req.body || {});
    const image = String(body.image || "");
    if (!image || image.length > 6000000) { context.res = json(400, { error: "Mynd vantar eða er of stór" }); return; }
    const media_type = body.media_type === "image/png" ? "image/png" : "image/jpeg";
    const what = ["wd", "w", "gler"].includes(body.what) ? body.what : "wd";
    const views = body.views === "utlit" ? "utlit" : "all";

    // 3) Claude
    const r = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "x-api-key": String(process.env.ANTHROPIC_API_KEY).replace(/[^\x21-\x7e]/g, "").replace(/^["']+|["']+$/g, ""), "anthropic-version": "2023-06-01", "content-type": "application/json" },
      body: JSON.stringify({
        model: MODEL, max_tokens: what === "gler" ? 6000 : 3000,
        messages: [{ role: "user", content: [
          { type: "image", source: { type: "base64", media_type, data: image } },
          { type: "text", text: buildPrompt(what, views) },
        ] }],
      }),
    });
    if (r.status === 429) { context.res = json(429, { error: "Of margar beiðnir – reyndu aftur eftir smástund" }); return; }
    if (!r.ok) { context.res = json(502, { error: "Greiningarþjónustan svaraði með villu " + r.status }); return; }
    const out = await r.json();
    const text = (out.content || []).filter((c) => c.type === "text").map((c) => c.text).join("");
    const m = text.match(/\{[\s\S]*\}/);
    let items = [];
    try { items = m ? (JSON.parse(m[0]).items || []) : []; } catch (e) { items = []; }
    const TY = { w: "window", d: "door", p: "pane", window: "window", door: "door", pane: "pane" };
    items = (Array.isArray(items) ? items : []).map((i) => Array.isArray(i) ? { type: TY[i[0]], x: i[1], y: i[2], label: i[3] } : { ...i, type: TY[i && i.type] })
      .filter((i) => i && i.type).slice(0, 600).map((i) => ({ type: i.type, x: clamp01(i.x), y: clamp01(i.y), label: String(i.label || "").slice(0, 12) }));
    context.res = json(200, { items });
  } catch (e) {
    context.log.error && context.log.error(e);
    context.res = json(500, { error: "Villa við greiningu", kodi: (String((e && e.message) || e) + (e && e.cause ? " / " + String(e.cause.message || e.cause) : "")).slice(0, 200) });
  }
};
