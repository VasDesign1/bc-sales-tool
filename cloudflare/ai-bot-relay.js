// ai-bot-relay — Cloudflare Worker (free plan)
// ============================================================
// The relay between the sales tool's AI Bot tab and the Claude API, so the
// API key never sits in anybody's browser. A worker of its own: it shares
// nothing with the Order Inbox relay (order-inbox-ai), not the key, not the
// budget, not the tally.
//
//   browser (AI Bot tab)  ->  this worker  ->  api.anthropic.com
//
// What it does on every AI call:
//   1. Checks the caller's Microsoft sign-in (an ID token for the
//      "BC Sales Snapshot Bot" registration in the Vic Air tenant).
//   2. Checks the person is on the ALLOWED_USERS list.
//   3. Checks this month's spend is under MONTHLY_CAP_USD.
//   4. Passes the request to Claude with the secret key added.
//   5. Records what the call cost against the person.
//
// Name the worker exactly  ai-bot-relay  (the tab calls
// https://ai-bot-relay.gym-tracker-ai.workers.dev).
//
// Set in the Cloudflare dashboard (Settings -> Variables and Secrets):
//   ANTHROPIC_API_KEY   Secret   the Claude API key made for the AI Bot
//   ALLOWED_USERS       Text     sign-in emails, comma separated (the first one sees everybody's spend)
//   MONTHLY_CAP_USD     Text     monthly ceiling in US$, e.g. 100
// Settings -> Bindings:
//   USAGE               KV namespace "ai-bot-usage"
//
// Nothing in this file is secret. The key lives only in the dashboard.
// ============================================================

const TENANT_ID = "68c88731-a731-4307-bb12-28557affd0ca";
const CLIENT_ID = "d3cafbe8-5c68-49c1-aa8d-79ccb834868e";   // BC Sales Snapshot Bot
const ALLOWED_ORIGINS = ["https://vasdesign1.github.io"];
const UPSTREAM = "https://api.anthropic.com";
const JWKS_URL = "https://login.microsoftonline.com/" + TENANT_ID + "/discovery/v2.0/keys";
const ISSUER = "https://login.microsoftonline.com/" + TENANT_ID + "/v2.0";

// US$ per million tokens [input, output]. The answer says which model really ran
// (the API can fall back to another one), so the cost follows the answer.
const PRICES = {
    "claude-fable-5-2": [8, 40, 0.025],      // third figure: what cached input costs to read back, as a share of fresh input (a twentieth unless given)
    "claude-opus-5-5": [4, 20], "claude-opus-5": [5, 25], "claude-opus-4-8": [5, 25], "claude-opus-4-7": [5, 25],
    "claude-sonnet-5-5": [2, 10], "claude-sonnet-5": [2, 10], "claude-haiku-5-5": [0.1, 0.5],
};
const PRICE_UNKNOWN = [5, 25];

let jwks = null, jwksAt = 0;

function cors(request) {
    const origin = request.headers.get("Origin") || "";
    const h = { "Vary": "Origin" };
    if (ALLOWED_ORIGINS.includes(origin)) {
        h["Access-Control-Allow-Origin"] = origin;
        h["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS";
        h["Access-Control-Allow-Headers"] = request.headers.get("Access-Control-Request-Headers") || "content-type, x-vicair-token";
        h["Access-Control-Max-Age"] = "86400";
    }
    return h;
}

// Errors go back in the Claude API's own shape, so the tool shows the message as it would any API error.
function fail(request, status, type, message) {
    return new Response(JSON.stringify({ type: "error", error: { type: type, message: message } }),
        { status: status, headers: Object.assign({ "Content-Type": "application/json" }, cors(request)) });
}

const b64u = s => Uint8Array.from(atob(s.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((s.length + 3) % 4)), c => c.charCodeAt(0));

async function loadKeys(force) {
    if (!force && jwks && Date.now() - jwksAt < 6 * 3600 * 1000) return jwks;
    const r = await fetch(JWKS_URL);
    if (!r.ok) throw new Error("Microsoft's signing keys could not be read");
    jwks = (await r.json()).keys || []; jwksAt = Date.now();
    return jwks;
}

// Returns the caller's sign-in email (lower case), or throws with a message for the person.
async function whoIs(request) {
    const token = request.headers.get("x-vicair-token") || "";
    const parts = token.split(".");
    if (parts.length !== 3) throw new Error("No Microsoft sign-in was sent. Sign out of the sales tool, sign in again and retry.");
    let head, claims;
    try { head = JSON.parse(new TextDecoder().decode(b64u(parts[0]))); claims = JSON.parse(new TextDecoder().decode(b64u(parts[1]))); }
    catch (e) { throw new Error("The Microsoft sign-in could not be read."); }
    if (head.alg !== "RS256") throw new Error("The Microsoft sign-in is of an unexpected kind.");
    let jwk = (await loadKeys(false)).find(k => k.kid === head.kid);
    if (!jwk) jwk = (await loadKeys(true)).find(k => k.kid === head.kid);
    if (!jwk) throw new Error("The Microsoft sign-in was not signed by Microsoft.");
    const key = await crypto.subtle.importKey("jwk", { kty: jwk.kty, n: jwk.n, e: jwk.e, alg: "RS256", ext: true }, { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["verify"]);
    const good = await crypto.subtle.verify("RSASSA-PKCS1-v1_5", key, b64u(parts[2]), new TextEncoder().encode(parts[0] + "." + parts[1]));
    if (!good) throw new Error("The Microsoft sign-in was not signed by Microsoft.");
    const now = Math.floor(Date.now() / 1000);
    if (claims.iss !== ISSUER || claims.tid !== TENANT_ID) throw new Error("The Microsoft sign-in is not a Vic Air one.");
    if (claims.aud !== CLIENT_ID) throw new Error("The Microsoft sign-in is for a different app.");
    if (!(claims.exp > now - 60) || (claims.nbf && claims.nbf > now + 300)) throw new Error("The Microsoft sign-in has expired. Refresh the page and retry.");
    const email = String(claims.preferred_username || claims.email || claims.upn || "").trim().toLowerCase();
    if (!email) throw new Error("The Microsoft sign-in carries no email address.");
    return email;
}

const monthKey = () => "aibot:" + new Date().toISOString().slice(0, 7);   // calendar month, UTC (same as the Console's limit)
async function ledger(env) {
    let v = null;
    try { v = await env.USAGE.get(monthKey(), "json"); } catch (e) {}
    return v && typeof v === "object" ? v : { total: 0, users: {} };
}
const capOf = env => { const n = parseFloat(env.MONTHLY_CAP_USD); return isFinite(n) && n > 0 ? n : 0; };
const allowed = env => String(env.ALLOWED_USERS || "").split(",").map(s => s.trim().toLowerCase()).filter(Boolean);

async function record(env, email, usd) {
    if (!(usd > 0)) return;
    const l = await ledger(env);
    const u = l.users[email] || (l.users[email] = { usd: 0, reads: 0 });
    u.usd = Math.round((u.usd + usd) * 1e6) / 1e6; u.reads += 1; u.last = new Date().toISOString();
    l.total = Math.round((l.total + usd) * 1e6) / 1e6;
    await env.USAGE.put(monthKey(), JSON.stringify(l));
}

// Input read back from the cache costs a twentieth of fresh input; input written to the cache a quarter more.
function costOf(msg) {
    const u = msg.usage || {}, p = PRICES[msg.model] || PRICE_UNKNOWN;
    const tin = (u.input_tokens || 0) + (u.cache_read_input_tokens || 0) * (p[2] || 0.05) + (u.cache_creation_input_tokens || 0) * 1.25;
    return tin * p[0] / 1e6 + (u.output_tokens || 0) * p[1] / 1e6;
}

export default {
    async fetch(request, env, ctx) {
        const url = new URL(request.url);
        if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors(request) });
        if (url.pathname === "/" && request.method === "GET") return new Response("ai-bot-relay is running.", { headers: cors(request) });
        if (!env.ANTHROPIC_API_KEY || !env.USAGE) return fail(request, 500, "api_error", "The relay is not fully set up yet (key or usage store missing).");

        let email;
        try { email = await whoIs(request); } catch (e) { return fail(request, 401, "authentication_error", e.message); }
        if (!allowed(env).includes(email)) return fail(request, 403, "permission_error", email + " is not on the list of people who may use the AI Bot. Ask Faik to add you.");

        const cap = capOf(env), l = await ledger(env);

        // What has been spent this month: the caller's own figure, and everybody's for the owner of the list (first name on it).
        if (url.pathname === "/usage" && request.method === "GET") {
            const owner = allowed(env)[0] === email;
            return new Response(JSON.stringify({ door: "aibot", month: monthKey().slice(6), cap: cap, total: l.total, you: (l.users[email] || { usd: 0, reads: 0 }), users: owner ? l.users : undefined }),
                { headers: Object.assign({ "Content-Type": "application/json" }, cors(request)) });
        }

        if (request.method !== "POST" || url.pathname !== "/v1/messages") return fail(request, 404, "not_found_error", "The relay only passes on message requests.");
        if (cap && l.total >= cap) return fail(request, 403, "permission_error", "This month's AI Bot budget (US$" + cap + ") is used up. It starts again next month, or Faik can raise the limit.");

        const headers = { "content-type": "application/json", "x-api-key": env.ANTHROPIC_API_KEY, "anthropic-version": request.headers.get("anthropic-version") || "2023-06-01" };
        const beta = request.headers.get("anthropic-beta"); if (beta) headers["anthropic-beta"] = beta;

        let up;
        try { up = await fetch(UPSTREAM + url.pathname + url.search, { method: "POST", headers: headers, body: request.body }); }
        catch (e) { return fail(request, 502, "api_error", "The AI service could not be reached from the relay."); }

        const out = Object.assign({ "Content-Type": up.headers.get("content-type") || "application/json" }, cors(request));
        const rid = up.headers.get("request-id"); if (rid) out["request-id"] = rid;
        const ra = up.headers.get("retry-after"); if (ra) out["retry-after"] = ra;

        // A streamed answer is passed straight through (the tool does not ask for one today, so it is not metered).
        if ((up.headers.get("content-type") || "").includes("text/event-stream")) return new Response(up.body, { status: up.status, headers: out });

        const text = await up.text();
        if (up.ok) {
            try { const msg = JSON.parse(text); ctx.waitUntil(record(env, email, costOf(msg))); } catch (e) {}
        }
        return new Response(text, { status: up.status, headers: out });
    },
};
