// permissions — Cloudflare Worker (free plan)
// ============================================================
// Keeps who may see which tab, button and section of the sales tool.
// No AI and no key here: a worker of its own with a small database.
//
//   browser (sales tool)  ->  this worker  ->  its own D1 database
//
//   GET  /me     anybody signed in: their OWN access, nobody else's
//   POST /me     the same, and notes that they are using the tool (visits)
//   GET  /visits?email=…   the owner only: one person's visits
//   GET  /all    the owner only: every person, and the history
//   POST /save   the owner only: store the new choices
//
// Every call must carry a Microsoft sign-in from Vic Air (an ID token for
// the "BC Sales Snapshot Bot" registration), checked against Microsoft's
// signing keys. The owner is fixed in this file on purpose, so it cannot
// be changed from the tool.
//
// Name the worker exactly  permissions  (the tool calls
// https://permissions.gym-tracker-ai.workers.dev).
// Settings -> Bindings:
//   PERMS_DB    D1 database "sales-tool-permissions"
// The tables are made by themselves on the first call. Nothing here is secret.
// ============================================================

const OWNER = "faiko@vicair.com.au";
const TENANT_ID = "68c88731-a731-4307-bb12-28557affd0ca";
const CLIENT_ID = "d3cafbe8-5c68-49c1-aa8d-79ccb834868e";   // BC Sales Snapshot Bot
const ALLOWED_ORIGINS = ["https://vasdesign1.github.io"];
const JWKS_URL = "https://login.microsoftonline.com/" + TENANT_ID + "/discovery/v2.0/keys";
const ISSUER = "https://login.microsoftonline.com/" + TENANT_ID + "/v2.0";
const LOG_MAX = 1000;
const VISITS_KEEP_DAYS = 365, VISITS_SHOWN = 500;

let jwks = null, jwksAt = 0, tablesMade = false;

function cors(request) {
    const origin = request.headers.get("Origin") || "";
    const h = { "Vary": "Origin", "Cache-Control": "no-store" };
    if (ALLOWED_ORIGINS.includes(origin)) {
        h["Access-Control-Allow-Origin"] = origin;
        h["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS";
        h["Access-Control-Allow-Headers"] = "content-type, x-vicair-token";
        h["Access-Control-Max-Age"] = "86400";
    }
    return h;
}
const answer = (request, body, status) => new Response(JSON.stringify(body), { status: status || 200, headers: Object.assign({ "Content-Type": "application/json" }, cors(request)) });
const fail = (request, status, message) => answer(request, { error: message }, status);

const b64u = s => Uint8Array.from(atob(s.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((s.length + 3) % 4)), c => c.charCodeAt(0));

async function loadKeys(force) {
    if (!force && jwks && Date.now() - jwksAt < 6 * 3600 * 1000) return jwks;
    const r = await fetch(JWKS_URL);
    if (!r.ok) throw new Error("Microsoft's signing keys could not be read");
    jwks = (await r.json()).keys || []; jwksAt = Date.now();
    return jwks;
}
// Guest accounts sign in as "name_domain.com#EXT#@…": fold that back to the plain email, as the tool does.
function plainEmail(u) {
    u = String(u || "").trim().toLowerCase();
    const ext = u.indexOf("#ext#");
    if (ext > 0) { const local = u.slice(0, ext), i = local.lastIndexOf("_"); if (i > 0) u = local.slice(0, i) + "@" + local.slice(i + 1); }
    return u;
}
// Returns the caller as { email, name }, or throws with a message for the person.
async function whoIs(request) {
    const parts = (request.headers.get("x-vicair-token") || "").split(".");
    if (parts.length !== 3) throw new Error("No Microsoft sign-in was sent. Refresh the sales tool and sign in again.");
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
    const email = plainEmail(claims.preferred_username || claims.email || claims.upn);
    if (!email) throw new Error("The Microsoft sign-in carries no email address.");
    return { email: email, name: String(claims.name || "").slice(0, 60) };
}

async function tables(db) {
    if (tablesMade) return;
    await db.batch([
        db.prepare("CREATE TABLE IF NOT EXISTS settings (id INTEGER PRIMARY KEY, rev INTEGER NOT NULL, doc TEXT NOT NULL)"),
        db.prepare("CREATE TABLE IF NOT EXISTS seen (email TEXT PRIMARY KEY, name TEXT NOT NULL)"),
        db.prepare("CREATE TABLE IF NOT EXISTS visits (id TEXT PRIMARY KEY, email TEXT NOT NULL, at TEXT NOT NULL, last TEXT NOT NULL, tabs TEXT NOT NULL)"),
        db.prepare("CREATE INDEX IF NOT EXISTS visits_by_person ON visits (email, at)"),
    ]);
    tablesMade = true;
}
async function stored(db) {
    const r = await db.prepare("SELECT rev, doc FROM settings WHERE id = 1").first();
    return r ? Object.assign({ rev: r.rev }, JSON.parse(r.doc)) : null;      // { rev, everyone, people, log }
}

const KEY = /^(tab|btn|sec):[A-Za-z0-9]{1,40}$/, MAIL = /^[^\s@<>"']{1,80}@[^\s@<>"']{1,80}\.[^\s@<>"']{1,20}$/;
// Notes a visit, or brings the one under way up to date. The times are this worker's own; the email comes from the sign-in.
async function noteVisit(db, email, v) {
    if (!v || typeof v !== "object" || !/^[0-9a-f]{24}$/.test(v.id) || email === OWNER) return;
    const ago = Math.min(Math.max(Number(v.ago) || 0, 0), 900), now = Date.now(), last = new Date(now - ago * 1000).toISOString();
    const tabs = JSON.stringify((Array.isArray(v.tabs) ? v.tabs : []).filter(k => typeof k === "string" && KEY.test(k)).slice(0, 80));
    const up = await db.prepare("UPDATE visits SET last = MAX(last, ?), tabs = ? WHERE id = ? AND email = ?").bind(last, tabs, v.id, email).run();
    if (up.meta && up.meta.changes) return;
    await db.prepare("INSERT OR IGNORE INTO visits (id, email, at, last, tabs) VALUES (?, ?, ?, ?, ?)").bind(v.id, email, last, last, tabs).run();
    await db.prepare("DELETE FROM visits WHERE email = ? AND at < ?").bind(email, new Date(now - VISITS_KEEP_DAYS * 864e5).toISOString()).run();
}
// Keeps only what is expected, so nothing odd can be stored.
function clean(src) {
    if (!src || typeof src !== "object" || !src.everyone || !src.people || typeof src.everyone !== "object" || typeof src.people !== "object") return null;
    const everyone = {}, people = {};
    for (const k of Object.keys(src.everyone)) if (KEY.test(k) && src.everyone[k] === true) everyone[k] = true;
    for (const m of Object.keys(src.people)) {
        const p = src.people[m], mail = m.toLowerCase();
        if (!MAIL.test(mail) || mail === OWNER || !p || typeof p !== "object") continue;
        const set = {};
        for (const k of Object.keys(p.set || {})) if (KEY.test(k) && typeof p.set[k] === "boolean") set[k] = p.set[k];
        people[mail] = { name: String(p.name || mail.split("@")[0]).slice(0, 60), set: set };
    }
    return { everyone: everyone, people: people };
}
// One history line per box that changed. A person's value is true, false, or null for "same as Everyone".
function differences(was, now, at) {
    const out = [], all = (a, b) => Array.from(new Set(Object.keys(a).concat(Object.keys(b))));
    for (const k of all(was.everyone, now.everyone)) { const a = was.everyone[k] === true, b = now.everyone[k] === true; if (a !== b) out.push({ at: at, who: "*", key: k, from: a, to: b }); }
    for (const m of all(was.people, now.people)) {
        const x = (was.people[m] || {}).set || {}, y = (now.people[m] || {}).set || {};
        for (const k of all(x, y)) { const a = k in x ? x[k] : null, b = k in y ? y[k] : null; if (a !== b) out.push({ at: at, who: m, key: k, from: a, to: b }); }
    }
    return out;
}

export default {
    async fetch(request, env) {
        const url = new URL(request.url);
        if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors(request) });
        if (url.pathname === "/" && request.method === "GET") return new Response("permissions is running." + (env.PERMS_DB ? "" : " The database PERMS_DB is not connected yet."), { headers: cors(request) });
        if (!env.PERMS_DB) return fail(request, 500, "The permissions service is not fully set up yet (its database is not connected).");

        let who;
        try { who = await whoIs(request); } catch (e) { return fail(request, 401, e.message); }

        try {
            const db = env.PERMS_DB;
            await tables(db);

            if (url.pathname === "/me" && (request.method === "GET" || request.method === "POST")) {
                if (request.method === "POST") {      // a visit that cannot be noted never stands in the way of the answer
                    try { const t = await request.text(); if (t.length < 10000) await noteVisit(db, who.email, JSON.parse(t).visit); } catch (e) { console.error(e); }
                }
                await db.prepare("INSERT OR IGNORE INTO seen (email, name) VALUES (?, ?)").bind(who.email, who.name).run();
                const s = await stored(db);
                if (!s) return answer(request, { saved: false });
                const set = (s.people[who.email] || {}).set || {}, allow = {};
                for (const k of Object.keys(s.everyone).concat(Object.keys(set))) if (k in set ? set[k] : s.everyone[k] === true) allow[k] = true;
                return answer(request, { saved: true, allow: allow });
            }

            if (who.email !== OWNER) return fail(request, 403, "Only Faik can see or change the permissions.");

            if (url.pathname === "/all" && request.method === "GET") {
                const s = await stored(db), seen = (await db.prepare("SELECT email, name FROM seen ORDER BY email").all()).results;
                return answer(request, s ? { saved: true, rev: s.rev, everyone: s.everyone, people: s.people, log: s.log, seen: seen } : { saved: false, rev: 0, log: [], seen: seen });
            }

            if (url.pathname === "/visits" && request.method === "GET") {
                const r = await db.prepare("SELECT at, last, tabs FROM visits WHERE email = ? ORDER BY at DESC LIMIT ?").bind(String(url.searchParams.get("email") || "").toLowerCase(), VISITS_SHOWN).all();
                return answer(request, { visits: r.results.map(x => ({ at: x.at, last: x.last, tabs: JSON.parse(x.tabs) })) });
            }

            if (url.pathname === "/save" && request.method === "POST") {
                const text = await request.text();
                if (text.length > 400000) return fail(request, 413, "That is too much to store.");
                let body; try { body = JSON.parse(text); } catch (e) { return fail(request, 400, "The change could not be read."); }
                const next = clean(body), s = await stored(db), rev = s ? s.rev : 0;
                if (!next) return fail(request, 400, "The change could not be read.");
                if (body.rev !== rev) return fail(request, 409, "The permissions were changed in another window.");
                const was = s || clean(body.base) || { everyone: {}, people: {} };
                const log = differences(was, next, new Date().toISOString()).concat(s ? s.log : []).slice(0, LOG_MAX);
                const doc = JSON.stringify({ everyone: next.everyone, people: next.people, log: log });
                // The revision is checked again inside the write, so two windows saving at once cannot overwrite each other.
                const w = s ? await db.prepare("UPDATE settings SET rev = ?, doc = ? WHERE id = 1 AND rev = ?").bind(rev + 1, doc, rev).run()
                    : await db.prepare("INSERT OR IGNORE INTO settings (id, rev, doc) VALUES (1, ?, ?)").bind(rev + 1, doc).run();
                if (!w.meta || !w.meta.changes) return fail(request, 409, "The permissions were changed in another window.");
                return answer(request, { rev: rev + 1, log: log });
            }
            return fail(request, 404, "Not found.");
        } catch (e) { console.error(e); return fail(request, 500, "The permissions database did not answer. Try again in a moment."); }
    },
};
