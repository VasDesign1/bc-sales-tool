// ============================================================
// accounts-emails.js — the two accounts emails, sent by the robot (Faik, 2026-12-10):
//
//   1. Daily Trade A/C 2420: the AI action summary with its Excel list, to
//      accounts receivable, CC the owner. Every working day, 5 minutes after the Daily
//      Snapshot email (this workflow starts when that one finishes).
//   2. Overdue Accounts: the 40-day warning and the 45-day on-hold email,
//      To the account managers, CC the owner and accounts receivable, with
//      one Excel file per account manager. At 1:00 PM Melbourne, only on
//      days there is something to send (about the 10th and 15th of a month).
//      The 45-day run also sets Blocked = All on those customer cards.
//
// Both are built by the SAME code the two tabs use (trade-account.js and
// overdue-accounts.js are loaded here as they are), so the email and the
// tab can never disagree.
//
// The overdue rule (Faik, 2026-12-10):
//   First run: everyone at 40 days gets the warning. Accounts already past
//   45 days that day are LEFT OUT: no email, and the robot never puts them
//   on hold (accounts receivable deals with them by hand).
//   After that: an account is warned the day it reaches day 40, and exactly
//   5 days after ITS warning (next working day if that is a weekend or a
//   public holiday) it is in the 45-day email. An account is only ever in
//   the 45-day on-hold email after this robot has warned it. Who was warned
//   and when is kept in SharePoint (overdue-accounts/log.json).
//   Never: accounts 2420 and 2302, and Salesperson Code CLOSED / INACTIVE.
//   Popup Notes are added by accounts receivable by hand.
//   Blocked = All is set on the customer card only for accounts in the
//   45-day on-hold email, and only while OVERDUE_BLOCK_LIVE is "true".
//   PAUSED since 2026-12-14 (Faik): the variable is "false". While paused
//   the 45-day email goes as "Past 45 Days" (accounts receivable reviews
//   and holds by hand), the run does not fail, and the log marks those
//   accounts "paused" so the robot never blocks them later.
//
// Env:
//   BC_TENANT, BC_CLIENT_ID, BC_REFRESH_TOKEN   the robot's Microsoft sign-in (Wiise + Graph Mail.Send + Files)
//   TRADE_AC_API_KEY     Claude key for the Trade A/C summary (required for that email)
//   OVERDUE_API_KEY      Claude key for the overdue "In Short" notes (optional)
//   Repository VARIABLES, each "true" to switch that part on; until then the automatic run leaves it alone:
//     TRADE_AC_EMAIL_LIVE   the morning Trade A/C email
//     OVERDUE_EMAILS_LIVE   the 1 PM overdue emails
//     OVERDUE_BLOCK_LIVE    setting Blocked = All in Wiise on the 45-day run
//   FROM_TIMER           "true" when the outside timer (cloudflare/robot-timer.js) started the run: treated as the schedule
//   WHICH                by hand: both | trade | overdue
//   OWNER_ONLY           by hand: "true" sends to the owner alone, marked TEST, and records nothing
//   DRY_RUN              by hand: "true" builds everything and sends nothing
// Local test, nothing read from Microsoft and nothing sent:
//   node scripts/accounts-emails.js --local-overdue <raw.json> <log.json|-> <out-prefix> [today]
// ============================================================
"use strict";
const fs = require("fs"), path = require("path");
const REPO = path.join(__dirname, "..");
const LOCAL = process.argv.indexOf("--local-overdue");
const EVENT = process.env.GITHUB_EVENT_NAME || "", TIMER = EVENT === "workflow_dispatch" && process.env.FROM_TIMER === "true";
const BY_HAND = EVENT === "workflow_dispatch" && !TIMER;
const flag = v => v === "true" || v === "1";
const OWNER_ONLY = BY_HAND && flag(process.env.OWNER_ONLY), DRY = flag(process.env.DRY_RUN);
const WHICH = BY_HAND ? ((process.env.WHICH || "both").trim().toLowerCase()) : "both";
const OVERDUE_FROM = 13 * 60, OVERDUE_TO = 18 * 60;    // the overdue emails go at 1:00 PM Melbourne (Faik, 2026-12-10); a late start still sends until 6 PM
const TRADE_TO = 12 * 60;                             // the Trade A/C email is a morning email: never sent after noon Melbourne (Faik, 2026-12-11)
const TRADE_RETRY_MS = 5 * 60 * 1000;                 // a failed Trade A/C email gets one more try after 5 minutes, then the day is cut off
const WAIT_AFTER_DAILY_MS = 5 * 60 * 1000;            // "about 5 minutes after the Daily Snapshot"
const HOLD_DAYS = 5;                                  // keep in step with overdue-accounts.js
// BLOCKING PAUSED since 2026-12-14 (Faik): OVERDUE_BLOCK_LIVE is "false", so the robot writes nothing to Wiise. The
// 45-day email still goes, worded "Past 45 Days". He will switch blocking back on later; only on his word.
const BLOCK_PAUSED = !flag(process.env.OVERDUE_BLOCK_LIVE);
const COL = { page: "#f4f1eb", ink: "#2d2a24" };      // the linen theme, as the Daily Snapshot email
const LOG_FILE = "/overdue-accounts/log.json", SENT_NOTE = "/snapshots/accounts-emails.sent.json", DAILY_NOTE = "/snapshots/daily-email.sent.json";
const sleep = ms => new Promise(r => setTimeout(r, ms));

// ---------- what the two tab files expect to find around them ----------
const indexHtml = fs.readFileSync(path.join(REPO, "index.html"), "utf8");
const OWNER = (/const RESTRICTED_NAV_OWNER = "([^"]+)"/.exec(indexHtml) || [])[1];
if (!OWNER) throw new Error("RESTRICTED_NAV_OWNER not found in index.html");
const holBlock = /const VIC_PUBLIC_HOLIDAYS = new Set\(\[([\s\S]*?)\]\);/.exec(indexHtml);
if (!holBlock) throw new Error("VIC_PUBLIC_HOLIDAYS not found in index.html");
const HOLIDAYS = new Set(holBlock[1].match(/\d{4}-\d{2}-\d{2}/g) || []);

global.state = {};
global.num = v => (v == null || v === "") ? 0 : parseFloat(v) || 0;
global.updateBCProgress = () => {};
// The page's own formats (index.html), so figures and dates read the same as on the tab.
global.fmtMoneyFull = n => n == null || isNaN(n) ? "—" : new Intl.NumberFormat("en-AU", { style: "currency", currency: "AUD", minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(n);
global.fmtInt = n => n == null ? "—" : new Intl.NumberFormat("en-AU").format(Math.round(n));
global.fmtDate = iso => { if (!iso) return "—"; const d = new Date(String(iso).length === 10 ? iso + "T12:00:00Z" : iso); return isNaN(d) ? iso : d.toLocaleDateString("en-AU", { year: "numeric", month: "short", day: "2-digit", timeZone: "Australia/Melbourne" }); };
global.escapeHtml = s => s == null ? "" : String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
global.escapeAttr = global.escapeHtml;
global.VIC_PUBLIC_HOLIDAYS = HOLIDAYS;
global.RESTRICTED_NAV_OWNER = OWNER;
global.currentSignInName = () => OWNER;
for (const f of ["showBusy", "setBusyProgress", "hideBusy", "hideBCProgress", "showBCProgress"]) global[f] = () => {};
global.finishBusy = async () => {};
global.document = { getElementById: () => null, querySelector: () => null, querySelectorAll: () => [], addEventListener: () => {}, body: {} };
const KEYS = { bcstTradeAcAiKey: () => process.env.TRADE_AC_API_KEY || "", bcstOverdueAiKey: () => process.env.OVERDUE_API_KEY || "" };
global.localStorage = { getItem: k => (KEYS[k] ? KEYS[k]() : null), setItem: () => {}, removeItem: () => {} };
global.window = global.window || {};
const AIM = require(path.join(REPO, "ai-models.js"));

// ---------- Microsoft sign-in (as snapshot.js and daily-email.js) ----------
const tokens = {};
async function token(scope) {
    const t = tokens[scope];
    if (t && Date.now() < t.exp - 300000) return t.tok;
    const body = new URLSearchParams({ grant_type: "refresh_token", client_id: process.env.BC_CLIENT_ID, refresh_token: process.env.BC_REFRESH_TOKEN, scope: scope + " offline_access" });
    const resp = await fetch("https://login.microsoftonline.com/" + process.env.BC_TENANT + "/oauth2/v2.0/token", { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: body.toString() });
    const j = await resp.json();
    if (!j.access_token) throw new Error("Token exchange failed: " + JSON.stringify(j).slice(0, 400));
    tokens[scope] = { tok: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000 };
    return j.access_token;
}
global.bcGetToken = () => token("https://api.businesscentral.dynamics.com/user_impersonation");
const graphToken = () => token("https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/Files.ReadWrite.All");
const GRAPH = "https://graph.microsoft.com/v1.0";
const graph = async (url, opts) => fetch(url.startsWith("http") ? url : GRAPH + url, Object.assign({}, opts, { headers: Object.assign({ Authorization: "Bearer " + await graphToken() }, (opts && opts.headers) || {}) }));

let F = null, _drive = null;
const enc = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
async function spItem(p) {
    if (!_drive) {
        const get = async u => { const r = await graph(u); if (!r.ok) throw new Error("Graph GET " + u + " → HTTP " + r.status); return r.json(); };
        const site = await get("/sites/" + F.SP_CONFIG.host + ":/?$select=id");
        _drive = (await get("/sites/" + site.id + "/drive?$select=id")).id;
    }
    return "/drives/" + _drive + "/root:/" + enc(F.SP_CONFIG.folder + p);
}
async function spReadJson(p) { const r = await graph(await spItem(p) + ":/content"); if (!r.ok) return null; try { return JSON.parse(await r.text()); } catch (e) { return null; } }
async function spWriteJson(p, obj) {
    const put = async () => graph(await spItem(p) + ":/content?@microsoft.graph.conflictBehavior=replace", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(obj) });
    let r = await put();
    if (r.status === 404 || r.status === 409) {       // first use: make the folder, then once more
        const parts = p.split("/").filter(Boolean); parts.pop();
        if (parts.length) await graph(await spItem("") + ":/children", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name: parts[0], folder: {}, "@microsoft.graph.conflictBehavior": "fail" }) });
        r = await put();
    }
    if (!r.ok) throw new Error("SharePoint write " + p + " → HTTP " + r.status);
}

// ---------- AI: the tabs' own askAi, with the robot's key, the owner's model choice, and the cost recorded ----------
const USAGE = [];
function setUpAi() {
    try { const mod = require("@anthropic-ai/sdk"); global.window.__anthropicSdk = mod.default || mod.Anthropic || mod; } catch (e) { console.warn("Claude SDK not installed: emails go without AI."); }
    let settings;
    global.window.aiModels = {
        modelFor: async id => { if (settings === undefined) settings = LOCAL >= 0 ? null : await spReadJson("/" + AIM.SETTINGS_FILE).catch(() => null); return AIM.pick(settings, id); },
        usd: AIM.usd,
        // Recorded under the robot's own key row in the AI model window (tradeAcRobot / overdueAcRobot). Only a run that
        // goes to the owner alone, or sends nothing, is a test; a real send started by hand is not (Faik, 2026-12-10).
        log: row => { const u = row.usage || {}; USAGE.push({ ts: new Date().toISOString(), by: "morning robot", tool: row.tool, key: row.key + "Robot", model: row.model,
            tin: (u.input_tokens || 0) + (u.cache_read_input_tokens || 0) + (u.cache_creation_input_tokens || 0), tout: u.output_tokens || 0,
            usd: Math.round((row.usd || 0) * 1e6) / 1e6, what: "Robot email: " + row.what + (OWNER_ONLY ? " (test run, to the owner only)" : DRY ? " (dry run, nothing sent)" : BY_HAND ? " (sent by hand)" : ""), test: OWNER_ONLY || DRY }); },
    };
}
async function saveUsage() {
    if (!USAGE.length) return;
    try {
        const p = "/" + AIM.USAGE_DIR + "/" + AIM.ROBOT_USAGE, cur = (await spReadJson(p)) || {};
        await spWriteJson(p, { rows: USAGE.splice(0).reverse().concat(Array.isArray(cur.rows) ? cur.rows : []).slice(0, 4000) });
    } catch (e) { console.warn("AI cost record not saved: " + e.message); }
}

// ---------- sending ----------
const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
async function send(mail) {
    const R = l => l.map(a => ({ emailAddress: { address: a } }));
    let to = mail.to, cc = mail.cc || [], subject = mail.subject;
    if (OWNER_ONLY) { subject = "[TEST] " + subject; console.log("  owner-only test: would go To " + to.join(", ") + (cc.length ? " · CC " + cc.join(", ") : "")); to = [OWNER]; cc = []; }
    const bytes = mail.files.reduce((s, f) => s + f.b64.length, 0) + mail.html.length;
    console.log("  \"" + subject + "\" · " + mail.files.length + " attachment(s) · " + (bytes / 1048576).toFixed(2) + " MB");
    if (bytes > 3.4 * 1048576) throw new Error("The email is too heavy for one send (" + (bytes / 1048576).toFixed(1) + " MB). Nothing was sent.");
    if (DRY) { console.log("  DRY RUN: nothing sent."); return false; }
    const message = { subject, body: { contentType: "HTML", content: mail.html }, toRecipients: R(to), ccRecipients: R(cc.filter(a => !to.some(t => t.toLowerCase() === a.toLowerCase()))),
        attachments: mail.files.map(f => ({ "@odata.type": "#microsoft.graph.fileAttachment", name: f.name, contentType: XLSX_TYPE, contentBytes: f.b64 })) };
    if (mail.replyTo) message.replyTo = R([mail.replyTo]);
    const r = await graph("/me/sendMail", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ message, saveToSentItems: true }) });
    if (r.status !== 202) throw new Error("sendMail → HTTP " + r.status + ": " + (await r.text()).slice(0, 400));
    console.log("  sent to " + to.length + " + " + cc.length + " cc.");
    return true;
}
const b64 = wb => global.XLSX.write(wb, { type: "base64", bookType: "xlsx" });

// ---------- 1. Trade A/C 2420 ----------
async function tradeEmail() {
    console.log("Trade A/C 2420:");
    if (!process.env.TRADE_AC_API_KEY) throw new Error("The TRADE_AC_API_KEY secret is not set: the summary cannot be written.");
    const T = global.window.tradeAc;
    await T.reload();
    const M = T.state.model;
    if (!M) throw new Error("The account could not be read from Wiise: " + (T.state.err || "no reason given"));
    const a = await T.ai.ask(M);
    const chk = T.ai.checkOf(M, a.out);
    console.log("  balance " + fmtMoneyFull(M.balance) + " · summary by " + a.model + " · US$" + (a.usd || 0).toFixed(3));
    return send({ subject: T.ai.subjectOf(M), html: T.ai.emailDoc(T.ai.summaryHtml(M, a.out, chk, T.state.at, COL)), to: [global.window.overdueAc.AR_MAIL], cc: [OWNER],      // the owner is copied in (Faik, 2026-12-10)
        files: [{ name: T.ai.xlsxName(M), b64: b64(T.ai.workbookOf(M)) }] });
}

// ---------- 2. Overdue Accounts ----------
const addDays = (iso, n) => { const d = new Date(iso + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
// Christmas shutdown (Faik, 2026-12-10): the business closes at noon on Wed 23 Dec 2026 and reopens Mon 4 Jan 2027.
// No accounts email goes on a shutdown day, and a hold date that would land in it moves to the reopening day.
// Since 2026-12-15 (Faik) the dates come from the "Xmas Closure" sheet of the budget workbooks on SharePoint, the same
// sheet the sales tool and the Daily Snapshot email read (loadClosures below, run before anything is decided). The
// entry here is only the safety net for the first year, should the sheet not be readable.
const SHUTDOWNS = [["2026-12-24", "2027-01-03"]];
// Reads every workbook in the Sales Budgets-Targets folder with the tool's own closure-sheet reader (cut out of
// index.html, so the sheet is understood exactly as the tool understands it) and adds each closure to SHUTDOWNS as
// [day after Closed, day before Open]. Any failure leaves SHUTDOWNS as it is and the emails carry on.
async function loadClosures() {
    try {
        const a = indexHtml.indexOf("// A date cell of the closure sheet"), b = indexHtml.indexOf("// \"Christmas closure 24 Dec to 3 Jan\"");
        if (a < 0 || b < a) throw new Error("the closure-sheet reader was not found in index.html");
        const XLSX = require("xlsx");
        const localISO = d => d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
        const parseClosureRows = new Function("XLSX", "localISO", indexHtml.slice(a, b) + "\nreturn parseClosureRows;")(XLSX, localISO);
        const folder = "/Sales Budgets-Targets";                       // SP_TARGETS_FOLDER in index.html
        const lr = await graph(await spItem(folder) + ":/children?$select=name,file&$top=200");
        if (!lr.ok) throw new Error("folder listing → HTTP " + lr.status);
        const files = ((await lr.json()).value || []).filter(f => f.file && /\.xls[xm]?$/i.test(f.name) && !/^~\$/.test(f.name));
        let found = 0;
        for (const f of files) {
            const r = await graph(await spItem(folder + "/" + f.name) + ":/content");
            if (!r.ok) continue;
            const wb = XLSX.read(Buffer.from(await r.arrayBuffer()), { type: "buffer" });
            for (const sn of wb.SheetNames) {
                if (!/closure|shutdown|xmas|christmas/i.test(sn) || !wb.Sheets[sn] || !wb.Sheets[sn]["!ref"]) continue;
                for (const c of parseClosureRows(XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null }))) {
                    const first = addDays(c.closed, 1), last = addDays(c.open, -1);
                    if (last < first || addDays(c.closed, 92) < c.open) continue;
                    found++;
                    if (!SHUTDOWNS.some(x => x[0] === first && x[1] === last)) SHUTDOWNS.push([first, last]);
                }
            }
        }
        console.log("Christmas closures read from the budget workbooks: " + found + " (" + files.length + " workbook(s)).");
    } catch (e) { console.warn("Closure sheet not read (" + (e.message || e) + "): using the dates written in the robot."); }
}
const dayOff = iso => { const w = new Date(iso + "T12:00:00Z").getUTCDay(); return w === 0 || w === 6 || HOLIDAYS.has(iso) || SHUTDOWNS.some(r => iso >= r[0] && iso <= r[1]); };
const roll = iso => { while (dayOff(iso)) iso = addDays(iso, 1); return iso; };
// Pure: what today's emails cover, and what the log looks like once they have gone. Nothing is read or sent here.
function overduePlan(M, logIn, paused = BLOCK_PAUSED) {
    const today = M.today, log = { started: (logIn && logIn.started) || "", accounts: Object.assign({}, logIn && logIn.accounts), sent: ((logIn && logIn.sent) || []).slice(-400) };
    const first = !log.started, by = new Map(M.accounts.map(a => [a.no, a]));
    const live = a => a && a.oldest && (a.stage === "warn" || a.stage === "hold");
    // An entry belongs to one run of overdue invoices. When the account is paid up, or its oldest unpaid invoice is a
    // later one than the one it was warned about, the entry is dropped and the account starts again from a warning.
    for (const no of Object.keys(log.accounts)) { const a = by.get(no), e = log.accounts[no]; if (!a || !a.oldest || a.stage === "skip" || a.oldest.due > e.due) delete log.accounts[no]; }
    const warn = [], info = [], hold = [];
    for (const a of M.accounts) {
        const e = log.accounts[a.no];
        if (!e && live(a)) {
            if (first && a.stage === "hold") { info.push(a); log.accounts[a.no] = { due: a.oldest.due, info: today }; }
            else { const holdDue = roll(addDays(today, HOLD_DAYS)); a.holdDay = holdDue; warn.push(a); log.accounts[a.no] = { due: a.oldest.due, warned: today, holdDue }; }
        } else if (e && e.warned && !e.held && !e.paused && today >= e.holdDue && a.oldest) {
            // While blocking is paused the account is marked "paused", not "held": it reached day 45 and was NOT blocked,
            // and it is never blocked later by the robot, also not after blocking is switched back on.
            a.holdDay = today; hold.push(a); if (paused) e.paused = today; else e.held = today;
        }
    }
    log.started = log.started || today;
    return { first, warn, info, hold, log };
}
async function overdueMails(M, plan) {
    const O = global.window.overdueAc, mails = [];
    const one = async (kind, list, isInfo) => {
        if (!list.length) return;
        const mm = O.mailOf(M, kind, list); mm.info = !!isInfo;
        let notes = null;
        if (process.env.OVERDUE_API_KEY && global.window.__anthropicSdk) try { notes = (await O.ai.ask(M, mm)).notes; } catch (e) { console.warn("  AI notes not written (" + e.message + "): the email goes without them."); }
        const subject = isInfo ? O.subjectOf(M, mm).replace(/45 Days · Now On Hold/i, "Past 45 Days") : O.subjectOf(M, mm);
        mails.push({ kind: kind + (isInfo ? " info" : ""), n: mm.n, total: mm.total, subject, html: O.emailDoc(O.mailHtml(M, mm, notes, COL)),
            // Daniel Wood (DW) is always on the To line, whether or not he has an account in the email (Faik, 2026-12-10).
            to: [...new Set(mm.to.concat((M.sp("DW") || {}).email || []))], cc: [OWNER, O.AR_MAIL], replyTo: O.AR_MAIL, noMail: mm.noMail.map(g => g.code || "(no code)"),
            files: O.workbooksOf(M, mm).map(w => ({ name: isInfo ? w.name.replace("45 days", "past 45 days") : w.name, b64: b64(w.wb) })) });
    };
    await one("40", plan.warn, false);
    // Accounts already past 45 days on the first run are left out of every email (Faik, 2026-12-10). They are still
    // noted in the log, so the robot never warns or blocks them; accounts receivable deals with them by hand.
    // Blocking paused (Faik, 2026-12-14): the 45-day email still goes, worded "Past 45 Days / accounts receivable is
    // reviewing", because nothing is put on hold by the robot.
    await one("45", plan.hold, BLOCK_PAUSED);
    return mails;
}
// Day 45: Blocked = All on the customer card, through the same customers page the tab reads. Only for the accounts
// in today's 45-day on-hold email. Unblocking is done by hand, never here. Returns the accounts it could not set.
async function blockAccounts(list) {
    if (!list.length) return [];
    if (BLOCK_PAUSED) { console.log("  Blocking is PAUSED (OVERDUE_BLOCK_LIVE is not \"true\"): nothing written to Wiise. Reached day 45, not blocked: " + list.map(a => a.no).join(", ")); return []; }
    if (OWNER_ONLY || DRY) { console.log("  Blocked = All NOT written (test run): would be set for " + list.map(a => a.no).join(", ")); return []; }
    const base = F.BC_API_URL + "/companies(" + (await F.bcGetCompanyId()) + ")/customers", failed = [];
    for (const a of list) {
        try {
            const H = { Authorization: "Bearer " + await global.bcGetToken() };
            const r = await fetch(base + "?$filter=" + encodeURIComponent("number eq '" + a.no.replace(/'/g, "''") + "'") + "&$select=id,number,blocked", { headers: H });
            const c = r.ok ? ((await r.json()).value || [])[0] : null;
            if (!c || c.number !== a.no) throw new Error("customer not found (HTTP " + r.status + ")");
            if (c.blocked === "All") { console.log("  " + a.no + " was already Blocked = All."); continue; }
            const p = await fetch(base + "(" + c.id + ")", { method: "PATCH", headers: Object.assign({ "Content-Type": "application/json", "If-Match": c["@odata.etag"] || "*" }, H), body: JSON.stringify({ blocked: "All" }) });
            if (!p.ok) throw new Error("HTTP " + p.status + " " + (await p.text()).slice(0, 200));
            console.log("  " + a.no + " set to Blocked = All (was \"" + String(c.blocked || "").replace(/_x0020_/g, " ").trim() + "\").");
        } catch (e) { failed.push(a.no); console.error("  " + a.no + " could not be blocked: " + (e && e.message || e)); }
    }
    return failed;
}
async function overdueEmail() {
    console.log("Overdue Accounts:");
    const O = global.window.overdueAc;
    await O.reload();
    const M = O.state.model;
    if (!M) throw new Error("The accounts could not be read from Wiise: " + (O.state.err || "no reason given"));
    const plan = overduePlan(M, await spReadJson(LOG_FILE));
    console.log("  " + M.accounts.length + " accounts with an overdue balance · " + (plan.first ? "FIRST RUN · " : "") + plan.warn.length + " to warn · " + plan.info.length + " already past 45 days (left out) · " + plan.hold.length + " to put on hold");
    const mails = await overdueMails(M, plan);
    if (!mails.length) { console.log("  nothing to send today."); return false; }
    const notBlocked = await blockAccounts(plan.hold);      // before the email that says they are on hold
    let sent = false;
    for (const m of mails) { if (m.noMail.length) console.log("  no email address for: " + m.noMail.join(", ")); sent = (await send(m)) || sent; }
    if (notBlocked.length) { process.exitCode = 1; console.error("  BLOCKED = ALL NOT SET for " + notBlocked.join(", ") + ": set it by hand on the customer card."); }
    if (sent && !OWNER_ONLY) {
        for (const m of mails) plan.log.sent.push({ date: M.today, kind: m.kind, accounts: m.n, total: m.total });
        await spWriteJson(LOG_FILE, plan.log);
        console.log("  log saved (" + Object.keys(plan.log.accounts).length + " accounts on it).");
    }
    return sent;
}

// ---------- run ----------
function melbourneNow() {
    const parts = new Intl.DateTimeFormat("en-AU", { timeZone: "Australia/Melbourne", year: "numeric", month: "2-digit", day: "2-digit", weekday: "short", hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(new Date());
    const g = t => parts.find(x => x.type === t).value;
    return { date: g("year") + "-" + g("month") + "-" + g("day"), weekday: g("weekday"), minutes: (parseInt(g("hour"), 10) % 24) * 60 + parseInt(g("minute"), 10) };
}
function loadTabs() {
    global.XLSX = require("xlsx");
    for (const f of ["trade-account.js", "overdue-accounts.js"]) (0, eval)(fs.readFileSync(path.join(REPO, f), "utf8"));
    if (!global.window.tradeAc || !global.window.overdueAc) throw new Error("The tab files did not load.");
}
async function main() {
    if (LOCAL >= 0) {       // layout and rule test on a file of made-up ledger rows
        const raw = JSON.parse(fs.readFileSync(process.argv[LOCAL + 1], "utf8")), logArg = process.argv[LOCAL + 2], out = process.argv[LOCAL + 3], today = process.argv[LOCAL + 4];
        setUpAi(); loadTabs();
        const O = global.window.overdueAc, M = O.build(raw, today || melbourneNow().date, HOLIDAYS);
        const plan = overduePlan(M, logArg && logArg !== "-" ? JSON.parse(fs.readFileSync(logArg, "utf8")) : null);
        const mails = await overdueMails(M, plan);
        console.log((plan.first ? "FIRST RUN · " : "") + "warn " + plan.warn.map(a => a.no + "→" + a.holdDay).join(",") + " | info " + plan.info.map(a => a.no).join(",") + " | hold " + plan.hold.map(a => a.no).join(","));
        mails.forEach((m, i) => { fs.writeFileSync(out + "-" + (i + 1) + ".html", m.html); console.log(m.kind + ": " + m.subject + " | To " + m.to.join(", ") + " | CC " + m.cc.join(", ") + " | " + m.files.map(f => f.name).join("; ")); });
        fs.writeFileSync(out + "-log.json", JSON.stringify(plan.log, null, 1));
        return;
    }
    for (const k of ["BC_TENANT", "BC_CLIENT_ID", "BC_REFRESH_TOKEN"]) if (!process.env[k]) throw new Error("Missing env " + k);
    F = require(path.join(REPO, "bc-fetchers.js"));
    for (const k of ["BC_ODATA_URL", "BC_API_URL", "bcFetchAll", "bcGetCompanyInternalName", "bcGetCompanyId", "bcGetODataMetadata", "bcFindField"]) global[k] = F[k];
    const mel = melbourneNow();
    await loadClosures();
    let doTrade = WHICH !== "overdue", doOverdue = WHICH !== "trade", note = null;
    if (!BY_HAND) {
        // Started by the Daily Snapshot workflow finishing = the morning Trade A/C email; started by the clock (the
        // outside timer or GitHub's schedule) = the 1 PM overdue emails.
        const morning = EVENT === "workflow_run";
        doTrade = morning && flag(process.env.TRADE_AC_EMAIL_LIVE); doOverdue = !morning && flag(process.env.OVERDUE_EMAILS_LIVE);
        if (!doTrade && !doOverdue) { console.log("Not switched on (repository variable " + (morning ? "TRADE_AC_EMAIL_LIVE" : "OVERDUE_EMAILS_LIVE") + " is not \"true\"): nothing to do."); return; }
        if (dayOff(mel.date)) { console.log("Not a working day in Melbourne: no emails."); return; }
        if (doOverdue && (mel.minutes < OVERDUE_FROM || mel.minutes >= OVERDUE_TO)) { console.log("Not 1 PM in Melbourne yet (or past 6 PM): nothing to do."); return; }
        if (doTrade && mel.minutes >= TRADE_TO) { console.log("Past noon in Melbourne: the Trade A/C email only goes in the morning, nothing to do."); return; }
        const daily = doTrade ? await spReadJson(DAILY_NOTE) : null;
        if (doTrade && (!daily || daily.date !== mel.date)) { console.log("Today's Daily Snapshot email has not gone out yet: waiting for a later run."); return; }
        note = await spReadJson(SENT_NOTE); if (!note || note.date !== mel.date) note = { date: mel.date };
        doTrade = doTrade && !note.trade; doOverdue = doOverdue && !note.overdue;
        if (!doTrade && !doOverdue) { console.log("Already done today: nothing to do."); return; }
        const wait = doTrade ? new Date(daily.sentAtUtc || 0).getTime() + WAIT_AFTER_DAILY_MS - Date.now() : 0;
        if (wait > 0 && wait <= WAIT_AFTER_DAILY_MS) { console.log("Waiting " + Math.round(wait / 1000) + " s so the email follows the Daily Snapshot by 5 minutes."); await sleep(wait); }
    }
    setUpAi(); loadTabs();
    const failed = [];
    const run = async (name, on, f) => {
        if (!on) return;
        try { await f(); if (note && !DRY) { note[name] = new Date().toISOString(); await spWriteJson(SENT_NOTE, note); } }
        catch (e) { failed.push(name); console.error(name.toUpperCase() + " EMAIL FAILED: " + (e && e.message || e)); }
    };
    // The automatic Trade A/C email: if it does not go, one more try 5 minutes later, then nothing more that day
    // (Faik, 2026-12-11). The day is marked as given up so later starts leave it alone.
    const tradeWithRetry = async () => {
        try { return await tradeEmail(); }
        catch (e) {
            if (!note) throw e;
            console.error("TRADE EMAIL FAILED: " + (e && e.message || e) + " · trying once more in 5 minutes.");
            await sleep(TRADE_RETRY_MS);
            try { return await tradeEmail(); }
            catch (e2) {
                if (!DRY) { try { note.trade = "gave up " + new Date().toISOString(); await spWriteJson(SENT_NOTE, note); } catch (e3) { console.error("  the give-up note could not be saved: " + (e3 && e3.message || e3)); } }
                throw e2;
            }
        }
    };
    await run("trade", doTrade, tradeWithRetry);
    await run("overdue", doOverdue, overdueEmail);
    await saveUsage();
    if (failed.length) process.exitCode = 1;
}
if (require.main === module) main().catch(e => { console.error("ACCOUNTS EMAILS FAILED: " + (e && e.stack || e)); process.exit(1); });
module.exports = { overduePlan };
