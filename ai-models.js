/* ============================================================
   ai-models.js: which Claude model each AI part of the tool uses
   (Faik, 2026-12-10).

   One small file on SharePoint says it:
       <sales-tool folder>/ai-settings.json
       { "models": { "orderInbox": "claude-opus-5-5", "aiBot": "...",
                     "tradeAc": "...", "dailyEmail": "..." },
         "updatedAt": "...", "updatedBy": "..." }
   Staff can read that folder but not write to it, so only the owner can
   switch. Every AI part reads the file just before it calls Claude:
       Order Inbox, AI Bot, Trade A/C   in the browser, through fresh()
       the morning email                in scripts/daily-email.js
   If the file is missing or cannot be read, everything runs on
   Opus 5.5, as before this file existed.

   The owner's window (round "AI" button under the ? in the page header,
   shown to the owner only): the keys by name and where each one lives,
   the model switch per part, this month's cost, a History per key, and
   a Test for the Daily Snapshot dot points and the Trade A/C summary
   (Opus 5.5, Fable 5.2 or both side by side; nothing is emailed and
   the live model is not changed by a test).

   NO KEY IS EVER IN THIS FILE. Keys live in Cloudflare (the two
   relays), in GitHub (the morning email) and in the owner's own
   browser (Trade A/C key, test key).

   Cost records: Order Inbox and AI Bot keep their own histories; calls
   made straight from the browser (Trade A/C, tests) are written to
   <sales-tool folder>/ai-usage/<sign-in email>.json, the morning
   robot's to ai-usage/daily-email.json.

   Loaded by the Sales Tool and by Order Desk (a straight copy there;
   Order Desk has no button, it only follows the setting). The top part
   is also read by Node (the morning robot) for the model list and prices.
   ============================================================ */
(function (root, factory) {
    const core = factory();
    if (typeof module === "object" && module.exports) module.exports = core;
    else { root.aiModels = core; if (typeof document !== "undefined") core._browser(root); }
})(typeof self !== "undefined" ? self : this, function () {
    "use strict";

    const DEFAULT = "claude-opus-5-5";
    // US$ per million tokens: fresh input, output, input read back from the cache, input written to the cache.
    const MODELS = [
        { id: "claude-opus-5-5", name: "Opus 5.5", price: { in: 4, out: 20, read: 0.2, write: 5 } },
        { id: "claude-fable-5-2", name: "Fable 5.2", price: { in: 8, out: 40, read: 0.2, write: 10 } },
    ];
    // Models the owner cannot choose, but that may still answer (the API can fall back to another one).
    const OTHER_PRICES = { "claude-opus-5": { in: 5, out: 25, read: 0.5, write: 6.25 }, "claude-sonnet-5-5": { in: 2, out: 10, read: 0.1, write: 2.5 }, "claude-sonnet-5": { in: 2, out: 10, read: 0.2, write: 2.5 }, "claude-fable-5-1": { in: 10, out: 50, read: 0.25, write: 12.5 } };
    const SETTINGS_FILE = "ai-settings.json", USAGE_DIR = "ai-usage", ROBOT_USAGE = "daily-email.json";
    // The parts of the tool that call Claude, and the key each one uses (names as in the Claude Console).
    const TOOLS = [
        { id: "orderInbox", name: "Order Inbox", key: "order-inbox-relay", where: "Cloudflare worker order-inbox-ai", relay: "https://order-inbox-ai.gym-tracker-ai.workers.dev" },
        { id: "aiBot", name: "AI Bot", key: "ai-bot-relay", where: "Cloudflare worker ai-bot-relay", relay: "https://ai-bot-relay.gym-tracker-ai.workers.dev" },
        { id: "tradeAc", name: "Trade A/C 2420 summary", key: "trade-ac-2420", where: "Your browser (pasted in the Trade A/C tab)", test: true },
        { id: "overdueAc", name: "Overdue Accounts email notes", key: "overdue-accounts", where: "Your browser (pasted in the Overdue Accounts tab)", test: true },
        { id: "dailyEmail", name: "Daily Snapshot email", key: "sales-daily-email", where: "GitHub secret (morning robot)", test: true },
    ];
    const modelOf = id => MODELS.find(m => m.id === id) || null;
    const valid = id => !!modelOf(id);
    const nameOf = id => { const m = modelOf(id) || MODELS.find(x => String(id || "").indexOf(x.id) === 0); return m ? m.name : String(id || "").replace(/^claude-/, ""); };
    const priceOf = id => { const s = String(id || ""); const m = MODELS.find(x => s.indexOf(x.id) === 0); if (m) return m.price; const k = Object.keys(OTHER_PRICES).sort((a, b) => b.length - a.length).find(x => s.indexOf(x) === 0); return k ? OTHER_PRICES[k] : MODELS[MODELS.length - 1].price; };   // unknown model: the dearest price, so a cost is never understated
    // What one answer cost, from the token counts the API reports with it.
    function usd(model, u) {
        u = u || {}; const p = priceOf(model);
        return ((u.input_tokens || 0) * p.in + (u.cache_read_input_tokens || 0) * p.read + (u.cache_creation_input_tokens || 0) * p.write + (u.output_tokens || 0) * p.out) / 1e6;
    }
    // The model a settings file names for a part; the default when it names none (or something not on the list).
    const pick = (settings, tool) => { const v = settings && settings.models && settings.models[tool]; return valid(v) ? v : DEFAULT; };

    const core = { DEFAULT, MODELS, TOOLS, SETTINGS_FILE, USAGE_DIR, ROBOT_USAGE, valid, nameOf, usd, pick };

    // ------------------------------------------------------------------
    // Browser part
    // ------------------------------------------------------------------
    core._browser = function (win) {
        const G = "https://graph.microsoft.com/v1.0";
        const TKEY = "bcstAiTestKey", TRADE_KEY = "bcstTradeAcAiKey", OVERDUE_KEY = "bcstOverdueAiKey";
        const RELAY_LIVE = "2026-12-08T05:14:05";     // Order Inbox reads before this used the old browser key "order-inbox"
        const ST = { set: null, at: 0, failAt: 0, busy: null, err: "" };
        const esc = s => escapeHtml(s == null ? "" : String(s));
        const me = () => { try { return String(currentSignInName() || "").toLowerCase(); } catch (e) { return ""; } };
        const signedIn = () => !!me();
        const isOwner = () => { try { return signedIn() && me() === RESTRICTED_NAV_OWNER; } catch (e) { return false; } };
        const ls = k => { try { return localStorage.getItem(k) || ""; } catch (e) { return ""; } };

        // ---- SharePoint (Graph), as the signed-in person ----
        async function token(ask) {
            if (typeof initMsal === "function") initMsal();
            const acc = (typeof bcMsalInstance !== "undefined" && bcMsalInstance) ? bcMsalInstance.getAllAccounts()[0] : null;
            if (!acc) throw new Error("Sign in first.");
            try { return (await bcMsalInstance.acquireTokenSilent({ scopes: GRAPH_SCOPES, account: acc })).accessToken; }
            catch (e) { if (!ask) throw new Error("SharePoint sign-in needs refreshing."); }
            return (await bcMsalInstance.acquireTokenPopup({ scopes: GRAPH_SCOPES, account: acc })).accessToken;
        }
        async function sp(ask) { const t = await token(ask); return { H: { Authorization: "Bearer " + t }, drive: await spDriveId(t) }; }
        const at = (c, p) => G + "/drives/" + c.drive + "/root:/" + spEncPath(SP_CONFIG.folder + "/" + p);
        async function getJson(c, p, signal) {
            const r = await fetch(at(c, p) + ":/content", { headers: c.H, cache: "no-store", signal: signal });
            if (r.status === 404) return null;
            if (!r.ok) throw new Error("SharePoint answered " + r.status);
            try { return await r.json(); } catch (e) { return null; }
        }
        async function putJson(c, p, obj) {
            const send = () => fetch(at(c, p) + ":/content", { method: "PUT", headers: Object.assign({ "Content-Type": "application/json" }, c.H), body: JSON.stringify(obj) });
            let w = await send();
            if ((w.status === 404 || w.status === 409) && p.indexOf("/") > 0) {      // first use: make the folder, then try once more
                await fetch(G + "/drives/" + c.drive + "/root:/" + spEncPath(SP_CONFIG.folder) + ":/children", { method: "POST", headers: Object.assign({ "Content-Type": "application/json" }, c.H), body: JSON.stringify({ name: p.split("/")[0], folder: {}, "@microsoft.graph.conflictBehavior": "fail" }) });
                w = await send();
            }
            if (!w.ok) throw new Error("SharePoint did not save it (" + w.status + ")");
        }
        async function names(c, dir) {
            const r = await fetch(at(c, dir) + ":/children?$select=name,file&$top=200", { headers: c.H, cache: "no-store" });
            if (r.status === 404) return [];
            if (!r.ok) throw new Error("SharePoint answered " + r.status);
            return ((await r.json()).value || []).filter(x => x.file && /\.json$/i.test(x.name)).map(x => x.name);
        }

        // ---- the setting ----
        const model = tool => pick(ST.set, tool);
        // Reads the settings file again unless it was read in the last maxAgeSec seconds. Never throws and never
        // holds an AI call up for long: on any trouble the last known setting (or Opus 5.5) stays in force.
        function fresh(maxAgeSec) {
            if (!signedIn()) return Promise.resolve();
            const now = Date.now();
            if (now - ST.at < (maxAgeSec == null ? 20 : maxAgeSec) * 1000 || now - ST.failAt < 60000) return Promise.resolve();
            if (ST.busy) return ST.busy;
            return (ST.busy = (async () => {
                const ac = typeof AbortController !== "undefined" ? new AbortController() : null, tm = ac ? setTimeout(() => ac.abort(), 6000) : 0;
                try { const c = await sp(false); ST.set = await getJson(c, SETTINGS_FILE, ac ? ac.signal : undefined); ST.at = Date.now(); ST.err = ""; }
                catch (e) { ST.failAt = Date.now(); ST.err = String((e && e.message) || e); console.warn("[AI models] setting not read, keeping " + (ST.set ? "the last one" : "Opus 5.5") + ":", ST.err); }
                finally { clearTimeout(tm); ST.busy = null; }
            })());
        }
        // The model for a part, after a fresh look at the file. What the tabs call just before each AI call.
        async function modelFor(tool) { await fresh(); return model(tool); }
        async function save(tool, id) {
            if (!isOwner()) throw new Error("Only the owner can change the model.");
            if (!valid(id) || !TOOLS.some(t => t.id === tool)) throw new Error("Not a model on the list.");
            const c = await sp(true), cur = (await getJson(c, SETTINGS_FILE)) || {}, models = {};
            TOOLS.forEach(t => { models[t.id] = t.id === tool ? id : pick(cur, t.id); });
            const obj = { models: models, updatedAt: new Date().toISOString(), updatedBy: me(), note: "Written by the AI model window in the Sales Analytics tool. Values allowed: " + MODELS.map(m => m.id).join(", ") + "." };
            await putJson(c, SETTINGS_FILE, obj);
            ST.set = obj; ST.at = Date.now(); ST.failAt = 0;
        }

        // ---- cost records for calls made straight from the browser ----
        const Q = []; let flushing = null;
        async function flush() {
            while (Q.length) {
                const rows = Q.splice(0).reverse();
                try {
                    const c = await sp(false), file = USAGE_DIR + "/" + me() + ".json", cur = (await getJson(c, file)) || {};
                    await putJson(c, file, { rows: rows.concat(Array.isArray(cur.rows) ? cur.rows : []).slice(0, 4000) });
                } catch (e) { console.warn("[AI models] cost record not saved:", e); }
            }
        }
        // row: { tool, key, model, usage, usd, what, test }
        function log(row) {
            if (!signedIn() || !row) return;
            const u = row.usage || {};
            Q.push({ ts: new Date().toISOString(), by: me(), tool: row.tool, key: row.key || row.tool, model: row.model || "", tin: (u.input_tokens || 0) + (u.cache_read_input_tokens || 0) + (u.cache_creation_input_tokens || 0), tout: u.output_tokens || 0,
                usd: Math.round((row.usd == null ? usd(row.model, u) : row.usd) * 1e6) / 1e6, what: String(row.what || "").slice(0, 160), test: !!row.test });
            if (!flushing) flushing = flush().then(() => { flushing = null; if (Q.length) log.again(); });
        }
        log.again = () => { if (!flushing && Q.length) flushing = flush().then(() => { flushing = null; if (Q.length) log.again(); }); };

        Object.assign(core, { model, fresh, modelFor, save, log, state: ST });

        // ==================================================================
        // The owner's window
        // ==================================================================
        // The accounts robot (scripts/accounts-emails.js) has its own two keys in GitHub. Each gets its own row, right under
        // the tab it writes for; it has no model of its own (it runs the model picked for that tab). Faik, 2026-12-10.
        const ROBOT_KEYS = { tradeAc: { id: "tradeAcRobot", name: "Trade A/C 2420 (robot)", key: "trade-ac-2420-robot", where: "GitHub secret (accounts robot, every working morning)", same: "tradeAc" },
            overdueAc: { id: "overdueAcRobot", name: "Overdue Accounts (robot)", key: "overdue-accounts-robot", where: "GitHub secret (accounts robot, 1 PM on overdue days)", same: "overdueAc" } };
        const KEYS = [].concat.apply([], TOOLS.map(t => [{ id: t.id, tool: t }].concat(ROBOT_KEYS[t.id] || []))).concat([{ id: "test", name: "Test key", key: "sales-tool-test-browser", where: "Your browser (the \"AI: my test key\" switch)" }]);
        const UI = { open: false, sort: { main: null, hist: { col: "ts", dir: -1 } }, hist: null, histErr: "", histBusy: false, relay: {}, pane: null, msg: {}, keyEdit: false, keyMsg: "", range: { kind: "month", from: "", to: "" } };
        const month = () => new Date().toISOString().slice(0, 7);      // calendar month, UTC, as the Claude Console counts
        const money = n => "US$" + (n || 0).toFixed(n > 0 && n < 0.995 ? 3 : 2);
        const when = ts => { const d = new Date(ts); return isNaN(d) ? String(ts || "") : d.toLocaleString("en-AU", { day: "numeric", month: "short", year: "numeric", hour: "numeric", minute: "2-digit" }); };
        const who = s => String(s || "").split("@")[0];

        // Every recorded AI call the signed-in owner can see, as { ts, key, model, usd, who, what, test }.
        async function loadHistory() {
            if (UI.histBusy) return;
            UI.histBusy = true; UI.histErr = ""; draw();
            try {
                const c = await sp(true), rows = [];
                const dir = async (d, map) => { const list = await names(c, d); await Promise.all(list.map(async n => { const j = await getJson(c, d + "/" + n); ((j && j.rows) || []).forEach(r => { const x = r && map(r, n.replace(/\.json$/i, "")); if (x && x.ts) rows.push(x); }); })); };
                await Promise.all([
                    dir("order-inbox-history", (r, n) => r.demo ? null : { ts: r.ts, key: r.testKey ? "test" : String(r.ts) < RELAY_LIVE ? "old" : "orderInbox", model: r.model || DEFAULT, usd: +r.usd || 0, who: r.by || n,
                        what: ["Order Inbox", r.cust || r.from || r.subject || "", r.so ? "order " + r.so : r.state === "failed" ? "read failed" : "read, no order yet", r.reads > 1 ? r.reads + " reads" : ""].filter(Boolean).join(" · "), test: !!r.testKey }),
                    dir("ai-bot-history", (r, n) => ({ ts: r.at, key: r.key === "test" ? "test" : "aiBot", model: r.model || DEFAULT, usd: +r.usd || 0, who: r.by || n,
                        what: ["AI Bot", (r.custNo || "") + (r.custName ? " " + r.custName : ""), r.order ? "order " + r.order : r.quote ? "quote " + r.quote : "", (r.calls || 0) + " AI calls"].filter(Boolean).join(" · "), test: r.key === "test" })),
                    // the accounts robot's first records (10 Dec 2026) were written under the tab's key name: show them on the robot's row
                    dir(USAGE_DIR, (r, n) => ({ ts: r.ts, key: r.by === "morning robot" && ROBOT_KEYS[r.key] ? ROBOT_KEYS[r.key].id : r.key, model: r.model || DEFAULT, usd: +r.usd || 0, who: r.by || n, what: r.what || "", test: !!r.test })),
                ]);
                // One record needs a correction: the first real 40-day overdue email (10 Dec 2026, 3:31 pm Melbourne) was
                // started by hand and stored as a test before the robot told a real send from a test. It was not a test.
                rows.forEach(x => { if (x.key === "overdueAcRobot" && x.test && String(x.ts) >= "2026-12-10T04:28" && String(x.ts) < "2026-12-10T04:36") { x.test = false; x.what = x.what.replace("(run by hand)", "(sent by hand)"); } });
                UI.hist = rows.sort((a, b) => String(b.ts).localeCompare(String(a.ts)));
            } catch (e) { UI.histErr = String((e && e.message) || e); }
            UI.histBusy = false; draw();
        }
        // The two relays' own counters (what the workers have tallied this month), as a cross-check.
        async function loadRelays() {
            const kit = win.orderInbox && win.orderInbox.kit; if (!kit) return;
            await Promise.all(TOOLS.filter(t => t.relay).map(async t => {
                try { const r = await fetch(t.relay + "/usage", { headers: { "x-vicair-token": await kit.relayToken() } }); const j = await r.json(); UI.relay[t.id] = r.ok ? j : { error: (j.error || {}).message || "no answer" }; }
                catch (e) { UI.relay[t.id] = { error: "could not be reached" }; }
            }));
            draw();
        }
        const rowsOf = key => (UI.hist || []).filter(r => r.key === key);
        const sum = rows => rows.reduce((a, r) => a + (r.usd || 0), 0);
        // The period picked at the top right of the window (Faik, 2026-12-10). It filters the cost column and every
        // History list. Days are counted in the computer's own time (Melbourne).
        const RANGES = [["week", "This week"], ["month", "This month"], ["lastMonth", "Last month"], ["fy", "This financial year"], ["year", "This year"], ["all", "All time"], ["custom", "Custom dates"]];
        function rangeNow() {
            const k = UI.range.kind, n = new Date(), d0 = new Date(n.getFullYear(), n.getMonth(), n.getDate());
            if (k === "week") return [new Date(d0.getFullYear(), d0.getMonth(), d0.getDate() - ((d0.getDay() + 6) % 7)), null];      // from Monday
            if (k === "month") return [new Date(n.getFullYear(), n.getMonth(), 1), null];
            if (k === "lastMonth") return [new Date(n.getFullYear(), n.getMonth() - 1, 1), new Date(n.getFullYear(), n.getMonth(), 1)];
            if (k === "fy") return [new Date(n.getMonth() >= 6 ? n.getFullYear() : n.getFullYear() - 1, 6, 1), null];
            if (k === "year") return [new Date(n.getFullYear(), 0, 1), null];
            if (k === "custom") { const f = UI.range.from ? new Date(UI.range.from + "T00:00:00") : null, t = UI.range.to ? new Date(UI.range.to + "T00:00:00") : null; if (t) t.setDate(t.getDate() + 1); return [f, t]; }
            return [null, null];
        }
        const inRange = rows => { const r = rangeNow(); return rows.filter(x => { const t = new Date(x.ts); return !isNaN(t) && (!r[0] || t >= r[0]) && (!r[1] || t < r[1]); }); };
        const rangeLabel = () => UI.range.kind === "custom" ? "in the dates picked" : (RANGES.find(x => x[0] === UI.range.kind) || ["", ""])[1].toLowerCase();
        // Sortable headers: click a header to sort by it, click again to turn the order round (the arrow shows which way).
        const th = (t, c, label, num) => { const s = UI.sort[t], on = !!s && s.col === c; return "<th" + (num ? ' class="num"' : "") + ' data-aim="sort" data-t="' + t + '" data-c="' + c + '" style="cursor:pointer;user-select:none;white-space:nowrap;" title="Click to sort by this column; click again to turn the order round"' + (on ? ' aria-sort="' + (s.dir > 0 ? "ascending" : "descending") + '"' : "") + ">" + label + (on ? (s.dir > 0 ? " ▲" : " ▼") : "") + "</th>"; };
        const cmp = (a, b) => typeof a === "number" && typeof b === "number" ? a - b : String(a == null ? "" : a).localeCompare(String(b == null ? "" : b), undefined, { numeric: true, sensitivity: "base" });
        const sorted = (list, t, val) => { const s = UI.sort[t]; return s ? list.map((x, i) => [x, i]).sort((a, b) => cmp(val(a[0], s.col), val(b[0], s.col)) * s.dir || a[1] - b[1]).map(x => x[0]) : list; };
        const mainVal = (k, c) => c === "name" ? (k.tool ? k.tool.name : k.name) : c === "key" ? (k.tool ? k.tool.key : k.key) : c === "where" ? (k.tool ? k.tool.where : k.where) : c === "model" ? (k.tool ? nameOf(model(k.id)) : "") : sum(inRange(rowsOf(k.id)));
        const histVal = (r, c) => c === "ts" ? String(r.ts) : c === "who" ? who(r.who) : c === "what" ? r.what : c === "model" ? nameOf(r.model) : (r.usd || 0);

        // ---- tests ----
        function sdk() { const kit = win.orderInbox && win.orderInbox.kit; if (!kit) throw new Error("The AI library is not on this page."); return kit.sdk(); }
        const apiWhy = e => { const b = e && e.error; return String((b && b.error && b.error.message) || (e && e.message) || e).slice(0, 240); };
        async function testDaily(id) {
            const key = ls(TKEY);
            if (!key) throw new Error("No test key is saved in this browser. Set it on the Test key row above, then run the test again.");
            if (typeof dsSnapshotFigures !== "function" || !win.emailCommentary) throw new Error("The Daily Snapshot is not on this page.");
            if (!(state.invoices || []).length) throw new Error("No sales data is loaded yet. Load the data (or Fast lookup), then run the test again.");
            const C = win.emailCommentary;
            const figures = C.commentaryInput({ f: dsSnapshotFigures(), names: { branch: spBudgetNames("branch"), salesperson: spBudgetNames("salesperson") }, asOf: state.dataAsOf || "", today: localISO(new Date()) });
            const Anthropic = await sdk(), client = new Anthropic({ apiKey: key, dangerouslyAllowBrowser: true });
            let res;
            try { res = await client.beta.messages.create(C.request(id, C.COMMENTARY_SYSTEM, figures)); }
            catch (e) { throw new Error(Anthropic.AuthenticationError && e instanceof Anthropic.AuthenticationError ? "Claude did not accept the test key. Change it on the Test key row above." : "The AI did not answer: " + apiWhy(e)); }
            if (res.stop_reason === "refusal") throw new Error("The AI service declined to write the points.");
            const text = res.content.filter(b => b.type === "text").map(b => b.text).join("\n").trim(), cost = usd(res.model, res.usage);
            log({ tool: "dailyEmail", key: "test", model: res.model, usage: res.usage, usd: cost, what: "Test in the AI model window: Daily Snapshot dot points", test: true });
            const rich = p => esc(p).replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>").replace(/\*/g, "");
            return { model: res.model, usd: cost, html: '<ul class="aim-points">' + C.pointsOf(text).map(p => "<li>" + rich(p) + "</li>").join("") + "</ul>" };
        }
        async function testTrade(id) {
            const T = win.tradeAc && win.tradeAc.ai;
            if (!T || !T.test) throw new Error("The Trade A/C tab is not on this page.");
            return T.test(id);       // { model, usd, html }; it records its own cost
        }
        async function testOverdue(id) {
            const T = win.overdueAc && win.overdueAc.ai;
            if (!T || !T.test) throw new Error("The Overdue Accounts tab is not on this page.");
            return T.test(id);       // { model, usd, html }; it records its own cost
        }
        function runTest() {
            const p = UI.pane; if (!p || p.kind !== "test" || p.running) return;
            const ids = p.choice === "both" ? MODELS.map(m => m.id) : [p.choice];
            p.results = ids.map(id => ({ id: id, busy: true, t0: Date.now() })); p.running = true; draw();
            Promise.all(p.results.map(r => (p.tool === "dailyEmail" ? testDaily(r.id) : p.tool === "overdueAc" ? testOverdue(r.id) : testTrade(r.id))
                .then(x => Object.assign(r, x, { busy: false, secs: Math.round((Date.now() - r.t0) / 1000) }), e => Object.assign(r, { busy: false, err: String((e && e.message) || e) }))
                .then(() => { if (UI.pane === p) draw(); })))
                .then(() => { p.running = false; if (UI.pane === p) draw(); UI.hist = null; loadHistory(); });
        }

        // ---- drawing ----
        const CSS = "#aimWrap{position:fixed;inset:0;z-index:9000;background:rgba(0,0,0,.45);display:none;align-items:flex-start;justify-content:center;padding:3vh 2vw;}#aimWrap.on{display:flex;}"
            + "#aimCard{background:var(--aim-bg);color:var(--aim-ink);width:min(1560px,96vw);max-height:94vh;overflow:auto;border-radius:12px;border:1px solid var(--aim-line);box-shadow:0 18px 60px rgba(0,0,0,.4);padding:20px 24px 24px;font-size:13.5px;line-height:1.45;}"
            + "#aimCard h3{margin:0;font-size:18px;}#aimCard h4{margin:22px 0 8px;font-size:14.5px;}#aimCard .aim-dim{opacity:.72;font-size:12.5px;}"
            + "#aimCard table.aim-t{width:100%;border-collapse:collapse;margin-top:14px;}#aimCard table.aim-t th{position:static !important;opacity:1 !important;background:var(--aim-head) !important;color:var(--aim-dim) !important;text-align:left;font-size:11.5px;letter-spacing:.5px;text-transform:uppercase;padding:7px 10px;border-bottom:1px solid var(--aim-line);}"
            + "#aimCard table.aim-t td{padding:9px 10px;border-bottom:1px solid var(--aim-line);vertical-align:top;white-space:normal;}#aimCard table.aim-t td code{white-space:nowrap;}#aimCard table.aim-t td.num,#aimCard table.aim-t th.num{text-align:right;white-space:nowrap;}"
            + "#aimCard code{font-family:Consolas,Menlo,monospace;font-size:12.5px;background:var(--aim-soft);padding:1px 6px;border-radius:5px;}"
            + "#aimCard button,#aimCard select,#aimCard input[type=password]{font:inherit;font-size:12.5px;color:var(--aim-ink);background:var(--aim-soft);border:1px solid var(--aim-line);border-radius:7px;padding:5px 10px;}"
            + "#aimCard button{cursor:pointer;font-weight:600;}#aimCard button:hover:not(:disabled){filter:brightness(1.08);}#aimCard button:disabled{opacity:.5;cursor:default;}#aimCard button.go{background:var(--aim-ink);color:var(--aim-bg);border-color:var(--aim-ink);}"
            + "#aimCard .aim-range{float:right;margin-right:14px;white-space:nowrap;}#aimCard .aim-range input[type=date]{font:inherit;font-size:12.5px;color:var(--aim-ink);background:var(--aim-soft);border:1px solid var(--aim-line);border-radius:7px;padding:4px 8px;}#aimCard .aim-x{float:right;font-size:16px;line-height:1;padding:5px 10px;}#aimCard .aim-ok{color:#2e7d32;font-weight:700;}#aimCard .aim-bad{color:#c62828;font-weight:700;}"
            + "#aimCard .aim-cols{display:flex;gap:16px;align-items:flex-start;flex-wrap:wrap;}#aimCard .aim-col{flex:1 1 480px;min-width:0;border:1px solid var(--aim-line);border-radius:10px;overflow:hidden;}"
            + "#aimCard .aim-col-h{padding:9px 14px;background:var(--aim-soft);font-weight:700;display:flex;gap:10px;flex-wrap:wrap;align-items:baseline;}#aimCard .aim-col-h span{font-weight:400;opacity:.8;font-size:12.5px;}"
            + "#aimCard .aim-col-b{padding:12px 14px;overflow:auto;max-height:64vh;}#aimCard ul.aim-points{margin:0;padding-left:22px;}#aimCard ul.aim-points li{margin:0 0 7px;}"
            + "#aimCard .aim-pick{display:flex;gap:14px;flex-wrap:wrap;align-items:center;margin:4px 0 14px;}#aimCard .aim-pick label{display:inline-flex;gap:5px;align-items:center;cursor:pointer;}"
            + "#aimCard .aim-hist{max-height:56vh;overflow:auto;border:1px solid var(--aim-line);border-radius:10px;}#aimCard .aim-hist table.aim-t{margin-top:0;border-collapse:separate;border-spacing:0;}#aimCard .aim-hist table.aim-t th{position:sticky !important;top:0 !important;z-index:3;box-shadow:0 1px 0 var(--aim-line);}"
            + "#aimCard .aim-pane-x{float:right;margin-top:-3px;}";
        function wrap() {
            let w = document.getElementById("aimWrap");
            if (!w) {
                const st = document.createElement("style"); st.textContent = CSS; document.head.appendChild(st);
                w = document.createElement("div"); w.id = "aimWrap"; w.innerHTML = '<div id="aimCard" role="dialog" aria-label="AI models"></div>'; document.body.appendChild(w);
                w.addEventListener("mousedown", ev => { if (ev.target === w) close(); });
                w.addEventListener("click", ev => { const el = ev.target.closest && ev.target.closest("[data-aim]"); if (el) act(el.dataset.aim, el); });
                w.addEventListener("change", ev => { const el = ev.target; if (el.dataset && el.dataset.aimModel) setModel(el.dataset.aimModel, el.value); else if (el.name === "aimChoice" && UI.pane) UI.pane.choice = el.value;
                    else if (el.id === "aimRange") { UI.range.kind = el.value; draw(); } else if (el.id === "aimFrom") { UI.range.from = el.value; draw(); } else if (el.id === "aimTo") { UI.range.to = el.value; draw(); } });
                document.addEventListener("keydown", ev => { if (ev.key === "Escape" && UI.open) close(); });
            }
            return w;
        }
        function colours(w) {
            const hex = (rgb, fb) => { const m = /(\d+)\D+(\d+)\D+(\d+)/.exec(rgb || ""); return m && !/,\s*0\)$/.test(rgb) ? "#" + [1, 2, 3].map(i => (+m[i]).toString(16).padStart(2, "0")).join("") : fb; };
            const mix = (a, b, t) => "#" + [1, 3, 5].map(i => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, "0")).join("");
            let bg = "#ffffff", ink = "#1f2430";
            try { const cs = getComputedStyle(document.body); bg = hex(cs.backgroundColor, bg); ink = hex(cs.color, ink); } catch (e) {}
            w.style.setProperty("--aim-bg", bg); w.style.setProperty("--aim-ink", ink); w.style.setProperty("--aim-line", mix(bg, ink, 0.24)); w.style.setProperty("--aim-soft", mix(bg, ink, 0.08)); w.style.setProperty("--aim-head", mix(bg, ink, 0.05)); w.style.setProperty("--aim-dim", mix(ink, bg, 0.32));
        }
        function costCell(k) {
            if (!UI.hist) return UI.histErr ? '<span class="aim-bad" title="' + esc(UI.histErr) + '">not read</span>' : '<span class="aim-dim">reading…</span>';
            const rows = rowsOf(k.id), mo = inRange(rows);
            let h = "<strong>" + money(sum(mo)) + '</strong><div class="aim-dim">' + mo.length + (mo.length === 1 ? " record " : " records ") + rangeLabel() + (UI.range.kind === "all" ? "" : " · " + money(sum(rows)) + " in all") + "</div>";
            const rl = k.tool && UI.relay[k.id];
            if (rl) h += '<div class="aim-dim" title="What the Cloudflare worker itself has counted this calendar month">' + (rl.error ? "relay counter: " + esc(rl.error) : "relay counter: " + money(rl.total || 0) + (rl.cap ? " of US$" + rl.cap : "")) + "</div>";
            return h;
        }
        // The test key has no model of its own: it runs the model of the tab it is switched on in. One line per tab that has the switch.
        function testModels(hasKey) {
            return [["orderInbox", "inbox", "Order Inbox"], ["aiBot", "bot", "AI Bot"]].map(x => {
                const on = !!hasKey && ls("bcstAiMode_" + x[1]) === "test";
                return '<div style="white-space:nowrap;">' + esc(x[2]) + ": <strong>" + esc(nameOf(model(x[0]))) + "</strong> " + (on ? '<span class="aim-ok">test key on</span>' : '<span class="aim-dim">test key off</span>') + "</div>";
            }).join("") + '<div class="aim-dim" title="The Daily Snapshot Test in this window is also paid by the test key">Daily Snapshot Test: the model you pick</div>';
        }
        function draw() {
            if (!UI.open) return;
            const w = wrap(), card = document.getElementById("aimCard"), keep = card.scrollTop, set = ST.set;
            const sel = t => '<select data-aim-model="' + t.id + '" title="The model this part uses from its next AI call">' + MODELS.map(m => '<option value="' + m.id + '"' + (model(t.id) === m.id ? " selected" : "") + ">" + m.name + "</option>").join("") + "</select>"
                + (UI.msg[t.id] ? " " + UI.msg[t.id] : "");
            const testKey = ls(TKEY), tradeKey = ls(TRADE_KEY);
            const keyState = k => k.id === "test" ? (testKey ? '<span class="aim-ok">saved in this browser</span>' : '<span class="aim-bad">not set in this browser</span>')
                : k.id === "tradeAc" ? (tradeKey ? '<span class="aim-ok">saved in this browser</span>' : '<span class="aim-bad">not set in this browser</span>')
                : k.id === "overdueAc" ? (ls(OVERDUE_KEY) ? '<span class="aim-ok">saved in this browser</span>' : '<span class="aim-bad">not set in this browser</span>') : "";
            let h = '<button type="button" class="aim-x" data-aim="close" title="Close">✕</button>'
                + '<div class="aim-range"><span class="aim-dim">Costs and history for</span> <select id="aimRange" title="The period the cost column and every History list cover">' + RANGES.map(x => '<option value="' + x[0] + '"' + (UI.range.kind === x[0] ? " selected" : "") + ">" + x[1] + "</option>").join("") + "</select>"
                + (UI.range.kind === "custom" ? ' <input type="date" id="aimFrom" value="' + esc(UI.range.from) + '" title="First day"> <span class="aim-dim">to</span> <input type="date" id="aimTo" value="' + esc(UI.range.to) + '" title="Last day">' : "") + "</div>"
                + '<h3>AI models</h3>'
                + '<div class="aim-dim" style="margin-top:4px;">Only you see this window. A change is used from the very next AI call; a test never changes it. '
                + (set && set.updatedAt ? "Last changed " + esc(when(set.updatedAt)) + " by " + esc(who(set.updatedBy)) + "." : "Nothing has been changed yet: every part is on Opus 5.5.")
                + (ST.err ? ' <span class="aim-bad">The setting could not be read just now (' + esc(ST.err) + ").</span>" : "") + "</div>"
                + '<table class="aim-t"><thead><tr>' + th("main", "name", "Used by") + th("main", "key", "Key (name in the Claude Console)") + th("main", "where", "Where the key lives") + th("main", "model", "Model") + th("main", "cost", "Cost (the tool's own count)", true) + "<th></th></tr></thead><tbody>";
            sorted(KEYS, "main", mainVal).forEach(k => {
                const t = k.tool;
                h += "<tr><td><strong>" + esc(t ? t.name : k.name) + "</strong></td><td><code>" + esc(t ? t.key : k.key) + "</code></td><td>" + esc(t ? t.where : k.where) + (keyState(k) ? "<div>" + keyState(k) + "</div>" : "") + "</td>"
                    + "<td>" + (t ? sel(t) : k.same ? '<span class="aim-dim">Same as the tab: </span><strong>' + esc(nameOf(model(k.same))) + "</strong>" : testModels(testKey)) + '</td><td class="num">' + costCell(k) + "</td>"
                    + '<td style="white-space:nowrap;"><button type="button" data-aim="hist" data-key="' + k.id + '">' + (UI.pane && UI.pane.kind === "hist" && UI.pane.key === k.id ? "Hide history" : "History") + "</button>" + (t && t.test ? ' <button type="button" class="go" data-aim="test" data-key="' + k.id + '">Test</button>' : "")
                    + (k.id === "test" ? ' <button type="button" data-aim="keyEdit">' + (testKey ? "Change key" : "Set key") + "</button>" : "") + "</td></tr>";
                if (k.id === "test" && UI.keyEdit) h += '<tr><td></td><td colspan="5"><input type="password" id="aimKey" autocomplete="new-password" spellcheck="false" placeholder="Paste the test key here: sk-ant-…" style="width:320px;"> <button type="button" class="go" data-aim="keySave">Save</button>'
                    + (testKey ? ' <button type="button" data-aim="keyRemove">Remove key</button>' : "") + ' <button type="button" data-aim="keyCancel">Cancel</button>' + (UI.keyMsg ? ' <span class="aim-bad">' + esc(UI.keyMsg) + "</span>" : "")
                    + '<div class="aim-dim" style="margin-top:4px;">Kept only in this browser on this computer. It is the same test key the Order Inbox and AI Bot switch uses.</div></td></tr>';
            });
            h += "</tbody></table>"
                + '<div class="aim-dim" style="margin-top:10px;">Fable 5.2 costs twice what Opus 5.5 does (US$8 in / US$40 out per million tokens against US$4 / US$20). The cost figures here are worked out from each answer\'s token count; the true bill, and creating or deleting keys, is in the '
                + '<a href="https://console.anthropic.com/settings/keys" target="_blank" rel="noopener" style="color:inherit;">Claude Console</a>. Costs are for the period picked at the top right, by Melbourne days; the Console counts its months in UTC, so a call near midnight on the last day of a month can land in different months.</div>'
                + '<div id="aimPane">' + paneHtml() + "</div>";
            card.innerHTML = h; card.scrollTop = keep;
        }
        function paneHtml() {
            const p = UI.pane; if (!p) return "";
            const k = KEYS.find(x => x.id === p.key), label = k.tool ? k.tool.name : k.name;
            const shut = '<button type="button" class="aim-pane-x" data-aim="paneClose" title="Put this away again">Close ✕</button>';
            if (p.kind === "hist") {
                if (!UI.hist) return shut + "<h4>History: " + esc(label) + '</h4><div class="aim-dim">' + (UI.histErr ? "The history could not be read: " + esc(UI.histErr) : "Reading…") + "</div>";
                const every = rowsOf(p.key).concat(p.key === "orderInbox" ? rowsOf("old") : []);
                const rows = sorted(inRange(every).sort((a, b) => String(b.ts).localeCompare(String(a.ts))), "hist", histVal);
                return shut + "<h4>History: " + esc(label) + ' <span class="aim-dim" style="font-weight:400;">' + rows.length + (rows.length === 1 ? " record " : " records ") + rangeLabel() + " · " + money(sum(rows)) + (UI.range.kind === "all" ? "" : " &nbsp;(" + every.length + " in all, " + money(sum(every)) + ")") + "</span></h4>"
                    + (rows.length ? '<div class="aim-hist"><table class="aim-t"><thead><tr>' + th("hist", "ts", "When") + th("hist", "who", "By") + th("hist", "what", "What") + th("hist", "model", "Model") + th("hist", "usd", "Cost", true) + "</tr></thead><tbody>"
                        + rows.slice(0, 500).map(r => "<tr><td style=\"white-space:nowrap;\">" + esc(when(r.ts)) + "</td><td>" + esc(who(r.who)) + "</td><td>" + esc(r.what) + (r.key === "old" ? ' <span class="aim-dim">(old browser key "order-inbox")</span>' : "") + (r.test && p.key !== "test" ? ' <span class="aim-dim">(test)</span>' : "") + "</td><td>" + esc(nameOf(r.model)) + '</td><td class="num">' + money(r.usd) + "</td></tr>").join("")
                        + "</tbody></table></div>" + (rows.length > 500 ? '<div class="aim-dim">The first 500 in this order are shown.</div>' : "")
                        : every.length ? '<div class="aim-dim">Nothing recorded ' + rangeLabel() + ". Pick another period at the top right of the window.</div>"
                        : '<div class="aim-dim">Nothing recorded yet.' + (/^(tradeAc|overdueAc)(Robot)?$|^dailyEmail$/.test(p.key) ? " Records for this key start from 10 Dec 2026, when this window was added." : "") + "</div>");
            }
            const pays = p.tool === "dailyEmail" ? "Paid by your test key (sales-tool-test-browser): the page cannot reach the email's own key in GitHub." : p.tool === "overdueAc" ? "Paid by the Overdue Accounts key saved in this browser (overdue-accounts)." : "Paid by the Trade A/C key saved in this browser (trade-ac-2420).";
            const what = p.tool === "dailyEmail" ? "The dot points the morning email would carry, written from the figures the Daily Snapshot tab holds right now. No email is sent." : p.tool === "overdueAc" ? "The short notes for the top of the overdue email picked on the Overdue Accounts tab (40 or 45 days), written from the accounts as Wiise has them now (they are read first if the tab has not loaded them). No email is sent."
                : "The action summary, written from the account as Wiise has it now (it is read first if the tab has not loaded it). No email is sent.";
            let h = shut + "<h4>Test: " + esc(label) + '</h4><div class="aim-dim">' + what + " " + pays + " The live model is not changed.</div>"
                + '<div class="aim-pick">' + MODELS.map(m => '<label><input type="radio" name="aimChoice" value="' + m.id + '"' + (p.choice === m.id ? " checked" : "") + (p.running ? " disabled" : "") + "> " + m.name + "</label>").join("")
                + '<label><input type="radio" name="aimChoice" value="both"' + (p.choice === "both" ? " checked" : "") + (p.running ? " disabled" : "") + "> Both, side by side</label>"
                + '<button type="button" class="go" data-aim="run"' + (p.running ? " disabled" : "") + ">" + (p.running ? "Writing… (up to a minute or two)" : p.results ? "Run it again" : "Run the test") + "</button></div>";
            if (p.results) h += '<div class="aim-cols">' + p.results.map(r => '<div class="aim-col"><div class="aim-col-h">' + esc(nameOf(r.id))
                + (r.busy ? "<span>writing…</span>" : r.err ? "" : "<span>" + money(r.usd) + " · " + r.secs + " s" + (r.model && r.model.indexOf(r.id) !== 0 ? " · answered by " + esc(nameOf(r.model)) + " (fallback)" : "") + "</span>") + "</div>"
                + '<div class="aim-col-b">' + (r.busy ? '<span class="aim-dim">Waiting for the answer…</span>' : r.err ? '<span class="aim-bad">' + esc(r.err) + "</span>" : r.html) + "</div></div>").join("") + "</div>";
            return h;
        }
        function setModel(tool, id) {
            UI.msg[tool] = '<span class="aim-dim">saving…</span>'; draw();
            save(tool, id).then(() => { UI.msg[tool] = '<span class="aim-ok">saved ✓</span>'; }, e => { UI.msg[tool] = '<span class="aim-bad">not saved: ' + esc(String((e && e.message) || e)) + "</span>"; })
                .then(() => { draw(); try { win.dispatchEvent(new CustomEvent("bcst-ai-model")); } catch (e) {} });
        }
        function act(a, el) {
            if (a === "close") return close();
            const same = kind => UI.pane && UI.pane.kind === kind && UI.pane.key === el.dataset.key && !UI.pane.running;      // the same button again puts it away
            if (a === "sort") { const t = el.dataset.t, c = el.dataset.c, cur = UI.sort[t]; UI.sort[t] = cur && cur.col === c ? { col: c, dir: -cur.dir } : { col: c, dir: c === "ts" || c === "usd" || c === "cost" ? -1 : 1 }; }
            else if (a === "paneClose") { if (UI.pane && UI.pane.running) return; UI.pane = null; }
            else if (a === "hist") { if (same("hist")) UI.pane = null; else { UI.pane = { kind: "hist", key: el.dataset.key }; if (!UI.hist && !UI.histBusy) loadHistory(); } }
            else if (a === "test") { if (same("test")) UI.pane = null; else UI.pane = { kind: "test", key: el.dataset.key, tool: el.dataset.key, choice: "both", results: null, running: false }; }
            else if (a === "run") return runTest();
            else if (a === "keyEdit") { UI.keyEdit = !UI.keyEdit; UI.keyMsg = ""; }
            else if (a === "keyCancel") { UI.keyEdit = false; UI.keyMsg = ""; }
            else if (a === "keyRemove") { try { localStorage.removeItem(TKEY); localStorage.removeItem("bcstAiMode_inbox"); localStorage.removeItem("bcstAiMode_bot"); } catch (e) {} UI.keyEdit = false; UI.keyMsg = ""; try { win.dispatchEvent(new CustomEvent("bcst-ai-mode")); } catch (e) {} }
            else if (a === "keySave") {
                const v = String((document.getElementById("aimKey") || {}).value || "").trim();
                if (!/^sk-ant-[A-Za-z0-9_\-]{20,}$/.test(v)) UI.keyMsg = "That does not look like a Claude API key (it starts with sk-ant-).";
                else { try { localStorage.setItem(TKEY, v); UI.keyEdit = false; UI.keyMsg = ""; win.dispatchEvent(new CustomEvent("bcst-ai-mode")); } catch (e) { UI.keyMsg = "This browser would not keep the key."; } }
            }
            draw();
            if ((a === "hist" || a === "test") && UI.pane) { const pn = document.getElementById("aimPane"); if (pn && pn.scrollIntoView) pn.scrollIntoView({ behavior: "smooth", block: "nearest" }); }
        }
        function open() {
            if (!isOwner()) return;
            UI.open = true; UI.msg = {}; UI.pane = null; UI.keyEdit = false;
            const w = wrap(); colours(w); w.classList.add("on"); document.documentElement.style.overflow = "hidden";
            draw();
            ST.at = 0; ST.failAt = 0; fresh(0).then(draw);
            UI.hist = null; loadHistory(); loadRelays();
        }
        function close() { UI.open = false; const w = document.getElementById("aimWrap"); if (w) w.classList.remove("on"); document.documentElement.style.overflow = ""; }
        Object.assign(core, { open, close, ui: UI });

        document.addEventListener("click", ev => { const b = ev.target.closest && ev.target.closest("#aiModelBtn"); if (b) open(); });
    };

    return core;
});
