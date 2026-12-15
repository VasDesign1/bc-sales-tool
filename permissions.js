/* ============================================================
   PERMISSIONS: who sees which tab, button and section (Faik, 2026-12-15)
   ------------------------------------------------------------
   The one place that answers "may this person see this?". The choices are
   kept online in a small Cloudflare worker (cloudflare/permissions.js),
   never in this file; only the owner can change them, and the worker
   itself checks that.

   - SEED below is the access as it stood on 15 Dec 2026. It is used until
     the owner saves for the first time, and as the fallback when the
     worker cannot be reached on a computer that has no remembered answer.
   - A key is "tab:<data-tab>", "btn:<name>" or "sec:<name>". Tabs are read
     from the sidebar, so a new tab appears in the window by itself. Once
     choices have been saved, a tab nobody has ticked is the owner's alone.
   - A person follows the Everyone row except where they have a choice of
     their own.
   - Checked when the tool opens, every 5 minutes, and when the person
     comes back to the window.

   - Each check also tells the worker that this person is using the tool, and
     which tabs they opened, for the visits list under their name in the
     owner's window. The owner's own visits are not kept.

   This hides things in the page. It does not lock the data, and it does
   not change anybody's rights in Wiise.
   ============================================================ */
(function () {
    "use strict";
    const OWNER = "faiko@vicair.com.au";
    const CFG = { url: "https://permissions.gym-tracker-ai.workers.dev", every: 5 * 60 * 1000, gap: 20 * 1000 };

    // Still on trial, or not built yet: the owner's alone, whatever is stored.
    const LOCKED = {
        "tab:orderInbox": "On trial. Its AI also has its own list of people in Cloudflare.",
        "tab:aiBot": "On trial. Its AI also has its own list of people in Cloudflare.",
        "tab:tradeAc": "On trial.", "tab:overdueAc": "On trial.",
        "tab:keyCustomers": "Not built yet.", "tab:ordersPastDel": "Not built yet.",
    };
    const EXTRAS = [
        { key: "btn:load", label: "Load sales", tip: "The Load sales button (live figures from Wiise)." },
        { key: "btn:fast", label: "Fast lookup", tip: "The Fast lookup button. The latest snapshot still opens by itself on a computer that has the passphrase." },
        { key: "btn:export", label: "Export", tip: "The Export button and the Export buttons on tables." },
        { key: "btn:tabView", label: "Tab View", tip: "The Tab View switch under the page title." },
        { key: "sec:srecon", label: "Overview: P&L rows", tip: "The reconciliation rows to the P&L on the Overview tab." },
    ];

    // Access on 15 Dec 2026. Everyone: every tab the sidebar does not mark as restricted.
    const OPS = ["tab:staffActivity", "tab:itemChanges", "tab:customerChanges", "tab:vendorChanges"];
    const PNL = ["tab:pnl", "sec:srecon"];
    const SEED_PEOPLE = {
        "coreyb@vicair.com.au": ["Corey B", ["tab:staffActivity", "btn:export"]],
        "danielw@vicair.com.au": ["Daniel W", [...OPS, ...PNL, "btn:export"]],
        "emmar@vicair.com.au": ["Emma R", ["tab:staffActivity"]],
        "jamesc@vicair.com.au": ["James C", ["tab:staffActivity"]],
        "kalebc@vicair.com.au": ["Kaleb C", []],
        "michaelc@vicair.com.au": ["Michael C", [...PNL, "btn:export"]],
        "peterb@vicair.com.au": ["Peter B", []],
        "peterw@vicair.com.au": ["Peter W", PNL],
        "sebastianm@vicair.com.au": ["Sebastian M", []],
        "shanec@vicair.com.au": ["Shane C", [...PNL, "btn:export", "tab:staffActivity"]],
        "techsales@vicair.com.au": ["Tech Sales", []],
        "trevorw@vicair.com.au": ["Trevor W", ["tab:staffActivity"]],
    };
    const RESTRICTED_CLASSES = ["restrictedNav", "operationsNav", "financeNav", "staffActivityNav"];

    const links = () => Array.from(document.querySelectorAll(".sidebar nav a[data-tab]"));
    // [{ label, items: [{ key, label, tip }] }], in sidebar order, then the buttons.
    let CAT = null;
    function catalogue() {
        if (CAT) return CAT;
        const out = [];
        document.querySelectorAll(".sidebar nav > *").forEach(el => {
            if (el.classList.contains("group-label")) out.push({ label: el.textContent.trim(), items: [] });
            else if (el.dataset && el.dataset.tab && out.length) out[out.length - 1].items.push({ key: "tab:" + el.dataset.tab, label: el.textContent.trim(), tip: "" });
        });
        out.push({ label: "Buttons and sections", items: EXTRAS });
        return (CAT = out.filter(g => g.items.length));
    }
    let SEED = null;
    function seed() {
        if (SEED) return SEED;
        const everyone = { "btn:load": true, "btn:fast": true }, people = {};
        links().forEach(a => { if (!RESTRICTED_CLASSES.some(c => a.classList.contains(c))) everyone["tab:" + a.dataset.tab] = true; });
        Object.keys(SEED_PEOPLE).forEach(m => { const set = {}; SEED_PEOPLE[m][1].forEach(k => { set[k] = true; }); people[m] = { name: SEED_PEOPLE[m][0], set: set }; });
        return (SEED = { everyone: everyone, people: people });
    }
    // The rule itself. The worker applies the same one.
    const resolve = (doc, email, key) => {
        const p = doc.people[email];
        return p && typeof p.set[key] === "boolean" ? p.set[key] : doc.everyone[key] === true;
    };

    // ---------------- this person's own access ----------------
    const me = () => { try { return currentSignInName() || ""; } catch (e) { return ""; } };
    const isOwner = () => me() === OWNER;
    const LS = "bcstPermissions:";
    const ST = { user: null, allow: null, checked: 0, last: 0, busy: null, err: "" };
    function mine(user) {
        if (ST.user !== user) {          // a different person signed in: start from what this computer last knew about them
            ST.user = user; ST.allow = null; ST.checked = 0; ST.last = 0;
            try { const j = JSON.parse(localStorage.getItem(LS + user) || "null"); if (j && j.allow && typeof j.allow === "object") ST.allow = j.allow; } catch (e) { /* storage blocked */ }
        }
        return ST.allow;
    }
    function can(key, user) {
        if (user === undefined) user = me();
        if (user === OWNER) return true;
        if (LOCKED[key]) return false;
        const a = user ? mine(user) : null;
        return a ? a[key] === true : resolve(seed(), user, key);
    }
    const canTab = (tab, user) => can("tab:" + tab, user);
    function firstTab() { const u = me(), a = links().find(x => !x.classList.contains("stub") && canTab(x.dataset.tab, u)); return a ? a.dataset.tab : ""; }

    async function token() {
        if (typeof initMsal === "function") initMsal();
        const acc = bcMsalInstance ? bcMsalInstance.getAllAccounts()[0] : null;
        if (!acc) throw new Error("Sign in first.");
        const ask = { scopes: ["openid", "profile"], account: acc };
        let t = await bcMsalInstance.acquireTokenSilent(ask);
        // An ID token lasts an hour; get a fresh one when it is about to run out.
        if ((((t.idTokenClaims || {}).exp || 0) - Date.now() / 1000) < 300) t = await bcMsalInstance.acquireTokenSilent(Object.assign({ forceRefresh: true }, ask));
        if (!t || !t.idToken) throw new Error("Your Microsoft sign-in could not be confirmed. Refresh the page and sign in again.");
        return t.idToken;
    }
    async function call(path, body, leaving) {
        const ac = new AbortController(), tm = setTimeout(() => ac.abort(), 10000);
        try {
            const h = { "x-vicair-token": await token() };
            if (body) h["content-type"] = "application/json";
            const r = await fetch(CFG.url + path, { method: body ? "POST" : "GET", headers: h, body: body ? JSON.stringify(body) : undefined, cache: "no-store", signal: ac.signal, keepalive: !!leaving });
            let j = null; try { j = await r.json(); } catch (e) { /* not JSON */ }
            if (!r.ok || !j) { const er = new Error((j && j.error) || "The permissions service answered " + r.status + "."); er.status = r.status; throw er; }
            return j;
        } catch (e) {
            if (e && (e.name === "AbortError" || e instanceof TypeError)) throw new Error("The permissions service could not be reached.");
            throw e;
        } finally { clearTimeout(tm); }
    }

    // ---------------- visits ----------------
    // One visit = the tool in use without a break of half an hour. A refresh carries on with the same visit;
    // a page left open with nobody at it does not count as use.
    const IDLE = 30 * 60 * 1000, VS = "bcstVisit", V = { id: "", user: "", last: 0, tabs: [], fresh: false };
    const uid = () => Array.from(crypto.getRandomValues(new Uint8Array(12)), x => x.toString(16).padStart(2, "0")).join("");
    function touch() {
        const now = Date.now();
        if (!V.id || now - V.last > IDLE) { V.id = uid(); V.tabs = state.tab ? [state.tab] : []; }
        V.last = now; V.fresh = true;
    }
    function opened(tab) { touch(); if (V.tabs.indexOf(tab) < 0) V.tabs.push(tab); }
    // What to tell the worker: nothing when the person has not touched the tool since the last time.
    function visit(user) {
        if (user === OWNER) return {};
        if (!V.user) {       // first check after the page opened: carry on with the visit from before a refresh, if it is recent
            let old = null; try { old = JSON.parse(sessionStorage.getItem(VS) || "null"); } catch (e) { /* storage blocked */ }
            const tabs = V.tabs.slice();
            if (old && old.user === user && Date.now() - old.last < IDLE) { V.id = old.id; V.tabs = old.tabs || []; V.last = Date.now(); V.fresh = true; } else { V.id = ""; }
            touch(); tabs.concat(state.tab || []).forEach(t => { if (V.tabs.indexOf(t) < 0) V.tabs.push(t); });
        } else if (V.user !== user) { V.id = ""; touch(); }
        V.user = user;
        if (!V.fresh) return {};
        V.fresh = false;
        try { sessionStorage.setItem(VS, JSON.stringify({ user: user, id: V.id, last: V.last, tabs: V.tabs })); } catch (e) { /* storage blocked */ }
        return { visit: { id: V.id, ago: Math.round((Date.now() - V.last) / 1000), tabs: V.tabs.filter(t => canTab(t, user)).map(t => "tab:" + t) } };
    }
    ["pointerdown", "keydown", "wheel"].forEach(n => window.addEventListener(n, touch, { passive: true, capture: true }));
    // Leaving the page: send what has not been sent yet (best effort).
    document.addEventListener("visibilitychange", () => {
        const user = me(); if (document.visibilityState !== "hidden" || !V.user || V.user !== user || !V.fresh) return;
        const body = visit(user); if (body.visit) call("/me", body, true).catch(() => { V.fresh = true; });
    });

    // Ask the worker what this person may see now. Never throws: on any trouble the last known access stays.
    function check() {
        const user = me();
        if (!user) return Promise.resolve(false);
        if (ST.busy) return ST.busy;
        mine(user); ST.last = Date.now();
        return (ST.busy = (async () => {
            try {
                const j = await call("/me", visit(user));
                if (me() !== user) return false;
                const allow = j.saved ? (j.allow || {}) : null, first = !ST.checked;
                ST.checked = Date.now(); ST.err = "";
                try { if (allow) localStorage.setItem(LS + user, JSON.stringify({ allow: allow })); else localStorage.removeItem(LS + user); } catch (e) { /* storage blocked */ }
                const keys = [].concat.apply([], catalogue().map(g => g.items.map(i => i.key)));
                const before = keys.map(k => can(k, user)).join();
                ST.allow = allow;
                if (keys.map(k => can(k, user)).join() !== before) apply(first);
                return true;
            } catch (e) { V.fresh = true; ST.err = String((e && e.message) || e); console.warn("[Permissions] not checked, the last known access stays: " + ST.err); return false; }
            finally { ST.busy = null; }
        })());
    }
    // New access while the tool is open. quiet = the first answer after opening, when nobody is in the middle of anything.
    function apply(quiet) {
        const tab = state.tab, had = document.getElementById("exportBtn"), hadExport = !!had && had.style.display !== "none";
        const lost = !!tab && !canTab(tab), label = lost ? ((links().find(a => a.dataset.tab === tab) || {}).textContent || "this tab").trim() : "";
        updateRestrictedNav();           // moves off a tab that is no longer allowed
        if (hadExport && !can("btn:export")) { const m = document.getElementById("exportMenu"); if (m) m.style.display = "none"; }
        if (lost && !quiet) notice("Your access to " + label + " has changed. Please speak to Faik if you need it.");
        if (!lost && state.tab === "overview" && !state.drill && (state.invoices || []).length) renderCurrentTab();     // the P&L rows may have come or gone
    }
    function notice(text) {
        let n = document.getElementById("permNotice");
        if (!n) {
            css(); n = document.createElement("div"); n.id = "permNotice"; n.setAttribute("role", "status"); document.body.appendChild(n);
            n.addEventListener("click", e => { if (e.target.closest("button")) n.style.display = "none"; });
        }
        n.innerHTML = "<span></span><button type=\"button\">Close</button>"; n.firstChild.textContent = text; colours(n); n.style.display = "flex";
    }
    // Someone with no tab at all gets a plain message instead of an empty page.
    function showNone(on) {
        let n = document.getElementById("permNone");
        if (!on) { if (n) n.style.display = "none"; return; }
        if (!n) { n = document.createElement("div"); n.id = "permNone"; n.style.cssText = "padding:60px 20px;text-align:center;font-size:15px;"; n.textContent = "You do not have access to any tab yet. Please speak to Faik."; document.querySelector(".main .container").appendChild(n); }
        n.style.display = "";
    }

    let timer = 0;
    function start() { clearInterval(timer); timer = setInterval(check, CFG.every); return check(); }
    const back = () => { if (document.visibilityState === "visible" && Date.now() - ST.last > CFG.gap) check(); };
    document.addEventListener("visibilitychange", back);
    window.addEventListener("focus", back);

    // ==================================================================
    // The owner's window
    // ==================================================================
    const UI = { open: false, doc: null, draft: null, rev: 0, saved: false, log: [], err: "", msg: "", busy: "", person: "", visits: {}, showVisits: false, vsort: { col: "at", dir: -1 }, hist: false, adding: false, addMsg: "", asking: false, sort: { col: "name", dir: 1 }, hsort: { col: "at", dir: -1 } };
    const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
    const copy = o => JSON.parse(JSON.stringify(o));
    const when = ts => { const d = new Date(ts); return isNaN(d) ? "" : d.toLocaleString("en-AU", { day: "numeric", month: "short", year: "numeric", hour: "numeric", minute: "2-digit" }); };
    const items = () => [].concat.apply([], catalogue().map(g => g.items));
    const labelOf = key => { const i = items().find(x => x.key === key); return i ? i.label : key.replace(/^[a-z]+:/, ""); };
    const nameOf = m => (UI.draft && UI.draft.people[m] && UI.draft.people[m].name) || String(m).split("@")[0];
    // Same content, whatever order the choices were made in.
    const sig = d => JSON.stringify([Object.keys(d.everyone).filter(k => d.everyone[k]).sort(), Object.keys(d.people).sort().map(m => [m, d.people[m].name, Object.keys(d.people[m].set).sort().map(k => [k, d.people[m].set[k]])])]);
    const dirty = () => !!UI.draft && sig(UI.draft) !== sig(UI.doc);
    const cellChanged = (m, key) => m === "*" ? (UI.draft.everyone[key] === true) !== (UI.doc.everyone[key] === true) : resolve(UI.draft, m, key) !== resolve(UI.doc, m, key);
    function changes() { const ks = items().map(i => i.key), out = ["*"].concat(Object.keys(UI.draft.people)); let n = 0; out.forEach(m => ks.forEach(k => { if (!LOCKED[k] && cellChanged(m, k)) n++; })); return n; }

    async function loadAll() {
        UI.busy = "load"; UI.err = ""; draw();
        try {
            const j = await call("/all");
            UI.rev = j.rev || 0; UI.saved = !!j.saved; UI.log = j.log || [];
            UI.doc = j.saved ? { everyone: j.everyone || {}, people: j.people || {} } : copy(seed());
            (j.seen || []).forEach(s => { if (s.email !== OWNER && !UI.doc.people[s.email]) UI.doc.people[s.email] = { name: s.name || s.email.split("@")[0], set: {} }; });      // opened the tool, no choices yet
            Object.keys(seed().people).forEach(m => { if (!UI.doc.people[m]) UI.doc.people[m] = { name: seed().people[m].name, set: {} }; });      // known staff are always listed
            UI.draft = copy(UI.doc);
        } catch (e) { UI.err = String((e && e.message) || e); UI.doc = null; UI.draft = null; }
        UI.busy = ""; draw();
    }
    async function save() {
        if (UI.busy || !dirty()) return;
        UI.busy = "save"; UI.err = ""; UI.msg = ""; UI.asking = false; draw();
        const n = changes();
        try {
            const j = await call("/save", { rev: UI.rev, everyone: UI.draft.everyone, people: UI.draft.people, base: UI.saved ? undefined : seed() });
            UI.rev = j.rev; UI.saved = true; UI.log = j.log || []; UI.doc = copy(UI.draft);
            UI.msg = "Saved" + (n ? ": " + n + (n === 1 ? " change" : " changes") : "") + ". It reaches people within 5 minutes, or as soon as they come back to the tool's window.";
        } catch (e) { UI.err = e.status === 409 ? "Not saved: the permissions were changed in another window. Close this window and open it again to get the latest, then make your change." : "Not saved. " + ((e && e.message) || e); }
        UI.busy = ""; draw();
    }
    function toggle(m, key) {
        if (LOCKED[key] || UI.busy) return;
        const d = UI.draft; UI.msg = "";
        if (m === "*") { if (d.everyone[key]) delete d.everyone[key]; else d.everyone[key] = true; }
        else { const want = !resolve(d, m, key), set = d.people[m].set; if (want === (d.everyone[key] === true)) delete set[key]; else set[key] = want; }
        draw();
    }

    const CSS = "#permWrap{position:fixed;inset:0;z-index:9000;background:rgba(0,0,0,.45);display:none;align-items:flex-start;justify-content:center;padding:2vh 1vw;}#permWrap.on{display:flex;}"
        + "#permCard{background:var(--pm-bg);color:var(--pm-ink);width:100%;max-width:1900px;box-sizing:border-box;max-height:100%;overflow:auto;border-radius:12px;border:1px solid var(--pm-line);box-shadow:0 18px 60px rgba(0,0,0,.4);padding:18px 22px 20px;font-size:13.5px;line-height:1.45;}"
        + "#permCard h3{margin:0;font-size:18px;}#permCard h4{margin:0;font-size:15px;}#permCard .pm-dim{color:var(--pm-dim);font-size:12.5px;}"
        + "#permCard button,#permCard input[type=text],#permNotice button{font:inherit;font-size:12.5px;color:var(--pm-ink);background:var(--pm-soft);border:1px solid var(--pm-line);border-radius:7px;padding:5px 11px;}"
        + "#permCard button,#permNotice button{cursor:pointer;font-weight:600;}#permCard button:hover:not(:disabled){border-color:var(--pm-ink);}#permCard button:disabled{color:var(--pm-dim);cursor:default;}"
        + "#permCard button.go,#permCard button.go:disabled{background:var(--pm-ink);color:var(--pm-bg);border-color:var(--pm-ink);}#permCard button.go:disabled{background:var(--pm-dim);border-color:var(--pm-dim);}"
        + "#permCard .pm-top{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px;}#permCard .pm-sp{flex:1;}"
        + "#permCard .pm-bar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;min-height:34px;margin:8px 0;}"
        + "#permCard .pm-bad{color:var(--pm-bad);font-weight:700;}#permCard .pm-good{color:var(--pm-good);font-weight:700;}"
        + "#permCard .pm-grid{overflow:auto;max-height:max(300px,calc(96vh - 190px));border:1px solid var(--pm-line);border-radius:10px;}"
        + "#permCard table{border-collapse:separate;border-spacing:0;margin:0;width:auto;}"
        + "#permCard th{position:sticky !important;z-index:3;opacity:1 !important;background:var(--pm-head) !important;color:var(--pm-ink) !important;border-bottom:1px solid var(--pm-line);font-size:12px;letter-spacing:0;text-transform:none;cursor:pointer;user-select:none;font-weight:600;}"
        + "#permCard .pm-grid table{table-layout:fixed;width:100%;min-width:960px;}"
        + "#permCard .pm-grid th.pm-g{top:0 !important;height:26px;padding:3px 2px 3px 5px;text-align:left;border-left:2px solid var(--pm-line);white-space:nowrap;cursor:default;font-weight:700;overflow:hidden;text-overflow:ellipsis;}"
        + "#permCard .pm-grid th.pm-c{top:26px !important;height:184px;padding:6px 0;vertical-align:bottom;text-align:center;}#permCard .pm-grid th.pm-c span{display:inline-block;writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap;max-height:172px;overflow:hidden;}"
        + "#permCard .pm-grid th.pm-c:hover,#permCard .pm-hist th:hover{text-decoration:underline;}"
        + "#permCard .pm-grid th.pm-n{left:0;top:0 !important;z-index:5;width:clamp(112px,11vw,190px);text-align:left;vertical-align:bottom;padding:8px 10px;}"
        + "#permCard td{background:var(--pm-bg);border-bottom:1px solid var(--pm-line);padding:0;text-align:center;height:30px;color:var(--pm-ink);}"
        + "#permCard .pm-grid td.pm-n{position:sticky;left:0;z-index:2;text-align:left;padding:0 10px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;border-right:1px solid var(--pm-line);}"
        + "#permCard .pm-grid .pm-s{border-left:2px solid var(--pm-line);}"
        + "#permCard tr.pm-all td{background:var(--pm-soft);font-weight:700;}#permCard tr.pm-sel td{background:var(--pm-head);}"
        + "#permCard .pm-grid tbody tr:hover td{background:var(--pm-soft);}"
        + "#permCard .pm-n button{border:0;background:none;padding:4px 0;text-decoration:underline;text-underline-offset:3px;}"
        + "#permCard .pm-k{width:20px;height:20px;padding:0 !important;border-radius:5px !important;box-sizing:border-box;line-height:1 !important;font-size:13px !important;display:inline-flex;align-items:center;justify-content:center;flex:none;vertical-align:middle;background:var(--pm-bg) !important;color:transparent !important;border:1.5px solid var(--pm-line) !important;}"
        + "#permCard .pm-k.on{background:var(--pm-mid) !important;border-color:var(--pm-mid) !important;color:var(--pm-bg) !important;}"
        + "#permCard .pm-k.own{border-color:var(--pm-own) !important;border-width:2px !important;}#permCard .pm-grid td .pm-k{width:min(20px,calc(100% - 4px));height:auto;aspect-ratio:1;}#permCard .pm-k.on.own{background:var(--pm-own) !important;color:#fff !important;}"
        + "#permCard .pm-k.chg{outline:2px dashed var(--pm-bad);outline-offset:2px;}#permCard .pm-k.lock{cursor:not-allowed;color:var(--pm-dim) !important;border-style:dashed !important;font-size:10px !important;}"
        + "#permCard button.pm-k:hover:not(.lock){border-color:var(--pm-ink) !important;}"
        + "#permCard .pm-key{display:flex;gap:18px;flex-wrap:wrap;margin:9px 0 0;align-items:center;}#permCard .pm-key span.i{display:inline-flex;gap:6px;align-items:center;}"
        + "#permCard .pm-pane{border:1px solid var(--pm-line);border-radius:10px;padding:13px 16px 15px;margin-top:14px;}"
        + "#permCard .pm-cols{columns:4 250px;column-gap:26px;margin-top:10px;}#permCard .pm-grp{break-inside:avoid;margin:0 0 13px;}#permCard .pm-grp b{display:block;margin-bottom:3px;}"
        + "#permCard .pm-line{display:flex;gap:8px;align-items:center;padding:3px 0;cursor:pointer;}"
        + "#permCard .pm-hist{max-height:40vh;overflow:auto;border:1px solid var(--pm-line);border-radius:10px;margin-top:10px;}#permCard .pm-hist table{width:100%;}#permCard .pm-hist th{top:0 !important;text-align:left;padding:7px 10px;white-space:nowrap;}#permCard .pm-hist td{text-align:left;padding:6px 10px;height:auto;}"
        + "#permNotice{position:fixed;z-index:9500;left:50%;transform:translateX(-50%);top:18px;display:none;gap:16px;align-items:center;background:var(--pm-bg);color:var(--pm-ink);border:2px solid var(--pm-ink);border-radius:10px;box-shadow:0 10px 34px rgba(0,0,0,.35);padding:12px 18px;font-size:14px;font-weight:600;max-width:90vw;}";
    function css() { if (document.getElementById("permCss")) return; const s = document.createElement("style"); s.id = "permCss"; s.textContent = CSS; document.head.appendChild(s); }
    // Solid colours worked out from the theme in use.
    function colours(w) {
        const hex = (rgb, fb) => { const m = /(\d+)\D+(\d+)\D+(\d+)/.exec(rgb || ""); return m && !/,\s*0\)$/.test(rgb) ? "#" + [1, 2, 3].map(i => (+m[i]).toString(16).padStart(2, "0")).join("") : fb; };
        const mix = (a, b, t) => "#" + [1, 3, 5].map(i => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, "0")).join("");
        const cs = getComputedStyle(document.body), ink = hex(cs.color, "#1f2430");
        const lum = h => [1, 3, 5].reduce((a, i) => a + parseInt(h.slice(i, i + 2), 16), 0);
        const bg = hex(cs.backgroundColor, lum(ink) > 382 ? "#101020" : "#ffffff"), dark = lum(bg) < 382;
        const set = { bg: bg, ink: ink, line: mix(bg, ink, 0.26), soft: mix(bg, ink, 0.08), head: mix(bg, ink, 0.13), dim: mix(ink, bg, 0.32), mid: mix(ink, bg, 0.42), own: dark ? "#3f8cff" : "#1f5fbf", bad: dark ? "#ff8a80" : "#b71c1c", good: dark ? "#7bd88f" : "#256b2a" };
        Object.keys(set).forEach(k => w.style.setProperty("--pm-" + k, set[k]));
    }
    function wrap() {
        let w = document.getElementById("permWrap");
        if (w) return w;
        css(); w = document.createElement("div"); w.id = "permWrap"; w.innerHTML = '<div id="permCard" role="dialog" aria-label="Permissions"></div>'; document.body.appendChild(w);
        w.addEventListener("mousedown", e => { if (e.target === w) close(); });
        w.addEventListener("click", e => { const el = e.target.closest("[data-pm]"); if (el) act(el); });
        w.addEventListener("keydown", e => { if (e.key === "Enter" && /^pmAdd/.test(e.target.id)) addPerson(); });
        document.addEventListener("keydown", e => { if (e.key === "Escape" && UI.open) close(); });
        window.addEventListener("beforeunload", e => { if (UI.open && dirty()) e.preventDefault(); });
        return w;
    }
    const box = (m, i) => {
        const lock = LOCKED[i.key], on = m === OWNER || (m === "*" ? UI.draft.everyone[i.key] === true : resolve(UI.draft, m, i.key)) && !lock;
        const who = m === "*" ? "Everyone" : m === OWNER ? "Faik" : nameOf(m);
        if (m === OWNER) return '<span class="pm-k on" title="' + esc("Faik: " + i.label + ". You always have everything.") + '">✓</span>';
        if (lock) return '<span class="pm-k lock" title="' + esc(i.label + ": only you. " + lock) + '">🔒</span>';
        const own = m !== "*" && typeof UI.draft.people[m].set[i.key] === "boolean", chg = cellChanged(m, i.key);
        const tip = who + ": " + i.label + " is " + (on ? "shown" : "hidden") + (m === "*" ? "" : own ? " (set for this person)" : " (same as Everyone)") + (chg ? ". Not saved yet" : "") + ". Click to " + (on ? "hide" : "show") + ".";
        return '<button type="button" role="checkbox" aria-checked="' + on + '" class="pm-k' + (on ? " on" : "") + (own ? " own" : "") + (chg ? " chg" : "") + '" data-pm="cell" data-m="' + esc(m) + '" data-k="' + esc(i.key) + '" title="' + esc(tip) + '" aria-label="' + esc(tip) + '">✓</button>';
    };
    const arrow = (s, c) => s.col === c ? (s.dir > 0 ? " ▲" : " ▼") : "";
    const aria = (s, c) => s.col === c ? ' aria-sort="' + (s.dir > 0 ? "ascending" : "descending") + '"' : "";
    function gridHtml() {
        const cat = catalogue(), s = UI.sort;
        const ppl = Object.keys(UI.draft.people).sort((a, b) => {
            const byName = nameOf(a).localeCompare(nameOf(b)) || a.localeCompare(b);
            return s.col === "name" ? byName * s.dir : (resolve(UI.draft, b, s.col) - resolve(UI.draft, a, s.col)) * s.dir || byName;
        });
        const row = (m, cls, name) => '<tr class="' + cls + '"><td class="pm-n">' + name + "</td>" + cat.map(g => g.items.map((i, n) => "<td" + (n ? "" : ' class="pm-s"') + ">" + box(m, i) + "</td>").join("")).join("") + "</tr>";
        return '<div class="pm-grid" id="pmGrid"><table><thead><tr><th class="pm-n" rowspan="2" data-pm="sort" data-c="name"' + aria(s, "name") + ' title="Click to sort by name; click again to turn the order round">Person' + arrow(s, "name") + "</th>"
            + cat.map(g => '<th class="pm-g" colspan="' + g.items.length + '" title="' + esc(g.label) + '">' + esc(g.label) + "</th>").join("") + "</tr><tr>"
            + cat.map(g => g.items.map((i, n) => '<th class="pm-c' + (n ? "" : " pm-s") + '" data-pm="sort" data-c="' + esc(i.key) + '"' + aria(s, i.key) + ' title="' + esc(i.label + (i.tip ? ": " + i.tip : "") + " Click to bring the people who have it to the top; click again to turn the order round.") + '"><span>' + esc(i.label) + arrow(s, i.key) + "</span></th>").join("")).join("") + "</tr></thead><tbody>"
            + row("*", "pm-all", '<span title="What a person sees unless they have a choice of their own. Also what somebody new sees.">Everyone (default)</span>') + row(OWNER, "", "Faik (you)")
            + ppl.map(m => row(m, UI.person === m ? "pm-sel" : "", '<button type="button" data-pm="person" data-m="' + esc(m) + '" title="' + esc(m + ". Click to see just this person.") + '">' + esc(nameOf(m)) + "</button>")).join("") + "</tbody></table></div>"
            + '<div class="pm-key pm-dim"><span class="i"><span class="pm-k on">✓</span> can see, same as Everyone</span><span class="i"><span class="pm-k on own">✓</span> can see, set for this person</span><span class="i"><span class="pm-k own"></span> hidden, set for this person</span><span class="i"><span class="pm-k"></span> hidden</span><span class="i"><span class="pm-k lock">🔒</span> only you for now</span><span class="i"><span class="pm-k chg"></span> not saved yet</span></div>';
    }
    function personHtml() {
        const m = UI.person, p = UI.draft.people[m]; if (!p) return "";
        const own = Object.keys(p.set).length, n = items().filter(i => !LOCKED[i.key] && resolve(UI.draft, m, i.key)).length;
        return '<div class="pm-pane" id="pmPerson"><div class="pm-top" style="margin:0"><h4>' + esc(nameOf(m)) + '</h4><span class="pm-dim">' + esc(m) + " · sees " + n + " of " + (items().length - Object.keys(LOCKED).length) + " · " + (own ? own + " set for this person" : "same as Everyone") + '</span><span class="pm-sp"></span>'
            + '<button type="button" data-pm="visits" aria-expanded="' + UI.showVisits + '" title="When this person used the tool. Click again to put it away.">' + (UI.showVisits ? "Hide user history" : "User history") + '</button><button type="button" data-pm="reset"' + (own ? "" : " disabled") + ' title="Remove every choice made for this person, so they see what Everyone sees">Same as Everyone</button><button type="button" data-pm="personClose">Close</button></div>'
            + '<div class="pm-cols">' + catalogue().map(g => '<div class="pm-grp"><b>' + esc(g.label) + "</b>" + g.items.map(i => '<div class="pm-line">' + box(m, i) + "<span" + (LOCKED[i.key] ? ' class="pm-dim"' : ' data-pm="cell" data-m="' + esc(m) + '" data-k="' + esc(i.key) + '"') + ">" + esc(i.label) + "</span></div>").join("") + "</div>").join("") + "</div></div>";
    }
    // The visits of the person picked, under their ticks.
    async function loadVisits(m) {
        UI.visits[m] = { busy: true }; draw();
        try { UI.visits[m] = { rows: (await call("/visits?email=" + encodeURIComponent(m))).visits || [] }; }
        catch (e) { UI.visits[m] = { err: String((e && e.message) || e) }; }
        draw();
    }
    const tabName = k => labelOf(k);
    const mins = r => Math.max(0, Math.round((new Date(r.last) - new Date(r.at)) / 60000));
    const long = n => n < 1 ? "under a minute" : n < 60 ? n + " min" : Math.floor(n / 60) + " h" + (n % 60 ? " " + (n % 60) + " min" : "");
    function visitsHtml() {
        const m = UI.person, v = UI.visits[m] || { busy: true }, s = UI.vsort, rows = v.rows || [];
        const val = (r, c) => c === "mins" ? mins(r) : c === "tabs" ? r.tabs.length : String(r[c]);
        const list = rows.slice().sort((a, b) => { const x = val(a, s.col), y = val(b, s.col); return (typeof x === "number" ? x - y : x.localeCompare(y)) * s.dir || String(b.at).localeCompare(String(a.at)); });
        const th = (c, l) => '<th data-pm="vsort" data-c="' + c + '"' + aria(s, c) + ' title="Click to sort; click again to turn the order round">' + l + arrow(s, c) + "</th>";
        const since = Date.now() - 30 * 864e5, month = rows.filter(r => new Date(r.at) > since).length;
        return '<div class="pm-pane" id="pmVisits"><div class="pm-top" style="margin:0"><h4>When ' + esc(nameOf(m)) + ' used the tool</h4><span class="pm-dim">' + (rows.length ? "last used " + esc(when(rows[0].last)) + " · " + month + (month === 1 ? " visit" : " visits") + " in the last 30 days" : "") + '</span><span class="pm-sp"></span><button type="button" data-pm="visitsAgain"' + (v.busy ? " disabled" : "") + '>Refresh</button><button type="button" data-pm="visits">Close</button></div>'
            + (v.err ? '<div class="pm-bad" style="margin-top:8px">Not read. ' + esc(v.err) + "</div>" : v.busy ? '<div class="pm-dim" style="margin-top:8px">Reading…</div>' : !rows.length ? '<div class="pm-dim" style="margin-top:8px">No visits recorded yet.</div>'
                : '<div class="pm-hist pm-vis"><table><thead><tr>' + th("at", "Opened the tool") + th("last", "Last active") + th("mins", "Time in the tool") + th("tabs", "Tabs opened") + "</tr></thead><tbody>" + list.map(r => "<tr><td>" + esc(when(r.at)) + "</td><td>" + esc(when(r.last)) + "</td><td>" + long(mins(r)) + "</td><td>" + (r.tabs.length ? "<b>" + r.tabs.length + "</b> · " + esc(r.tabs.map(tabName).join(", ")) : "") + "</td></tr>").join("") + "</tbody></table></div>"
                + '<div class="pm-dim" style="margin-top:8px">A break of more than half an hour starts a new visit. Kept for 12 months; the latest 500 are shown.</div>') + "</div>";
    }
    const WORD = v => v === true ? "Shown" : v === false ? "Hidden" : "Same as Everyone";
    function histHtml() {
        const s = UI.hsort, val = (r, c) => c === "at" ? r.at : c === "who" ? (r.who === "*" ? "Everyone" : nameOf(r.who)) : c === "what" ? labelOf(r.key) : WORD(r[c]);
        const list = UI.log.slice().sort((a, b) => String(val(a, s.col)).localeCompare(String(val(b, s.col))) * s.dir);
        const th = (c, l) => '<th data-pm="hsort" data-c="' + c + '"' + aria(s, c) + ' title="Click to sort; click again to turn the order round">' + l + arrow(s, c) + "</th>";
        return '<div class="pm-pane" id="pmHist"><div class="pm-top" style="margin:0"><h4>Change history</h4><span class="pm-dim">the last 1,000 changes</span><span class="pm-sp"></span><button type="button" data-pm="hist">Close</button></div>'
            + (list.length ? '<div class="pm-hist"><table><thead><tr>' + th("at", "When") + th("who", "Person") + th("what", "Tab or button") + th("from", "Was") + th("to", "Now") + "</tr></thead><tbody>" + list.map(r => "<tr><td>" + esc(when(r.at)) + "</td><td>" + esc(val(r, "who")) + "</td><td>" + esc(labelOf(r.key)) + "</td><td>" + WORD(r.from) + "</td><td>" + WORD(r.to) + "</td></tr>").join("") + "</tbody></table></div>" : '<div class="pm-dim" style="margin-top:8px">Nothing has been changed yet.</div>') + "</div>";
    }
    function draw() {
        const card = document.getElementById("permCard"); if (!card || !UI.open) return;
        const g0 = document.getElementById("pmGrid"), keep = g0 ? [g0.scrollLeft, g0.scrollTop] : null, lists = () => ["#pmVisits .pm-hist", "#pmHist .pm-hist"].map(q => card.querySelector(q)), hk = lists().map(x => x ? x.scrollTop : 0), top = card.scrollTop;
        const f = document.activeElement, fk = f && f.dataset && f.dataset.pm === "cell" && f.tagName === "BUTTON" ? [f.dataset.m, f.dataset.k, !!f.closest("#pmPerson")] : null;
        const typed = ["pmAddMail", "pmAddName"].map(id => (document.getElementById(id) || {}).value || "");
        const d = dirty(), n = d ? changes() : 0;
        let h = '<div class="pm-top"><h3>Permissions</h3><span class="pm-dim">Who sees which tab, button and section. Only you can open this.</span><span class="pm-sp"></span>'
            + (UI.draft ? '<button type="button" data-pm="add">Add a person</button><button type="button" data-pm="hist">Change history</button>' : "") + '<button type="button" data-pm="close" aria-label="Close">Close ✕</button></div>';
        if (UI.err) h += '<div class="pm-bar"><span class="pm-bad">' + esc(UI.err) + "</span>" + (UI.draft ? "" : '<button type="button" data-pm="retry">Try again</button>') + "</div>";
        if (!UI.draft) { if (!UI.err) h += '<div class="pm-bar pm-dim">Reading the permissions…</div>'; card.innerHTML = h; return; }
        if (UI.adding) h += '<div class="pm-bar"><label>Sign-in email <input type="text" id="pmAddMail" size="30" placeholder="name@vicair.com.au" autocomplete="off" spellcheck="false"></label><label>Name <input type="text" id="pmAddName" size="18" autocomplete="off"></label><button type="button" class="go" data-pm="addOk">Add</button><button type="button" data-pm="add">Cancel</button>' + (UI.addMsg ? '<span class="pm-bad">' + esc(UI.addMsg) + "</span>" : "") + "</div>";
        h += '<div class="pm-bar">' + (UI.asking ? '<span class="pm-bad">You have changes that are not saved.</span><button type="button" class="go" data-pm="saveClose">Save and close</button><button type="button" data-pm="dropClose">Close without saving</button><button type="button" data-pm="stay">Keep editing</button>'
            : '<button type="button" class="go" data-pm="save"' + (d && !UI.busy ? "" : " disabled") + ">" + (UI.busy === "save" ? "Saving…" : "Save changes") + '</button><button type="button" data-pm="undo"' + (d && !UI.busy ? "" : " disabled") + ">Undo all</button>"
            + (d ? '<span class="pm-bad">' + (n ? n + (n === 1 ? " change" : " changes") + " not saved yet" : "Not saved yet") + "</span>" : UI.msg ? '<span class="pm-good">' + esc(UI.msg) + "</span>" : '<span class="pm-dim">' + (UI.saved ? "Click a box to show or hide it. Click a name to see one person." : "Nothing has been saved yet: this is the access everybody has today. Click a box to show or hide it. Click a name to see one person.") + "</span>")) + "</div>";
        h += gridHtml() + (UI.person && UI.draft.people[UI.person] ? personHtml() + (UI.showVisits ? visitsHtml() : "") : "") + (UI.hist ? histHtml() : "");
        card.innerHTML = h;
        const g = document.getElementById("pmGrid"); if (keep) { g.scrollLeft = keep[0]; g.scrollTop = keep[1]; } lists().forEach((x, i) => { if (x) x.scrollTop = hk[i]; }); card.scrollTop = top;
        ["pmAddMail", "pmAddName"].forEach((id, i) => { const el = document.getElementById(id); if (el) el.value = typed[i]; });
        if (fk) { const el = Array.from(card.querySelectorAll((fk[2] ? "#pmPerson" : "#pmGrid") + " button[data-pm=cell]")).find(x => x.dataset.m === fk[0] && x.dataset.k === fk[1]); if (el) el.focus({ preventScroll: true }); }
    }
    function addPerson() {
        const m = String(document.getElementById("pmAddMail").value).trim().toLowerCase(), nm = String(document.getElementById("pmAddName").value).trim().slice(0, 60);
        UI.addMsg = !/^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+$/.test(m) ? "That does not look like an email address." : m === OWNER ? "That is you. You always have everything." : UI.draft.people[m] ? "That person is already in the list." : "";
        if (!UI.addMsg) { UI.draft.people[m] = { name: nm || m.split("@")[0], set: {} }; UI.adding = false; UI.person = m; UI.showVisits = false; UI.msg = ""; }
        draw(); if (!UI.addMsg) show("pmPerson");
    }
    const show = id => { const el = document.getElementById(id); if (el) el.scrollIntoView({ behavior: "smooth", block: "nearest" }); };
    async function act(el) {
        const a = el.dataset.pm, flip = (s, c, d) => { if (s.col === c) s.dir = -s.dir; else { s.col = c; s.dir = d; } };
        if (a === "close") return close();
        if (a === "cell") return toggle(el.dataset.m, el.dataset.k);
        if (a === "save") return save();
        if (a === "saveClose") { await save(); if (!dirty()) hide(); return; }
        if (a === "dropClose") return hide();
        if (a === "retry") return loadAll();
        if (a === "addOk") return addPerson();
        if (a === "stay") UI.asking = false;
        else if (a === "undo") { UI.draft = copy(UI.doc); UI.msg = ""; UI.err = ""; if (!UI.draft.people[UI.person]) UI.person = ""; }
        else if (a === "sort") flip(UI.sort, el.dataset.c, 1);
        else if (a === "hsort") flip(UI.hsort, el.dataset.c, el.dataset.c === "at" ? -1 : 1);
        else if (a === "person") { UI.person = UI.person === el.dataset.m ? "" : el.dataset.m; UI.showVisits = false; }
        else if (a === "personClose") UI.person = "";
        else if (a === "visitsAgain") return loadVisits(UI.person);
        else if (a === "visits") { UI.showVisits = !UI.showVisits; if (UI.showVisits) { loadVisits(UI.person).then(() => show("pmVisits")); return; } }
        else if (a === "vsort") flip(UI.vsort, el.dataset.c, -1);
        else if (a === "reset") { UI.draft.people[UI.person].set = {}; UI.msg = ""; }
        else if (a === "hist") UI.hist = !UI.hist;
        else if (a === "add") { UI.adding = !UI.adding; UI.addMsg = ""; }
        draw();
        if (a === "person" && UI.person) show("pmPerson"); else if (a === "hist" && UI.hist) show("pmHist");
        else if (a === "add" && UI.adding) document.getElementById("pmAddMail").focus();
    }
    function open() {
        if (!isOwner()) return;
        Object.assign(UI, { open: true, doc: null, draft: null, err: "", msg: "", person: "", visits: {}, showVisits: false, hist: false, adding: false, asking: false });
        const w = wrap(); colours(w); w.classList.add("on"); document.documentElement.style.overflow = "hidden";
        loadAll();
    }
    function close() { if (UI.busy === "save") return; if (dirty()) { UI.asking = true; draw(); document.getElementById("permCard").scrollTop = 0; return; } hide(); }
    function hide() { UI.open = false; UI.draft = UI.doc = null; UI.asking = false; document.getElementById("permWrap").classList.remove("on"); document.documentElement.style.overflow = ""; }
    document.addEventListener("click", e => { if (e.target.closest && e.target.closest("#permBtn")) open(); });

    window.permissions = { OWNER, cfg: CFG, can, canTab, firstTab, isOwner, check, start, opened, showNone, notice, open, close, state: ST };
})();
