/* ============================================================
   OVERDUE ACCOUNTS  (Finance → Overdue Accounts; Faik, 2026-12-10)
   Every customer whose overdue balance is not $0, who looks after it,
   and where it is on the way to being put on hold.

   The rule (Faik):
     day 40 = the due date of the oldest unpaid overdue invoice + 10 days.
              Account managers are told the account goes on hold in 5 days.
     day 45 = day 40 + 5 days. The account is on hold from that day.
     A day that lands on a weekend or a Victorian public holiday moves to
     the next working day; day 45 is counted from the day 40 that was
     actually used.
     Account manager = the Salesperson Code on the customer card.

   LIVE since 2026-12-10: the robot (scripts/accounts-emails.js) sends the emails at 1 PM
   and sets Blocked = All on day 45. THIS TAB itself sends only to the box and writes nothing.
   (Old note, true of the tab only:) Nothing runs by itself and NOTHING IS WRITTEN
   TO WIISE: no account is blocked, no Popup Note is added. The tab shows
   the list, drafts the day-40 and day-45 emails (one email for all account
   managers, one Excel file per manager with a sheet per account) and sends
   the draft only to the addresses typed in the box. Still to come, each on
   Faik's go: the daily robot 5 minutes after the Daily Snapshot (To = the
   account managers, CC = Faik + accounts receivable), a log of what was
   sent, and on day 45 Blocked = All plus the Popup Note
   "A/C PLACED ON HOLD DUE TO THE OVERDUE INVOICES" (Popup Notes is page
   50156 on Record Link, table 2000000068; unblocking stays by hand).

   OWNER-ONLY: nav link class restrictedNav + RESTRICTED_TABS (index.html).
   READ-ONLY and LIVE from Wiise with the viewer's own sign-in:
     open ledger entries     Customer_Ledger_Entries_Excel (Open = true)
     customer cards          API v2.0 customers (salespersonCode, blocked)
     account manager names   the Salespersons/Purchasers web service when it
                             is published (Code, Name, E-Mail); an email not
                             on the card is worked out as first name + first
                             letter of the surname @vicair.com.au and marked.

   The Claude API key (for the optional AI notes at the top of the email) is
   typed into the page and kept ONLY in this browser. Never put a key in
   this file: the repository is public.
   The rules live in build(), a plain function of the rows.
   Keep help.js in step when tiles, columns or controls change.
   ============================================================ */
(function () {
    "use strict";
    const WARN_DAYS = 10, HOLD_DAYS = 5, AR_MAIL = "accountsreceivable@vicair.com.au", MAIL_DOMAIN = "vicair.com.au";
    // Faik, 2026-12-10: accounts 2420 and 2302 are never put on hold, and accounts whose Salesperson Code is CLOSED or
    // INACTIVE are not touched. They stay on the list (stage "Left out") but are in no email and will never be blocked.
    const NEVER_HOLD = new Set(["2420", "2302"]), LEAVE_CODES = new Set(["CLOSED", "INACTIVE"]);
    // Account managers by code, as given by Faik 2026-12-10 (the Daily Snapshot recipients). Used when Wiise's own
    // Salespersons/Purchasers list cannot be read or does not have the code; Wiise's name wins when it has one.
    // The mailbox is the part before @vicair.com.au, from the list Faik gave on 2026-12-10. ONLY these eight are ever
    // emailed: a code that is not here has no address (it is flagged in the email), nothing is guessed from a name.
    const KNOWN_MANAGERS = { PB: ["Peter Burrows", "peterb"], DW: ["Daniel Wood", "danielw"], PW: ["Peter Wood", "peterw"], NP: ["Nathan Plose", "nathanp"], CB: ["Corey Bell", "coreyb"],
        KC: ["Kaleb Corben", "kalebc"], RR: ["Richard Rainford", "techsales"], SM: ["Sebastian Mackiewicz", "sebastianm"] };
    const HOLD_NOTE = "A/C PLACED ON HOLD DUE TO THE OVERDUE INVOICES";
    const $ = id => document.getElementById(id);
    const esc = s => escapeHtml(s == null ? "" : String(s));
    const cents = n => Math.round((Number(n) || 0) * 100);
    const r2 = n => cents(n) / 100;
    const isoDay = s => { const d = String(s || "").slice(0, 10); return d && d > "1900" ? d : ""; };
    const utc = iso => new Date(iso + "T00:00:00Z");
    const dayDiff = (a, b) => Math.round((utc(b) - utc(a)) / 86400000);
    const addDays = (iso, n) => new Date(utc(iso).getTime() + n * 86400000).toISOString().slice(0, 10);
    const melToday = () => new Date().toLocaleDateString("en-CA", { timeZone: "Australia/Melbourne" });
    const plural = (n, w, ws) => fmtInt(n) + " " + (n === 1 ? w : ws || w + "s");
    const STAGES = {
        hold:    { label: "Day 45: on hold",          tint: "k-gpp",  tip: "Day 45 has been reached: the account is due to be on hold." },
        warn:    { label: "Day 40: warning",          tint: "k-loc",  tip: "Day 40 has been reached, day 45 has not: the account manager has 5 days to get it paid." },
        overdue: { label: "Overdue, before day 40",   tint: "k-avg",  tip: "Past its due date but not yet 10 days past it." },
        skip:    { label: "Left out: never on hold",   tint: "k-inv",  tip: "Account 2420 or 2302, or an account whose Salesperson Code is CLOSED or INACTIVE. Listed for information only: not in the emails and never put on hold." },
        credit:  { label: "Overdue balance is a credit", tint: "k-inv", tip: "Nothing overdue is owed: payments or credit notes that are not applied make the overdue balance less than $0. Not in the emails." },
    };
    const STAGE_ORDER = ["hold", "warn", "overdue", "skip", "credit"];

    // ---------------------------------------------------------------
    // build(raw, today, holidays) → model. Pure: no page, no Wiise.
    //   raw.cle    open ledger rows (Customer_Ledger_Entries_Excel names)
    //   raw.cust   API v2.0 customers { number, displayName, salespersonCode, blocked }
    //   raw.sp     [{ code, name, email }] from Wiise (may be empty)
    //   holidays   Set of "yyyy-mm-dd"
    // ---------------------------------------------------------------
    function build(raw, today, holidays) {
        const off = iso => { const d = utc(iso).getUTCDay(); return d === 0 || d === 6 || (holidays && holidays.has(iso)); };
        const roll = iso => { let d = iso; for (let i = 0; i < 30 && off(d); i++) d = addDays(d, 1); return d; };
        const cust = new Map((raw.cust || []).map(c => [String(c.number), c]));
        const people = new Map();
        for (const p of Object.keys(KNOWN_MANAGERS).map(k => ({ code: k, name: KNOWN_MANAGERS[k][0], email: "" })).concat(raw.sp || [])) {
            const code = String(p.code || "").trim().toUpperCase(); if (!code) continue;
            const name = String(p.name || "").trim() || (people.get(code) || {}).name || "", parts = name.toLowerCase().replace(/[^a-z\s'-]/g, "").split(/\s+/).filter(Boolean);
            let email = String(p.email || "").trim().toLowerCase(), guessed = false;
            // A code is a person when it is the initials of the name (DW = Daniel Wood). Wiise also has codes that are not
            // people (CLOSED, INACTIVE, NO AM = "No Account Manager Required"): nobody is emailed for those.
            const person = parts.length >= 2 && (parts[0][0] + parts[parts.length - 1][0]).toUpperCase() === code;
            if (KNOWN_MANAGERS[code]) email = KNOWN_MANAGERS[code][1] + "@" + MAIL_DOMAIN;
            people.set(code, { code, name, email, guessed, person: person || !!email });
        }
        const sp = code => { const k = String(code || "").trim().toUpperCase(); return k ? people.get(k) || { code: k, name: "", email: "", guessed: false, person: false } : null; };

        const by = new Map();
        for (const r of raw.cle || []) {
            const rem = Number(r.Remaining_Amt_LCY) || 0; if (!cents(rem)) continue;
            const no = String(r.Customer_No || ""); if (!no) continue;
            const due = isoDay(r.Due_Date), e = {
                id: r.Entry_No, date: isoDay(r.Posting_Date), docDate: isoDay(r.Document_Date), type: String(r.Document_Type || "").trim() || "Other", no: String(r.Document_No || ""),
                desc: String(r.Description || "").trim(), ext: String(r.External_Document_No || "").trim(), branch: String(r.Global_Dimension_1_Code || "").trim(),
                amt: Number(r.Amount_LCY) || 0, rem, due, overdue: !!due && due < today, days: due ? dayDiff(due, today) : null, name: String(r.Customer_Name || "").trim(),
            };
            if (!by.has(no)) by.set(no, []); by.get(no).push(e);
        }
        const accounts = [];
        for (const [no, list] of by) {
            const od = list.filter(e => e.overdue), overdueBal = od.reduce((t, e) => t + cents(e.rem), 0) / 100;
            if (!cents(overdueBal)) continue;                                   // Faik: any account whose overdue balance is not $0
            const c = cust.get(no) || {}, owed = od.filter(e => e.rem > 0).sort((a, b) => a.due.localeCompare(b.due) || a.id - b.id), oldest = owed[0] || null;
            const a = {
                no, name: String(c.displayName || (list.find(e => e.name) || {}).name || "").trim(), code: String(c.salespersonCode || "").trim().toUpperCase(),
                blocked: String(c.blocked || "").replace(/_x0020_/g, " ").trim(), balance: list.reduce((t, e) => t + cents(e.rem), 0) / 100, overdueBal, entries: od.sort((x, y) => x.due.localeCompare(y.due) || x.id - y.id),
                notDue: list.filter(e => !e.overdue), oldest, days: oldest ? oldest.days : null, warnDay: "", holdDay: "", stage: "credit",
            };
            a.sp = sp(a.code);
            if (oldest) {
                a.warnDay = roll(addDays(oldest.due, WARN_DAYS)); a.holdDay = roll(addDays(a.warnDay, HOLD_DAYS));
                a.stage = today >= a.holdDay ? "hold" : today >= a.warnDay ? "warn" : "overdue";
                if (NEVER_HOLD.has(no) || LEAVE_CODES.has(a.code)) a.stage = "skip";
            }
            accounts.push(a);
        }
        accounts.sort((x, y) => STAGE_ORDER.indexOf(x.stage) - STAGE_ORDER.indexOf(y.stage) || y.overdueBal - x.overdueBal);
        const tot = f => { const l = accounts.filter(f); return { n: l.length, amt: l.reduce((t, a) => t + cents(a.overdueBal), 0) / 100 }; };
        return { today, accounts, people, sp, workingDay: !off(today),
            all: tot(() => true), hold: tot(a => a.stage === "hold"), warn: tot(a => a.stage === "warn"), overdue: tot(a => a.stage === "overdue"), credit: tot(a => a.stage === "credit"), skip: tot(a => a.stage === "skip"),
            noMgr: tot(a => a.stage !== "credit" && a.stage !== "skip" && (!a.sp || !a.sp.email)), notBlocked: tot(a => a.stage === "hold" && a.blocked !== "All") };
    }

    // The accounts one email covers, grouped by account manager.
    //   kind  "40" (warning) or "45" (on hold);  scope "today" (reaching that day today) or "all" (everyone at that stage)
    function mailOf(M, kind, scope) {
        const list = Array.isArray(scope) ? scope : M.accounts.filter(a => kind === "40" ? (scope === "today" ? a.warnDay === M.today : a.stage === "warn") : (scope === "today" ? a.holdDay === M.today : a.stage === "hold"));
        const g = new Map();
        for (const a of list) { const k = a.code || ""; if (!g.has(k)) g.set(k, { code: k, sp: a.sp, accounts: [], total: 0 }); const x = g.get(k); x.accounts.push(a); x.total = r2(x.total + a.overdueBal); }
        const groups = [...g.values()].sort((x, y) => (x.code ? 0 : 1) - (y.code ? 0 : 1) || mgrName(x).localeCompare(mgrName(y)));
        for (const x of groups) x.accounts.sort((p, q) => q.overdueBal - p.overdueBal);
        return { kind, scope: Array.isArray(scope) ? "list" : scope, groups, n: list.length, total: list.reduce((t, a) => t + cents(a.overdueBal), 0) / 100,
            to: [...new Set(groups.map(x => x.sp && x.sp.email).filter(Boolean))], noMail: groups.filter(x => !x.sp || !x.sp.email) };
    }
    const mgrName = g => !g.code ? "No account manager" : (g.sp && g.sp.name ? g.sp.name + " (" + g.code + ")" : g.code);

    // ---------------------------------------------------------------
    // Reading Wiise
    // ---------------------------------------------------------------
    const S = { status: "idle", err: "", notes: [], model: null, at: "", f: { stage: "", sp: "", q: "" }, sort: { key: "stage", dir: "asc" }, open: new Set(), mail: { kind: "40", scope: "all" } };
    const allowed = () => typeof currentSignInName === "function" && currentSignInName() === RESTRICTED_NAV_OWNER;

    async function load() {
        if (!allowed() || S.status === "loading") return;
        S.status = "loading"; S.err = ""; S.notes = []; AI.notes = null; AI.err = ""; AI.note = ""; render();
        showBusy("Loading overdue accounts", "Reading open customer ledger entries from Wiise…"); setBusyProgress(0, true);
        try {
            const od = BC_ODATA_URL + "/Company('" + encodeURIComponent(await bcGetCompanyInternalName()) + "')/";
            const v2 = BC_API_URL + "/companies(" + (await bcGetCompanyId()) + ")/";
            const md = await bcGetODataMetadata();
            let done = 0; const step = (label, p, optional) => p.then(r => r, e => { if (!optional) throw e; console.warn("[Overdue] " + label + " not read:", e); S.notes.push(label + " could not be read (" + String(e.message || e).slice(0, 90) + ")"); return null; })
                .then(r => { done++; setBusyProgress(done / 3 * 0.9); return r; });
            // Salespersons/Purchasers: only when somebody has published it as a web service
            const spName = Object.keys(md.entitySets).find(n => /sales.?pe(rson|ople).*purch/i.test(n)) || Object.keys(md.entitySets).find(n => /^sales.?pe(rson|ople)s?$/i.test(n));
            let spF = null;
            if (spName) { const fields = md.entityTypes[md.entitySets[spName]] || [], ff = p => bcFindField(fields, p); spF = { code: ff([/^Code$/i]), name: ff([/^Name$/i]), email: ff([/^E_?Mail$/i, /^Email$/i]) }; if (!spF.code || !spF.name) spF = null; }
            const [cle, cust, spRows] = await Promise.all([
                step("Open ledger entries", bcFetchAll(od + "Customer_Ledger_Entries_Excel?$filter=" + encodeURIComponent("Open eq true"), "Open ledger entries")),
                step("Customer cards", bcFetchAll(v2 + "customers?$select=number,displayName,salespersonCode,blocked", "Customer cards"), true),
                step("Account manager names", spF ? bcFetchAll(od + spName, "Account managers") : Promise.resolve(null), true),
            ]);
            if (!cust) S.notes.push("Without the customer cards the account manager and the Blocked setting are not known");
            if (!spF) S.notes.push("Account manager names and emails are not available yet: publish the Salespersons/Purchasers page (14) as a web service in Wiise. Until then only the codes are shown and no email address is known");
            const holidays = typeof VIC_PUBLIC_HOLIDAYS !== "undefined" ? VIC_PUBLIC_HOLIDAYS : new Set();
            S.model = build({ cle, cust: cust || [], sp: (spRows || []).map(r => ({ code: r[spF.code], name: r[spF.name], email: spF.email ? r[spF.email] : "" })) }, melToday(), holidays);
            S.at = new Date().toLocaleTimeString("en-AU", { timeZone: "Australia/Melbourne", hour: "2-digit", minute: "2-digit" });
            S.status = "ready"; setBusyProgress(1);
        } catch (e) {
            console.error("[Overdue] load failed:", e);
            S.status = "error"; S.err = String(e && e.message || e);
        } finally {
            try { if (S.status === "ready") await finishBusy(); } catch (_) {}
            hideBusy(); hideBCProgress(); render();
        }
    }

    // ---------------------------------------------------------------
    // The emails (drafted here; from this tab they go only to the addresses in the box. The robot sends the real ones.)
    // ---------------------------------------------------------------
    const AI_KEY = "bcstOverdueAiKey", AI_TO = "bcstOverdueSendTo", AI_MODEL = "claude-opus-5-5", AI_SDK = "https://cdn.jsdelivr.net/npm/@anthropic-ai/sdk@0.136.0/+esm";
    const AI = { busy: "", err: "", note: "", notes: null, notesFor: "", keyEdit: false, drawn: null, to: (() => { try { return localStorage.getItem(AI_TO); } catch (e) { return null; } })() };
    const aiKey = () => { try { return localStorage.getItem(AI_KEY) || ""; } catch (e) { return ""; } };
    const myMail = () => { try { const a = bcMsalInstance.getAllAccounts()[0]; return a ? String(a.username || "").toLowerCase() : ""; } catch (e) { return ""; } };
    const sendToText = () => AI.to == null ? myMail() : AI.to;
    const sendTo = () => { const all = sendToText().split(/[\s,;]+/).map(a => a.trim().toLowerCase()).filter(Boolean), good = a => /^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(a);
        return { ok: [...new Set(all.filter(good))], bad: all.filter(a => !good(a)) }; };
    const mailKey = () => S.mail.kind + "|" + S.mail.scope;
    const dShort = iso => { const d = utc(iso), p = o => d.toLocaleDateString("en-AU", Object.assign({ timeZone: "UTC" }, o)); return p({ weekday: "short" }) + ", " + d.getUTCDate() + " " + p({ month: "short" }); };
    const subjectOf = (M, mm) => "Overdue Accounts · " + dShort(M.today) + " · " + (mm.kind === "40" ? "40 Days · On Hold In 5 Days" : "45 Days · Now On Hold") + " · " + plural(mm.n, "Account") + " · " + fmtMoneyFull(mm.total);

    const AI_WIDTH = 1200;
    function pageColours() {
        const hex = (rgb, fb) => { const m = /(\d+)\D+(\d+)\D+(\d+)/.exec(rgb || ""); return m && !/,\s*0\)$/.test(rgb) ? "#" + [1, 2, 3].map(i => (+m[i]).toString(16).padStart(2, "0")).join("") : fb; };
        try { const cs = getComputedStyle(document.body); return { page: hex(cs.backgroundColor, "#ffffff"), ink: hex(cs.color, "#1f2430") }; } catch (e) { return { page: "#ffffff", ink: "#1f2430" }; }
    }
    // Same look as the Daily Snapshot and Trade A/C emails: Calibri 11pt, one centred column, pale bordered cards.
    function mailHtml(M, mm, notes, col) {
        col = col || { page: "#ffffff", ink: "#1f2430" };
        const mix = (a, b, t) => "#" + [1, 3, 5].map(i => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, "0")).join("");
        const page = col.page, ink = col.ink, light = [1, 3, 5].reduce((s, i) => s + parseInt(page.slice(i, i + 2), 16), 0) / 3 > 128;
        const outer = mix(page, ink, 0.16), card = light ? mix(page, "#ffffff", 0.7) : mix(page, ink, 0.07), line = mix(page, ink, 0.28), soft = mix(ink, card, 0.38), band = mix(card, ink, 0.06);
        const FONT = "font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt;color:" + ink + ";";
        const gap = h => '<tr><td height="' + h + '" style="height:' + h + 'px;font-size:1px;line-height:1px;">&nbsp;</td></tr>';
        const space = h => '<div style="height:' + h + 'px;line-height:' + h + 'px;font-size:1px;">&nbsp;</div>';
        const cardRow = (inner, edge) => '<tr><td align="left" bgcolor="' + card + '" style="background-color:' + card + ";border:1px solid " + line + ";" + (edge ? "border-left:5px solid " + edge + ";" : "") + 'padding:20px 24px 18px;">' + inner + "</td></tr>";
        const title = t => '<div style="' + FONT + 'font-size:14pt;font-weight:700;letter-spacing:.3px;">' + t + "</div>";
        const small = t => '<div style="' + FONT + "font-size:10pt;color:" + soft + ';padding-top:3px;">' + t + "</div>";
        const para = (t, more) => '<div style="' + FONT + "line-height:1.5;" + (more || "") + '">' + t + "</div>";
        const th = (t, num) => '<td align="' + (num ? "right" : "left") + '" bgcolor="' + band + '" style="background-color:' + band + ";" + FONT + "font-size:8.5pt;font-weight:700;letter-spacing:.5px;text-transform:uppercase;color:" + soft + ";padding:7px 10px;border-bottom:1px solid " + line + ';">' + t + "</td>";
        const td = (t, num, bold, last) => '<td align="' + (num ? "right" : "left") + '" valign="top" style="' + FONT + (bold ? "font-weight:700;" : "") + "padding:7px 10px;" + (last ? "" : "border-bottom:1px solid " + mix(card, line, 0.5) + ";") + (num ? "white-space:nowrap;" : "") + '">' + t + "</td>";
        const is40 = mm.kind === "40", fig = (label, value, sub, last) => '<td width="33%" valign="top" style="width:33%;padding:14px 16px;' + (last ? "" : "border-right:1px solid " + line + ";") + '">'
            + '<div style="' + FONT + "font-size:8.5pt;font-weight:700;letter-spacing:.6px;text-transform:uppercase;color:" + soft + ';">' + esc(label) + "</div>"
            + '<div style="' + FONT + 'font-size:16pt;font-weight:700;padding-top:4px;">' + esc(value) + "</div>"
            + '<div style="' + FONT + "font-size:9.5pt;color:" + soft + ';padding-top:2px;">' + esc(sub) + "</div></td>";
        const intro = is40
            ? "Please see the accounts below. Each has an overdue payment that has reached <strong>40 days</strong> (its oldest unpaid invoice is " + WARN_DAYS + " days or more past its due date)."
            : "Please see the accounts below.";
        // The one sentence that must not be missed stands on its own line, bold and in red (Faik, 2026-12-10).
        const key = is40
            ? "If payment is not received within " + HOLD_DAYS + " days, these accounts will be put on hold."
            : mm.info ? "Each has an overdue payment that is already past 45 days. Accounts receivable is reviewing these accounts and will place them on hold where the overdue amount stays unpaid."
            : "Each has an overdue payment that has reached 45 days and has been put on hold as of today. Nothing can be shipped or invoiced on these accounts until the overdue amount is paid.";
        // Faik, 2026-12-10: replies go to accounts receivable only, never to him (the email is sent from his mailbox).
        const replyNote = '<div style="' + FONT + 'font-weight:700;line-height:1.45;">Please reply to accounts receivable only: <a href="mailto:' + AR_MAIL + '" style="color:' + ink + ';">' + AR_MAIL + "</a>. Do not reply to Faik (" + esc(RESTRICTED_NAV_OWNER) + ").</div>";
        const after = is40 ? "The date each one goes on hold is shown next to it." : "";
        const strike = '<div style="' + FONT + 'font-size:12.5pt;font-weight:700;line-height:1.45;color:#b3261e;">' + esc(key) + "</div>";
        let rows = cardRow(title(is40 ? "Overdue Accounts: 40 Days, On Hold In 5 Days" : mm.info ? "Overdue Accounts: Past 45 Days" : "Overdue Accounts: 45 Days, Now On Hold") + small(esc(fmtDate(M.today)) + " &nbsp;·&nbsp; figures read from Wiise" + (S.at ? " at " + esc(S.at) : ""))
                + space(16) + para("Good morning team,") + space(10) + para(intro) + space(12) + strike + space(12) + (after ? para(after) + space(12) : "") + replyNote)
            + gap(20) + '<tr><td bgcolor="' + page + '" style="background-color:' + page + ";border:1px solid " + line + ';padding:0;"><table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
            + fig(is40 ? "Accounts at 40 days" : mm.info ? "Accounts past 45 days" : "Accounts put on hold", fmtInt(mm.n), "see the list below") + fig("Total overdue", fmtMoneyFull(mm.total), "on these accounts")
            + fig("Account managers", fmtInt(mm.groups.filter(g => g.code).length), mm.groups.some(g => !g.code) ? plural(mm.groups.find(g => !g.code).accounts.length, "account") + " with no account manager" : "every account has one", true) + "</tr></table></td></tr>";
        if (notes && notes.length) rows += gap(24) + cardRow(title("In Short") + space(12) + '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%">'
            + notes.map((n, j) => '<tr><td valign="top" width="22" style="width:22px;' + FONT + "line-height:1.5;padding:0 0 " + (j === notes.length - 1 ? 0 : 8) + 'px;">&bull;</td><td valign="top" style="' + FONT + "line-height:1.5;padding:0 0 " + (j === notes.length - 1 ? 0 : 8) + 'px;">' + esc(n) + "</td></tr>").join("") + "</table>");
        if (!mm.n) rows += gap(24) + cardRow(para("No account " + (is40 ? "reaches 40 days" : "reaches 45 days") + (mm.scope === "today" ? " today." : " at the moment.")));
        for (const g of mm.groups) {
            const none = !g.code, noMail = !none && (!g.sp || !g.sp.email);
            const head = title(esc(mgrName(g))) + small(plural(g.accounts.length, "account") + " &nbsp;·&nbsp; " + esc(fmtMoneyFull(g.total)) + " overdue"
                + (none ? " &nbsp;·&nbsp; <strong>no Salesperson Code on the customer card: please assign an account manager</strong>" : noMail ? " &nbsp;·&nbsp; <strong>" + (g.sp && g.sp.person ? "no email address on file for this account manager, so nobody was emailed for these accounts" : g.sp && g.sp.name ? "this code is not a person, so these accounts have no account manager" : "no email address known for this code") + "</strong>" : ""));
            const body = g.accounts.map((a, j) => { const last = false; return "<tr>" + td(esc(a.no)) + td(esc(a.name), false, true) + td(a.oldest ? esc(a.oldest.no) : "") + td(a.oldest ? esc(fmtDate(a.oldest.due)) : "")
                + td(a.days == null ? "" : fmtInt(a.days), true) + td(esc(fmtDate(is40 ? a.holdDay : a.holdDay)), false) + td(esc(fmtMoneyFull(a.overdueBal)), true, true) + "</tr>"; }).join("")
                + "<tr>" + td("Total", false, true, true) + td("", false, false, true) + td("", false, false, true) + td("", false, false, true) + td("", true, false, true) + td("", false, false, true) + td(esc(fmtMoneyFull(g.total)), true, true, true) + "</tr>";
            rows += gap(24) + cardRow(head + space(14) + '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="border:1px solid ' + line + ';"><tr>'
                + th("Account") + th("Customer") + th("Oldest overdue invoice") + th("Due date") + th("Days past due", true) + th(is40 ? "On hold from" : mm.info ? "Reached day 45" : "On hold since") + th("Overdue amount", true) + "</tr>" + body + "</table>", none || noMail ? "#e65100" : null);
        }
        rows += gap(22) + '<tr><td align="center" style="' + FONT + "font-size:9.5pt;line-height:1.5;color:" + mix(ink, outer, 0.3) + ';padding:0 24px;">Attached: one Excel file per account manager, with a sheet for each account listing its overdue ledger entries.<br>'
            + "Day 40 is the due date of the oldest unpaid invoice plus " + WARN_DAYS + " days; day 45 is " + HOLD_DAYS + " days after that. A day on a weekend or public holiday moves to the next working day.</td></tr>";
        return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" bgcolor="' + outer + '" style="background-color:' + outer + ';"><tr><td align="center" style="padding:22px 14px 28px;">'
            + '<table role="presentation" align="center" cellpadding="0" cellspacing="0" border="0" width="' + AI_WIDTH + '" style="width:' + AI_WIDTH + 'px;max-width:100%;margin:0 auto;">' + rows + "</table></td></tr></table>";
    }
    const emailDoc = inner => '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"></head><body style="margin:0;padding:0;">' + inner + "</body></html>";

    // One Excel file per account manager: a Summary sheet, then a sheet per account with its overdue ledger entries.
    function workbooksOf(M, mm) {
        const clean = s => String(s).replace(/[\\\/:*?"<>|\[\]]/g, " ").replace(/\s+/g, " ").trim();
        return mm.groups.map(g => {
            const wb = XLSX.utils.book_new(), used = new Set();
            const sheet = (name, rows, widths, money) => { let n = clean(name).slice(0, 31) || "Sheet"; for (let i = 2; used.has(n.toLowerCase()); i++) n = clean(name).slice(0, 28) + " " + i; used.add(n.toLowerCase());
                const ws = XLSX.utils.aoa_to_sheet(rows); ws["!cols"] = widths.map(w => ({ wch: w }));
                for (const c of money || []) for (let r = 0; ; r++) { const ref = XLSX.utils.encode_cell({ r: r, c: c }), cell = ws[ref]; if (r > XLSX.utils.decode_range(ws["!ref"]).e.r) break; if (cell && cell.t === "n") cell.z = '"$"#,##0.00'; }      // money columns show as $1,234.56 (Faik, 2026-12-10)
                XLSX.utils.book_append_sheet(wb, ws, n); };
            sheet("Summary", [["Overdue accounts: " + mgrName(g)], [(mm.kind === "40" ? "40 days: on hold in 5 days" : "45 days: now on hold") + " · as at " + fmtDate(M.today)], [],
                ["Account", "Customer", "Blocked now", "Oldest overdue invoice", "Due date", "Days past due", "Day 40 (warning)", "Day 45 (on hold)", "Overdue amount", "Total balance"]]
                .concat(g.accounts.map(a => [a.no, a.name, a.blocked || "", a.oldest ? a.oldest.no : "", a.oldest ? fmtDate(a.oldest.due) : "", a.days, fmtDate(a.warnDay), fmtDate(a.holdDay), r2(a.overdueBal), r2(a.balance)]))
                .concat([["Total", "", "", "", "", "", "", "", r2(g.total), r2(g.accounts.reduce((t, a) => t + a.balance, 0))]]), [12, 38, 12, 22, 13, 14, 17, 17, 16, 14], [8, 9]);
            for (const a of g.accounts) sheet(a.no + " " + a.name, [[a.no + " · " + a.name], ["Overdue balance " + fmtMoneyFull(a.overdueBal) + " · total balance " + fmtMoneyFull(a.balance) + (mm.info ? " · reached day 45 on " : " · on hold " + (mm.kind === "40" ? "from " : "since ")) + fmtDate(a.holdDay)], [],
                ["Posting date", "Document date", "Document type", "Document no.", "Description", "External document no.", "Branch", "Due date", "Days past due", "Original amount", "Remaining amount"]]
                .concat(a.entries.map(e => [fmtDate(e.date), e.docDate ? fmtDate(e.docDate) : "", e.type, e.no, e.desc, e.ext, e.branch, fmtDate(e.due), e.days, r2(e.amt), r2(e.rem)]))
                .concat([["Overdue balance", "", "", "", "", "", "", "", "", "", r2(a.overdueBal)]]), [13, 14, 14, 15, 32, 22, 9, 12, 14, 16, 18], [9, 10]);
            return { name: "Overdue accounts " + (mm.kind === "40" ? "40 days" : "45 days") + " - " + clean(mgrName(g)) + " - " + M.today + ".xlsx", wb };
        });
    }

    // Optional AI notes for the top of the email: three to five short points from the figures of the draft.
    const AI_SCHEMA = { type: "object", additionalProperties: false, required: ["notes"], properties: { notes: { type: "array", items: { type: "string" } } } };
    const AI_SYSTEM = [
        "You write the short \"In Short\" box at the top of a credit-control email at Vic Air Supplies, an Australian HVAC wholesaler. The email goes to the account managers (sales staff), accounts receivable and a manager.",
        "The email lists customer accounts with overdue payments. There are two kinds: at 40 days the account managers are warned that the account goes on hold in 5 days unless paid; at 45 days the account has been put on hold.",
        "You are given the accounts in the email as JSON, grouped by account manager. Write three to five short points a busy reader takes in at a glance: how many accounts and how much in total, which accounts carry most of the money, which account managers have the most to chase, anything unusual (an account with no account manager, a very old invoice, an account already blocked in Wiise).",
        "Use only the facts given. Copy every name and amount exactly; the only totals you may quote are the ones given (total, and each manager's total). Do not work out new totals. Do not give advice beyond the facts, and do not repeat the email's own instructions about the hold.",
        "Plain Australian English, one sentence per point, no markdown, no bullet characters. Money as $1,234.56. Dates as 9 Dec 2026.",
    ].join("\n");
    const factsOf = (M, mm) => ({ email: mm.kind === "40" ? "40 days: warning, on hold in 5 days" : mm.info ? "already past 45 days: listed for information, not put on hold by this email" : "45 days: now on hold", today: M.today, accounts: mm.n, total_overdue: r2(mm.total),
        account_managers: mm.groups.map(g => ({ account_manager: mgrName(g), accounts: g.accounts.length, total_overdue: r2(g.total),
            list: g.accounts.map(a => ({ account: a.no, customer: a.name, overdue_amount: r2(a.overdueBal), oldest_overdue_invoice: a.oldest ? a.oldest.no : "", due_date: a.oldest ? a.oldest.due : "", days_past_due: a.days, on_hold_date: a.holdDay, blocked_in_wiise_now: a.blocked || "no" })) })) });
    let _sdk = null;
    const sdk = () => window.__anthropicSdk ? Promise.resolve(window.__anthropicSdk) : _sdk || (_sdk = import(AI_SDK).then(m => m.default || m.Anthropic).catch(e => { _sdk = null; throw new Error("The AI library could not be loaded. Check your connection and try again."); }));
    // Returns { notes, model, usd }. forceModel is the AI model window's Test asking for one model in particular.
    async function askAi(M, mm, forceModel) {
        const Anthropic = await sdk();
        const client = new Anthropic({ apiKey: aiKey(), dangerouslyAllowBrowser: true });      // the owner's own key, straight to Claude
        let model = forceModel || AI_MODEL; if (!forceModel) try { if (window.aiModels) model = await window.aiModels.modelFor("overdueAc"); } catch (e) { }
        let res;
        try {
            res = await client.beta.messages.create({
                model: model, max_tokens: 8000,
                // If a safety classifier declines, the API re-runs the request on its default fallback model.
                betas: ["server-side-fallback-2026-07-01"], fallbacks: "default",
                output_config: { effort: "medium", format: { type: "json_schema", schema: AI_SCHEMA } },
                system: AI_SYSTEM, messages: [{ role: "user", content: JSON.stringify(factsOf(M, mm)) }],
            });
        } catch (e) {
            if (Anthropic.AuthenticationError && e instanceof Anthropic.AuthenticationError) throw new Error("Claude did not accept the API key. Press Change key and paste it again.");
            if (Anthropic.PermissionDeniedError && e instanceof Anthropic.PermissionDeniedError) throw new Error("This API key is not allowed to use the model. Check the key's workspace in the Claude Console.");
            if (Anthropic.RateLimitError && e instanceof Anthropic.RateLimitError) throw new Error("The AI service is busy or the key's limit is reached. Wait a minute and try again.");
            if (Anthropic.BadRequestError && e instanceof Anthropic.BadRequestError) throw new Error("The AI service could not take the request (" + String(e.message || "").slice(0, 200) + "). If it mentions credit, add credit to the key's account in the Claude Console.");
            if (Anthropic.APIConnectionError && e instanceof Anthropic.APIConnectionError) throw new Error("The AI service could not be reached. Check your connection and try again.");
            throw new Error("The AI notes failed: " + String((e && e.message) || e).slice(0, 220));
        }
        if (res.stop_reason === "refusal") throw new Error("The AI service declined to write the notes.");
        let out; try { out = JSON.parse(res.content.filter(b => b.type === "text").map(b => b.text).join("")); } catch (e) { throw new Error("The AI answer could not be understood. Try again."); }
        if (!out || !Array.isArray(out.notes)) throw new Error("The AI answer could not be understood. Try again.");
        const ran = res.model || model; let usd = 0;
        try { if (window.aiModels) { usd = window.aiModels.usd(ran, res.usage); window.aiModels.log({ tool: "overdueAc", key: "overdueAc", model: ran, usage: res.usage, usd: usd, what: (forceModel ? "Test in the AI model window: " : "") + "Overdue Accounts email notes (" + mm.kind + " days)", test: !!forceModel }); } } catch (e) { }
        return { notes: out.notes.map(n => String(n).trim()).filter(Boolean).slice(0, 6), model: ran, usd: usd };
    }
    // The AI model window's Test: the notes one given model writes for the email picked on the tab (40 or 45 days), from
    // the accounts as Wiise has them now. Nothing on the tab changes and nothing is emailed.
    async function aiTest(modelId) {
        if (!aiKey()) throw new Error("No Overdue Accounts key is saved in this browser. Open the Overdue Accounts tab and save the key there first.");
        if (!S.model && S.status !== "loading") await load();
        for (let i = 0; i < 400 && S.status === "loading"; i++) await new Promise(r => setTimeout(r, 300));
        const M = S.model;
        if (!M) throw new Error(S.err || "The accounts could not be read from Wiise. Open the Overdue Accounts tab, press Reload, then run the test again.");
        const mm = mailOf(M, S.mail.kind, S.mail.scope);
        if (!mm.n) throw new Error("The email picked on the Overdue Accounts tab has no accounts in it. Pick the other email, or Everyone at that stage, then run the test again.");
        const a = await askAi(M, mm, modelId);
        return { model: a.model, usd: a.usd, html: '<div class="aim-dim">' + esc((mm.kind === "40" ? "40-day warning" : "45-day on hold") + " email, " + plural(mm.n, "account") + ", " + fmtMoneyFull(mm.total)) + '</div><ul class="aim-points">' + a.notes.map(n => "<li>" + esc(n) + "</li>").join("") + "</ul>" };
    }

    async function emailDraft() {
        const me = myMail(); if (!me) throw new Error("You are not signed in.");
        const to = sendTo();
        if (!to.ok.length && !to.bad.length) throw new Error("Type the email address to send it to in the box next to the button.");
        if (to.bad.length) throw new Error("Not an email address: " + to.bad.join(", ") + ". Fix it in the box and press Email again; nothing was sent.");
        const acc = bcMsalInstance.getAllAccounts()[0], scopes = ["https://graph.microsoft.com/Mail.Send"];
        let token;      // first, while the click still counts for the one-off "send mail as you" approval window
        try { token = (await bcMsalInstance.acquireTokenSilent({ scopes, account: acc })).accessToken; } catch (e) { token = (await bcMsalInstance.acquireTokenPopup({ scopes, account: acc })).accessToken; }
        const M = S.model, mm = mailOf(M, S.mail.kind, S.mail.scope), files = workbooksOf(M, mm);
        const msg = { message: { subject: subjectOf(M, mm), body: { contentType: "HTML", content: emailDoc(mailHtml(M, mm, AI.notesFor === mailKey() ? AI.notes : null, pageColours())) },
            replyTo: [{ emailAddress: { address: AR_MAIL } }],
            toRecipients: to.ok.map(a => ({ emailAddress: { address: a } })),      // from this tab: only the addresses in the box. The robot emails the account managers.
            attachments: files.map(f => ({ "@odata.type": "#microsoft.graph.fileAttachment", name: f.name, contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", contentBytes: XLSX.write(f.wb, { type: "base64", bookType: "xlsx" }) })) }, saveToSentItems: true };
        const r = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", { method: "POST", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify(msg) });
        if (!r.ok) { let t = ""; try { t = ((await r.json()).error || {}).message || ""; } catch (e) { } throw new Error("Outlook refused the email (" + r.status + "). " + t); }
        return { to: to.ok, files: files.length };
    }

    async function aiClick(what) {
        if (AI.busy) return;
        const run = async (busy, f) => { AI.busy = busy; AI.err = ""; AI.note = ""; renderMail(); try { await f(); } catch (e) { console.error("[Overdue] email:", e); AI.err = String((e && e.message) || e); } finally { AI.busy = ""; renderMail(); } };
        if (what === "change") AI.keyEdit = true;
        else if (what === "cancel") AI.keyEdit = false;
        else if (what === "remove") { try { localStorage.removeItem(AI_KEY); } catch (e) { } AI.keyEdit = false; AI.note = "The key has been removed from this browser."; }
        else if (what === "save") {
            const v = ($("oaAiKey").value || "").trim();
            if (!/^sk-ant-[A-Za-z0-9_-]{20,}$/.test(v)) { AI.err = "That does not look like a Claude API key. It starts with sk-ant- and has no spaces."; renderMail(); return; }
            try { localStorage.setItem(AI_KEY, v); } catch (e) { AI.err = "This browser would not keep the key (private window?)."; renderMail(); return; }
            AI.keyEdit = false; AI.err = ""; AI.note = "Key saved in this browser only.";
        }
        else if (what === "notes") return run("notes", async () => { const M = S.model, k = mailKey(); AI.notes = (await askAi(M, mailOf(M, S.mail.kind, S.mail.scope))).notes; AI.notesFor = k; });
        else if (what === "nonotes") { AI.notes = null; AI.notesFor = ""; }
        else if (what === "send") return run("send", async () => { const x = await emailDraft(); AI.note = "Sent to " + x.to.join(", ") + " with " + plural(x.files, "Excel file") + " attached. The account managers were not emailed."; });
        else if (what === "xlsx") { try { const M = S.model; for (const f of workbooksOf(M, mailOf(M, S.mail.kind, S.mail.scope))) XLSX.writeFile(f.wb, f.name); } catch (e) { AI.err = "The Excel files could not be made: " + String(e.message || e); } }
        renderMail();
    }

    function renderMail() {
        const box = $("oaMail"); if (!box) return;
        const key = aiKey(), M = S.model, dis = AI.busy || !M ? " disabled" : "", me = myMail();
        const mm = M ? mailOf(M, S.mail.kind, S.mail.scope) : null, hasNotes = AI.notes && AI.notesFor === mailKey();
        const pill = (attr, v, cur, label) => '<button type="button" class="gp-filter-btn' + (v === cur ? " active" : "") + '" data-oa-' + attr + '="' + v + '">' + label + "</button>";
        let ctl = '<span id="oaKind">' + pill("kind", "40", S.mail.kind, "40 days: warning") + pill("kind", "45", S.mail.kind, "45 days: on hold") + "</span>"
            + '<span class="lbl">Accounts</span><span id="oaScope">' + pill("scope", "all", S.mail.scope, "Everyone at that stage") + pill("scope", "today", S.mail.scope, "Reaching it today only") + "</span>";
        let row2 = '<button type="button" class="more-btn go" data-oa-ai="send"' + dis + ' title="Sends the draft below from your own Outlook to the addresses in the box, with the Excel files attached. The account managers are not emailed.">' + (AI.busy === "send" ? "Sending…" : "Email the draft to") + "</button>"
            + '<input type="text" id="oaTo" class="mini-select" value="' + escapeAttr(sendToText()) + '" placeholder="name@vicair.com.au, …" autocomplete="off" spellcheck="false" title="Who gets the test email. It starts with your own address; change it or add others, separated by a comma."' + (AI.busy ? " disabled" : "") + ">"
            + '<button type="button" class="more-btn" data-oa-ai="xlsx"' + dis + ">Download the Excel files</button>";
        if (!key || AI.keyEdit) row2 += '<input type="password" id="oaAiKey" class="mini-select" placeholder="Claude API key for the AI notes: sk-ant-…" autocomplete="off" spellcheck="false" title="Kept only in this browser on this computer: not in the tool\'s code, not in SharePoint, sent nowhere but to Claude itself.">'
            + '<button type="button" class="more-btn" data-oa-ai="save">Save key</button>' + (key ? '<button type="button" class="more-btn" data-oa-ai="cancel">Cancel</button>' : "");
        else row2 += '<button type="button" class="more-btn" data-oa-ai="notes"' + (mm && mm.n && !AI.busy ? "" : " disabled") + ' title="Have the AI add three to five short points at the top of the email, written from the figures in the draft">' + (AI.busy === "notes" ? "Writing…" : hasNotes ? "Write the AI notes again" : "Add AI notes") + "</button>"
            + (hasNotes ? '<button type="button" class="more-btn" data-oa-ai="nonotes"' + dis + ">Take the notes out</button>" : "")
            + '<button type="button" class="more-btn" data-oa-ai="change"' + (AI.busy ? " disabled" : "") + ' title="Key ending …' + escapeAttr(key.slice(-4)) + ', kept only in this browser">Change key</button><button type="button" class="more-btn" data-oa-ai="remove"' + (AI.busy ? " disabled" : "") + ">Remove key</button>";
        let body = '<div class="ta-note" style="margin:0 0 10px;"><b>Live since 10 Dec 2026.</b> The robot sends these emails by itself at 1:00 PM on the day accounts reach day 40, and 5 days later sends the 45-day email and sets Blocked = All on those accounts in Wiise. This panel is for looking and for sending yourself a copy: from here a draft goes only to the addresses in the box, and nothing is changed in Wiise.</div>';
        if (mm) body += '<div class="oa-live"><b>The robot sends it</b> To: ' + esc([...new Set(mm.to.concat((M.sp("DW") || {}).email || []))].join(", ")) + " &nbsp;·&nbsp; CC: " + esc([...new Set([RESTRICTED_NAV_OWNER, AR_MAIL])].join(", "))
            + (mm.noMail.length ? '<br><span class="oa-bad">No email address for: ' + esc(mm.noMail.map(mgrName).join(", ")) + ". They are flagged in the email and get their own Excel file.</span>" : "")
            + (mm.groups.some(g => g.sp && g.sp.guessed) ? '<br><span class="ta-dim">Worked out from the name, not on the Wiise card: ' + esc(mm.groups.filter(g => g.sp && g.sp.guessed).map(g => g.sp.email).join(", ")) + ".</span>" : "")
            + "<br>Subject: " + esc(subjectOf(M, mm)) + " &nbsp;·&nbsp; Attachments: " + plural(mm.groups.length, "Excel file") + "</div>";
        if (AI.err) body += '<div class="ta-note" style="margin:10px 0 0;">' + esc(AI.err) + "</div>";
        if (AI.note) body += '<div class="ta-note ta-ok" style="margin:10px 0 0;">' + esc(AI.note) + "</div>";
        // The draft is shown in its own frame, so the page's own table and theme styles cannot touch it: what is on
        // screen is exactly the email that gets sent.
        if (mm) body += '<iframe class="oa-prev" title="Email draft" srcdoc="' + emailDoc(mailHtml(M, mm, hasNotes ? AI.notes : null, pageColours())).replace(/&/g, "&amp;").replace(/"/g, "&quot;")
            + '" onload="try{this.style.height=Math.min(900,this.contentDocument.documentElement.scrollHeight+2)+String.fromCharCode(112,120)}catch(e){}"></iframe>';
        const h = '<div class="panel"><div class="panel-header oa-bar"><h2>Email draft</h2><div class="meta">' + (mm ? plural(mm.n, "account") + " · " + esc(fmtMoneyFull(mm.total)) : "") + '</div><div class="oa-ctl">' + ctl + "</div></div>"
            + '<div class="panel-header oa-bar">' + row2 + '</div><div class="oa-body">' + body + "</div></div>";
        if (h !== AI.drawn) { box.innerHTML = h; AI.drawn = h; }      // only redraw on a real change, so what is being typed is not wiped
    }

    // ---------------------------------------------------------------
    // Drawing
    // ---------------------------------------------------------------
    const CSS = `
        #oaRoot .ta-note { margin:0 0 14px; padding:9px 14px; border-left:4px solid #f9a825; background:rgba(249,168,37,.10); font-size:12.5px; border-radius:4px; }
        #oaRoot .ta-ok { border-left-color:#2e7d32; background:rgba(46,125,50,.10); }
        #oaRoot .ta-dim { opacity:.6; }
        #oaRoot .oa-bad { color:#b71c1c; font-weight:700; }
        #oaRoot .panel-header { align-items:baseline; }
        #oaRoot .panel-header h2 { margin-bottom:0; }
        #oaRoot .oa-bar { display:flex; flex-wrap:wrap; align-items:center; justify-content:flex-start; gap:8px 10px; }
        #oaKind, #oaScope { display:inline-flex; flex-wrap:wrap; gap:6px; }
        #oaRoot .oa-ctl { display:flex; flex-wrap:wrap; align-items:center; gap:6px; margin-left:auto; }
        #oaRoot .lbl { font-size:10px; font-weight:700; text-transform:uppercase; letter-spacing:.5px; opacity:.7; margin-left:8px; }
        #oaRoot .oa-bar input[type=text] { width:270px; max-width:100%; } #oaRoot .oa-bar input[type=password] { width:300px; max-width:100%; }
        #oaRoot .oa-body { padding:12px 18px 16px; font-size:12.5px; }
        #oaRoot .oa-live { line-height:1.6; }
        #oaRoot iframe.oa-prev { display:block; width:100%; height:640px; margin-top:12px; border:1px solid rgba(128,128,128,.3); background:#fff; }
        #oaRoot .kpi-row.oa-tiles { grid-template-columns: repeat(5, minmax(0, 1fr)); }
        @media (max-width: 1300px) { #oaRoot .kpi-row.oa-tiles { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
        #oaRoot .oa-tiles .kpi { cursor:pointer; } #oaRoot .oa-tiles.has-pick .kpi:not(.active) { opacity:.5; } #oaRoot .oa-tiles .kpi.active { outline:3px solid #ffd54f; outline-offset:1px; }
        #oaRoot .oa-st { display:inline-block; padding:1px 8px; border-radius:9px; font-size:10.5px; font-weight:700; background:rgba(128,128,128,.18); white-space:nowrap; }
        #oaRoot .oa-st.s-hold { background:#fde0e0; color:#b71c1c; } #oaRoot .oa-st.s-warn { background:#fff3e0; color:#e65100; } #oaRoot .oa-st.s-credit { background:#e8f5e9; color:#1b5e20; } #oaRoot .oa-st.s-skip { background:rgba(128,128,128,.18); }
        #oaRoot td.oa-detail { white-space:normal; padding:10px 16px 14px 34px; background:rgba(128,128,128,.06); }
        #oaRoot table.oa-sub { border-collapse:collapse; font-size:12px; } #oaRoot table.oa-sub td, #oaRoot table.oa-sub th { padding:3px 12px 3px 0; text-align:left; } #oaRoot table.oa-sub .num { text-align:right; }
        #oaRoot table.ds-table td { vertical-align:top; }
    `;
    const cardLink = no => ' <a href="' + escapeAttr("https://businesscentral.dynamics.com/" + BC_CONFIG.tenantId + "/" + BC_CONFIG.environment + "?page=21&filter=" + encodeURIComponent("'No.' IS '" + no + "'"))
        + '" target="_blank" rel="noopener" title="Open this customer card in Wiise" onclick="event.stopPropagation()" style="text-decoration:none; font-size:11px; opacity:0.7;">↗</a>';
    const mgrCell = a => !a.code ? '<span class="oa-bad">none</span>' : esc(a.sp && a.sp.name ? a.sp.name + " (" + a.code + ")" : a.code);

    function shell() {
        return `<style>${CSS}</style>
        <div class="hint rr-hint"><span>Every customer whose overdue balance is not $0. Day 40 = the due date of the oldest unpaid invoice + ${WARN_DAYS} days (the account manager is warned); day 45 = ${HOLD_DAYS} days later (on hold). A weekend or public holiday moves to the next working day. The toolbar dates and filters do not apply here. <span id="oaAsOf"></span></span>
            <span class="rr-tgt"><button type="button" class="more-btn" id="oaReload" title="Read the accounts again from Wiise">Reload from Wiise</button></span></div>
        <div id="oaNotes"></div>
        <div class="kpi-row oa-tiles" id="oaTiles"></div>
        <div id="oaMail"></div>
        <div class="panel">
            <div class="panel-header oa-bar"><h2>Overdue accounts</h2><div class="meta" id="oaMeta"></div>
                <div class="oa-ctl">
                    <select id="oaStage" class="mini-select" title="Where the account is on the way to being put on hold"><option value="">All stages</option>${STAGE_ORDER.map(k => `<option value="${k}">${STAGES[k].label}</option>`).join("")}</select>
                    <select id="oaSp" class="mini-select" title="Account manager (Salesperson Code on the customer card)"></select>
                    <input type="search" id="oaSearch" class="mini-select" placeholder="Search account, customer, invoice…">
                </div>
            </div>
            <div class="table-scroll"><table id="oaTable" class="ds-table"><thead><tr>
                <th data-oa-sort="no">Account</th><th data-oa-sort="name">Customer</th><th data-oa-sort="mgr">Account manager</th><th data-oa-sort="blocked" title="The Blocked setting on the customer card right now">Blocked now</th>
                <th data-oa-sort="oldest">Oldest overdue invoice</th><th data-oa-sort="due">Due date</th><th class="num" data-oa-sort="days">Days past due</th>
                <th data-oa-sort="warnDay" title="Due date + ${WARN_DAYS} days, moved to the next working day">Day 40</th><th data-oa-sort="holdDay" title="Day 40 + ${HOLD_DAYS} days, moved to the next working day">Day 45</th>
                <th class="num" data-oa-sort="overdueBal">Overdue balance</th><th class="num" data-oa-sort="balance">Total balance</th><th data-oa-sort="stage">Stage</th>
            </tr></thead><tbody></tbody></table></div>
        </div>`;
    }

    function wire(root) {
        root.addEventListener("click", e => {
            if (e.target.closest("a")) return;
            const ai = e.target.closest("[data-oa-ai]"); if (ai) { aiClick(ai.dataset.oaAi); return; }
            const kind = e.target.closest("[data-oa-kind]"); if (kind) { S.mail.kind = kind.dataset.oaKind; AI.err = ""; AI.note = ""; renderMail(); return; }
            const scope = e.target.closest("[data-oa-scope]"); if (scope) { S.mail.scope = scope.dataset.oaScope; AI.err = ""; AI.note = ""; renderMail(); return; }
            if (e.target.closest("#oaReload")) { load(); return; }
            const tile = e.target.closest("[data-oa-tile]"); if (tile) { const k = tile.dataset.oaTile; S.f.stage = S.f.stage === k ? "" : k; render(); return; }
            const th = e.target.closest("th[data-oa-sort]");
            if (th) { const key = th.dataset.oaSort; if (S.sort.key === key) S.sort.dir = S.sort.dir === "asc" ? "desc" : "asc"; else { S.sort.key = key; S.sort.dir = ["days", "overdueBal", "balance"].includes(key) ? "desc" : "asc"; } render(); return; }
            const tr = e.target.closest("tr[data-oa-row]"); if (tr) { const k = tr.dataset.oaRow; if (S.open.has(k)) S.open.delete(k); else S.open.add(k); render(); }
        });
        root.addEventListener("input", e => { if (e.target.id === "oaTo") { AI.to = e.target.value; try { localStorage.setItem(AI_TO, AI.to); } catch (_) { } } });
        const on = (id, ev, f) => $(id).addEventListener(ev, e => { f(e.target.value); render(); });
        on("oaStage", "change", v => S.f.stage = v); on("oaSp", "change", v => S.f.sp = v); on("oaSearch", "input", v => S.f.q = v);
    }

    function detail(a) {
        const rows = l => l.map(e => "<tr><td>" + esc(fmtDate(e.date)) + "</td><td>" + esc(e.type) + "</td><td>" + esc(e.no) + "</td><td>" + esc(e.desc) + "</td><td>" + esc(e.ext) + "</td><td>" + esc(e.branch) + "</td><td>" + esc(fmtDate(e.due)) + '</td><td class="num">'
            + (e.overdue ? fmtInt(e.days) : "") + '</td><td class="num">' + fmtMoneyFull(e.amt) + '</td><td class="num"><b>' + fmtMoneyFull(e.rem) + "</b></td></tr>").join("");
        const head = "<tr><th>Posted</th><th>Type</th><th>Document</th><th>Description</th><th>Reference</th><th>Branch</th><th>Due</th><th class=\"num\">Days past due</th><th class=\"num\">Amount</th><th class=\"num\">Still open</th></tr>";
        return '<div style="font-weight:700; margin-bottom:4px;">Overdue entries (' + fmtMoneyFull(a.overdueBal) + ")</div><table class=\"oa-sub\">" + head + rows(a.entries) + "</table>"
            + (a.notDue.length ? '<div style="font-weight:700; margin:10px 0 4px;">Open, not due yet (' + fmtMoneyFull(a.balance - a.overdueBal) + ")</div><table class=\"oa-sub\">" + head + rows(a.notDue) + "</table>" : "")
            + (a.sp && a.sp.email ? '<div class="ta-dim" style="margin-top:8px;">Account manager email: ' + esc(a.sp.email) + (a.sp.guessed ? " (worked out from the name)" : "") + "</div>" : "");
    }

    function render() {
        const sec = document.querySelector('section[data-tab-content="overdueAc"]'); if (!sec) return;
        let root = $("oaRoot"); if (!root) { root = document.createElement("div"); root.id = "oaRoot"; sec.appendChild(root); }
        if (!allowed()) { root.innerHTML = ""; return; }
        if (!root.dataset.wired) { root.innerHTML = shell(); wire(root); root.dataset.wired = "1"; }
        if (S.status === "idle") { load(); return; }
        const M = S.model;
        $("oaAsOf").textContent = S.status === "loading" ? "Reading Wiise…" : S.status === "error" ? "" : "Live from Wiise at " + S.at + ".";
        $("oaNotes").innerHTML = (S.status === "error" ? '<div class="ta-note"><b>Could not read the accounts from Wiise.</b> ' + esc(S.err) + "</div>" : "") + (S.notes.length ? '<div class="ta-note">' + S.notes.map(esc).join("<br>") + "</div>" : "");
        renderMail();
        if (!M) { root.querySelector("#oaTable tbody").innerHTML = `<tr><td colspan="12" class="empty">${S.status === "loading" ? "Reading the accounts from Wiise…" : "Nothing loaded."}</td></tr>`; return; }

        const tile = (k, tint, label, v, sub) => `<div class="kpi ${tint}${k && S.f.stage === k ? " active" : ""}"${k ? ' data-oa-tile="' + k + '"' : ' style="cursor:default;"'} title="${escapeAttr(k ? STAGES[k].tip + " Click to show only these." : "")}"><div class="label">${label}</div><div class="value">${v}</div><div class="sub">${sub}</div></div>`;
        $("oaTiles").classList.toggle("has-pick", !!S.f.stage);
        $("oaTiles").innerHTML = tile("", "k-rev", "Overdue Accounts", fmtMoneyFull(M.all.amt), plural(M.all.n, "account") + " with an overdue balance" + (M.skip.n ? " · " + fmtInt(M.skip.n) + " left out" : ""))
            + tile("overdue", "k-avg", "Before Day 40", fmtMoneyFull(M.overdue.amt), plural(M.overdue.n, "account"))
            + tile("warn", "k-loc", "Day 40: Warning", fmtMoneyFull(M.warn.amt), plural(M.warn.n, "account") + " · on hold within 5 days")
            + tile("hold", "k-gpp", "Day 45: On Hold", fmtMoneyFull(M.hold.amt), plural(M.hold.n, "account") + " · " + fmtInt(M.notBlocked.n) + " not Blocked = All yet")
            + tile("", "k-cust", "No Account Manager Email", fmtMoneyFull(M.noMgr.amt), plural(M.noMgr.n, "account") + " with no code or no known email");

        const mgrOf = a => a.code ? (a.sp && a.sp.name ? a.sp.name + " (" + a.code + ")" : a.code) : "(none)";
        const q = S.f.q.trim().toLowerCase();
        const pass = (a, skip) => (skip === "stage" || !S.f.stage || a.stage === S.f.stage) && (skip === "sp" || !S.f.sp || mgrOf(a) === S.f.sp)
            && (!q || [a.no, a.name, a.code, a.sp && a.sp.name, a.entries.map(e => e.no).join(" ")].join(" ").toLowerCase().includes(q));
        $("oaSp").innerHTML = '<option value="">All account managers</option>' + [...new Set(M.accounts.filter(a => pass(a, "sp")).map(mgrOf).concat(S.f.sp || []))].sort().map(v => `<option value="${escapeAttr(v)}"${v === S.f.sp ? " selected" : ""}>${esc(v)}</option>`).join("");
        $("oaStage").value = S.f.stage; if ($("oaSearch").value !== S.f.q) $("oaSearch").value = S.f.q;
        const val = a => { switch (S.sort.key) { case "mgr": return mgrOf(a).toLowerCase(); case "oldest": return a.oldest ? a.oldest.no : ""; case "due": return a.oldest ? a.oldest.due : ""; case "stage": return STAGE_ORDER.indexOf(a.stage);
            case "days": return a.days == null ? -1 : a.days; case "overdueBal": case "balance": return a[S.sort.key]; default: return String(a[S.sort.key] || "").toLowerCase(); } };
        const m = S.sort.dir === "asc" ? 1 : -1;
        const rows = M.accounts.filter(a => pass(a)).sort((a, b) => { const x = val(a), y = val(b); return ((typeof x === "number" && typeof y === "number") ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * m || b.overdueBal - a.overdueBal; });
        root.querySelectorAll("#oaTable th[data-oa-sort]").forEach(th => { th.classList.remove("sorted-asc", "sorted-desc"); if (th.dataset.oaSort === S.sort.key) th.classList.add("sorted-" + S.sort.dir); });
        const tot = rows.reduce((t, a) => t + cents(a.overdueBal), 0) / 100, totB = rows.reduce((t, a) => t + cents(a.balance), 0) / 100;
        root.querySelector("#oaTable tbody").innerHTML = rows.length ? rows.map(a => {
            const open = S.open.has(a.no), day = d => d ? esc(fmtDate(d)) + (d === M.today ? ' <span class="oa-st s-warn">today</span>' : "") : '<span class="ta-dim">—</span>';
            return `<tr data-oa-row="${escapeAttr(a.no)}" style="cursor:pointer;${open ? treeRowStyle(1) : ""}">
                <td><span style="display:inline-block; width:14px; color:var(--tree-tint);">${open ? "▾" : "▸"}</span>${esc(a.no)}${cardLink(a.no)}</td><td>${esc(a.name)}</td><td>${mgrCell(a)}</td>
                <td>${a.blocked ? (a.blocked === "All" ? "<b>All</b>" : esc(a.blocked)) : '<span class="ta-dim">no</span>'}</td>
                <td>${a.oldest ? esc(a.oldest.no) : '<span class="ta-dim">—</span>'}</td><td>${a.oldest ? esc(fmtDate(a.oldest.due)) : ""}</td><td class="num">${a.days == null ? "" : fmtInt(a.days)}</td>
                <td>${day(a.warnDay)}</td><td>${day(a.holdDay)}</td><td class="num"><b>${fmtMoneyFull(a.overdueBal)}</b></td><td class="num">${fmtMoneyFull(a.balance)}</td>
                <td><span class="oa-st s-${a.stage}" title="${escapeAttr(STAGES[a.stage].tip)}">${esc(STAGES[a.stage].label)}</span></td></tr>`
                + (open ? `<tr><td colspan="12" class="oa-detail">${detail(a)}</td></tr>` : "");
        }).join("") + `<tr class="ds-total"><td colspan="9">Total (${plural(rows.length, "account")})</td><td class="num">${fmtMoneyFull(tot)}</td><td class="num">${fmtMoneyFull(totB)}</td><td></td></tr>`
            : `<tr><td colspan="12" class="empty">${M.accounts.length ? "No accounts match these filters." : "No account has an overdue balance."}</td></tr>`;
        $("oaMeta").textContent = plural(rows.length, "account") + (S.f.stage ? " · " + STAGES[S.f.stage].label : "");
    }

    window.renderOverdueAc = render;
    window.overdueAc = { ai: { test: aiTest, ask: askAi }, emailDoc, AR_MAIL, state: S, build, mailOf, mailHtml, workbooksOf, subjectOf, factsOf, reload: load, HOLD_NOTE,
        inject(raw, today, holidays) { S.model = build(raw, today || melToday(), holidays || new Set()); S.status = "ready"; S.at = "test"; render(); } };
})();
