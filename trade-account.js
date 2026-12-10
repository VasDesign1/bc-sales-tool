/* ============================================================
   TRADE A/C 2420  (Finance → Trade A/C 2420; Faik, 2026-12-09)
   The cash-sale account "2420 Trade A/C-Electrical (COD)" should always
   balance to $0. This tab reads its customer ledger and says, for every
   entry still open, what it is, who raised and posted it, which order,
   shipments and invoice it belongs to, and the most likely reason it is
   not settled; and for settled entries, what they were settled with.

   OWNER-ONLY TRIAL: the nav link carries class restrictedNav and the tab
   is in RESTRICTED_TABS (index.html). Nothing here loads or draws for
   anybody else.

   READ-ONLY and LIVE: every figure is read from Wiise with the viewer's
   own sign-in when the tab opens (or on Reload). Nothing is written to
   Wiise, nothing goes into the snapshots or the morning email.

   Where each fact comes from
     ledger entries, who POSTED     Customer_Ledger_Entries_Excel (User_ID)
     order / shipment / invoice     API v2.0 salesInvoices, salesShipments,
                                    salesCreditMemos (orderNumber, invoiceNumber)
     open orders and quotes         salesDocuments (orderDate, quoteNumber,
                                    assignedUserId, completelyShipped)
     quote behind an invoice        salesInvoiceHeader (Quote_No)
     who RAISED an order, and when  Wiise Change Log, first line of the order
                                    (the log starts 26 Oct 2026; nothing earlier)
     which payment paid which       Detailed_Cust_Ledg_Entries (page 573, published
     invoice                        by Faik 2026-12-09): the Application lines, exact.
                                    Checked that day: all 911 applied entries add up
                                    to the cent. If the service is ever missing, the
                                    tab falls back to settlement date + the order
                                    number typed on the payment + amount, labelled
                                    "likely".

   The rules live in build(), a plain function of the rows (no page, no
   Wiise), so the test rig can run it on its own.
   AI ACTION SUMMARY (Faik, 2026-12-10): a button that has Claude write a
   to-do list from the open entries, shows it, and emails it to the
   signed-in person with an Excel list attached. The Claude API key is
   typed into the page and kept ONLY in this browser (localStorage). It
   must never be written into this file: the repository is public.
   Keep help.js in step when tiles, columns or controls change.
   ============================================================ */
(function () {
    "use strict";
    const CUST = "2420";
    const NEW_DAYS = 2;            // an invoice this young may simply not be banked yet
    const $ = id => document.getElementById(id);
    const esc = s => escapeHtml(s == null ? "" : String(s));
    const cents = n => Math.round((Number(n) || 0) * 100);
    const isoDay = s => { const d = String(s || "").slice(0, 10); return d && d > "1900" ? d : ""; };
    const dayDiff = (a, b) => Math.round((Date.parse(b + "T00:00:00Z") - Date.parse(a + "T00:00:00Z")) / 86400000);
    const melToday = () => new Date().toLocaleDateString("en-CA", { timeZone: "Australia/Melbourne" });
    const melStamp = iso => {
        const d = new Date(iso);
        if (isNaN(d)) return { day: "", time: "" };
        return { day: d.toLocaleDateString("en-CA", { timeZone: "Australia/Melbourne" }),
                 time: d.toLocaleTimeString("en-AU", { timeZone: "Australia/Melbourne", hour: "2-digit", minute: "2-digit", hour12: false }) };
    };

    // Why an entry is still open. side: "owed" = the customer owes it (+), "credit" = money or credit sitting on the account (−).
    const REASONS = {
        nopay:     { side: "owed",   tint: "k-gpp",  label: "No payment found",                     tip: "Invoice older than " + NEW_DAYS + " days with nothing on the account that looks like its payment." },
        unapplied: { side: "owed",   tint: "k-avg",  label: "Payment received, not applied",        tip: "A payment or credit on the account names this invoice's order, quote or invoice number, but nobody has applied one to the other in Wiise." },
        amount:    { side: "owed",   tint: "k-loc",  label: "Likely paid: same amount, not applied", tip: "An open payment or credit for exactly the amount still owing. No reference ties them together, so check before applying." },
        part:      { side: "owed",   tint: "k-qty",  label: "Part paid",                            tip: "Something has been applied to this invoice but it did not cover all of it." },
        fresh:     { side: "owed",   tint: "k-inv",  label: "New: may not be banked yet",           tip: "Invoiced in the last " + NEW_DAYS + " days. The payment may simply not have reached the bank or been keyed yet." },
        refund:    { side: "owed",   tint: "k-cust", label: "Refund not applied",                   tip: "Money paid back to the customer that has not been applied to the credit or payment it refunds." },
        prepaid:   { side: "credit", tint: "k-rev",  label: "Paid up front: order not invoiced yet", tip: "The payment names a sales order that is still open in Wiise. It will clear when that order is invoiced and the payment applied." },
        onquote:   { side: "credit", tint: "k-rev",  label: "Paid on a quote: no order yet",        tip: "The payment names a quote that has not been turned into an order or invoice." },
        waiting:   { side: "credit", tint: "k-avg",  label: "Payment waiting to be applied",        tip: "The payment names an order, quote or invoice whose invoice is still open on this account. Applying them clears both." },
        guess:     { side: "credit", tint: "k-loc",  label: "Likely for an invoice of the same amount", tip: "No reference on it, but an open invoice has exactly this amount still owing." },
        leftover:  { side: "credit", tint: "k-qty",  label: "Left over after paying its invoice",   tip: "This payment or credit was applied to the invoice it names and some of it is left. The customer paid or was credited more than the invoice: refund the difference, or apply it to another invoice of the same customer." },
        settled:   { side: "credit", tint: "k-gpp",  label: "Its invoice is already settled",       tip: "The payment names an order or invoice that is already closed on this account, so it may be a double payment or the invoice was closed with the wrong payment." },
        badref:    { side: "credit", tint: "k-cust", label: "Reference not found in Wiise",         tip: "The payment names an order, quote or invoice number that is not on this account (deleted, mistyped, or for another customer)." },
        noref:     { side: "credit", tint: "k-gpp",  label: "No reference on it",                   tip: "Nothing in the description says what this money or credit is for, and no open invoice has the same amount." },
        credit:    { side: "credit", tint: "k-qty",  label: "Credit note not applied",              tip: "A credit note that has not been applied to an invoice or refunded." },
    };
    const REASON_ORDER = ["nopay", "unapplied", "amount", "part", "fresh", "refund", "prepaid", "onquote", "waiting", "guess", "leftover", "settled", "badref", "noref", "credit"];
    const TYPE_SHORT = { "Invoice": "INV", "Payment": "PAY", "Credit Memo": "CR", "Refund": "REF", "Finance Charge Memo": "FIN", "Reminder": "REM" };

    // ---------------------------------------------------------------
    // build(raw, today) → model. Pure: no page, no Wiise.
    //   raw.cle   ledger rows (Customer_Ledger_Entries_Excel names)
    //   raw.inv / raw.shp / raw.cm   API v2.0 posted invoices / shipments / credit memos
    //   raw.docs  salesDocuments rows (open orders + quotes)
    //   raw.sih   salesInvoiceHeader rows {No, Order_No, Quote_No}
    //   raw.cl    change-log rows {Entry_No, Date_and_Time, User_ID, Primary_Key_Field_1_Value, Primary_Key_Field_2_Value}
    //   raw.dtl   null, or { rows, f } detailed ledger entries with the discovered field names
    // ---------------------------------------------------------------
    function build(raw, today) {
        const E = (raw.cle || []).filter(r => String(r.Customer_No || CUST) === CUST).map(r => {
            const type = String(r.Document_Type || "").trim() || "Other";
            return {
                id: r.Entry_No, date: isoDay(r.Posting_Date), type, no: String(r.Document_No || ""), desc: String(r.Description || "").trim(),
                ext: String(r.External_Document_No || "").trim(), amt: Number(r.Amount_LCY) || 0, rem: Number(r.Remaining_Amt_LCY) || 0,
                open: !!r.Open, closedAt: isoDay(r.Closed_at_Date), due: isoDay(r.Due_Date), branch: String(r.Global_Dimension_1_Code || "").trim(),
                sp: String(r.Salesperson_Code || "").trim(), user: String(r.User_ID || "").trim(), src: String(r.Source_Code || "").trim(),
                reversed: !!r.Reversed, links: [], group: null, reason: "", why: "", match: [], order: "", quote: "",
            };
        }).sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
        const byId = new Map(E.map(e => [e.id, e]));
        const byNo = new Map();                                   // document number → ledger entries (an invoice number is unique; a payment number may not be)
        for (const e of E) { if (!byNo.has(e.no)) byNo.set(e.no, []); byNo.get(e.no).push(e); }

        // ---- documents: orders, quotes, shipments ----
        const orders = new Map();                                 // order no → facts
        const ord = no => { if (!orders.has(no)) orders.set(no, { no, open: false, status: "", shipped: null, orderDate: "", assigned: "", quote: "", ext: "", total: null, raised: null, shipments: [], invoices: [] }); return orders.get(no); };
        const quotes = new Map();                                 // quote no → { no, open, order, total, date, assigned, ext }
        const quo = no => { if (!quotes.has(no)) quotes.set(no, { no, open: false, order: "", total: null, date: "", assigned: "", ext: "" }); return quotes.get(no); };
        for (const d of raw.docs || []) {
            const t = String(d.documentType || ""), no = String(d.number || "");
            if (!no) continue;
            if (t === "Order") {
                const o = ord(no);
                o.open = true; o.status = String(d.status || ""); o.shipped = !!d.completelyShipped; o.orderDate = isoDay(d.orderDate);
                o.assigned = String(d.assignedUserId || ""); o.ext = String(d.externalDocumentNumber || ""); o.total = Number(d.amountIncludingVAT);
                if (d.quoteNumber) { o.quote = String(d.quoteNumber); quo(o.quote).order = no; }
            } else if (t === "Quote") {
                const q = quo(no);
                q.open = true; q.total = Number(d.amountIncludingVAT); q.date = isoDay(d.orderDate || d.documentDate); q.assigned = String(d.assignedUserId || ""); q.ext = String(d.externalDocumentNumber || "");
            }
        }
        const invDoc = new Map((raw.inv || []).map(i => [String(i.number), i]));
        const invQuote = new Map();
        for (const h of raw.sih || []) if (h.Quote_No) invQuote.set(String(h.No), String(h.Quote_No));
        for (const s of raw.shp || []) if (s.orderNumber) ord(String(s.orderNumber)).shipments.push({ no: String(s.number), date: isoDay(s.postingDate) });
        for (const o of orders.values()) o.shipments.sort((a, b) => a.date.localeCompare(b.date) || a.no.localeCompare(b.no));
        const cmDoc = new Map((raw.cm || []).map(c => [String(c.number), c]));

        // ---- tie each invoice entry to its order and quote ----
        for (const e of E) {
            if (e.type !== "Invoice") continue;
            const d = invDoc.get(e.no);
            let on = d && d.orderNumber ? String(d.orderNumber) : "";
            if (!on) { const m = e.desc.match(/\bOrder\s+(S[O0-9][A-Z0-9-]*\d)/i); if (m) on = m[1].toUpperCase(); }
            if (on) { e.order = on; const o = ord(on); o.invoices.push(e.no); const q = invQuote.get(e.no) || o.quote; if (q) { e.quote = q; o.quote = o.quote || q; const Q = quo(q); Q.order = Q.order || on; } }
            else if (invQuote.has(e.no)) e.quote = invQuote.get(e.no);
        }
        // who raised each order: the first change-log line of the order
        for (const r of raw.cl || []) {
            const k1 = String(r.Primary_Key_Field_1_Value || ""), o = orders.get(String(r.Primary_Key_Field_2_Value || ""));
            if (!o || (k1 !== "1" && k1 !== "Order")) continue;
            if (!o.raised || r.Entry_No < o.raised.n) o.raised = Object.assign({ n: r.Entry_No, user: String(r.User_ID || "").toUpperCase() }, melStamp(r.Date_and_Time));
        }
        const logFrom = (raw.cl || []).reduce((a, r) => { const d = melStamp(r.Date_and_Time).day; return d && (!a || d < a) ? d : a; }, "");

        // ---- what a payment / credit says it is for ----
        const refsOf = e => {
            const out = [], seen = new Set();
            const scan = txt => { const re = /\b(SO|SQ|SINV|SCR|CR)\s*[-#:]?\s*(\d{5,8})\b/gi; let m; while ((m = re.exec(txt))) { const k = m[1].toUpperCase() + m[2]; if (!seen.has(k)) { seen.add(k); out.push({ kind: m[1].toUpperCase(), no: k }); } } };
            scan(e.desc); scan(e.ext);
            if (e.type === "Credit Memo") { const c = cmDoc.get(e.no); if (c && c.invoiceNumber) { const k = String(c.invoiceNumber); if (!seen.has(k)) out.unshift({ kind: "SINV", no: k }); } }
            return out.filter(r => r.no !== e.no);
        };
        // → { invoices: [entry…], order, quote, found }
        const resolve = ref => {
            if (ref.kind === "SINV") { const hit = (byNo.get(ref.no) || []).filter(x => x.type === "Invoice"); return { invoices: hit, order: hit[0] ? hit[0].order : "", quote: "", found: hit.length > 0 }; }
            if (ref.kind === "SO") { const o = orders.get(ref.no); if (!o) return { invoices: [], order: "", quote: "", found: false }; return { invoices: o.invoices.flatMap(n => (byNo.get(n) || []).filter(x => x.type === "Invoice")), order: o.no, quote: o.quote, found: true }; }
            if (ref.kind === "SQ") { const q = quotes.get(ref.no); if (!q) return { invoices: [], order: "", quote: "", found: false };
                const o = q.order ? orders.get(q.order) : null; return { invoices: o ? o.invoices.flatMap(n => (byNo.get(n) || []).filter(x => x.type === "Invoice")) : [], order: o ? o.no : "", quote: q.no, found: true }; }
            return { invoices: [], order: "", quote: "", found: false };
        };
        for (const e of E) if (e.amt < 0 || e.type === "Payment" || e.type === "Credit Memo") e.refs = refsOf(e);

        // ---- settled entries: what were they settled with ----
        let exact = false;
        if (raw.dtl && raw.dtl.rows && raw.dtl.rows.length) exact = linkFromDetailed(raw.dtl, byId);
        if (!exact) {
            const groups = new Map();
            for (const e of E) if (!e.open && e.closedAt) { if (!groups.has(e.closedAt)) groups.set(e.closedAt, []); groups.get(e.closedAt).push(e); }
            for (const [day, g] of groups) {
                const pos = g.filter(e => e.amt > 0), neg = g.filter(e => e.amt < 0), used = new Set();
                const link = (a, b, how) => { a.links.push({ id: b.id, how }); b.links.push({ id: a.id, how }); used.add(a.id); used.add(b.id); };
                for (const n of neg) for (const ref of n.refs || []) for (const p of resolve(ref).invoices) if (p.closedAt === day && !p.open && !p.links.some(l => l.id === n.id)) link(p, n, "ref");
                for (const p of pos) { if (used.has(p.id)) continue; const c = neg.filter(n => !used.has(n.id) && cents(-n.amt) === cents(p.amt)); if (c.length) { c.sort((x, y) => Math.abs(dayDiff(x.date, p.date)) - Math.abs(dayDiff(y.date, p.date))); link(p, c[0], "amount"); } }
                const rest = g.filter(e => !used.has(e.id));
                if (rest.length > 1) for (const e of rest) e.group = { day, ids: rest.filter(x => x !== e).map(x => x.id), net: rest.reduce((t, x) => t + cents(x.amt), 0) / 100 };
            }
        }

        // ---- open entries: the most likely reason ----
        const openOwed = E.filter(e => e.open && e.rem > 0), openCredit = E.filter(e => e.open && e.rem < 0);
        const claimed = new Map();                                // owed entry id → credit entries that say they are for it
        const say = (e, reason, why, match) => { e.reason = reason; e.why = why; e.match = match || []; };
        const money = n => fmtMoneyFull(n);
        for (const c of openCredit) {
            const what = c.type === "Credit Memo" ? "credit note" : c.type === "Payment" ? "payment" : "entry";
            let done = false;
            for (const ref of c.refs || []) {
                const r = resolve(ref);
                if (!r.found) continue;
                const openInv = r.invoices.filter(p => p.open && p.rem > 0);
                if (openInv.length) {
                    const owing = openInv.reduce((t, p) => t + p.rem, 0), diff = cents(owing) + cents(c.rem);
                    say(c, "waiting", "Names " + ref.no + ": invoice " + openInv.map(p => p.no).join(", ") + " is still open with " + money(owing) + " owing"
                        + (diff === 0 ? ", the same amount. Applying them clears both." : diff > 0 ? ", " + money(diff / 100) + " more than this " + what + "." : ", " + money(-diff / 100) + " less than this " + what + "."), openInv.map(p => p.id));
                    for (const p of openInv) { if (!claimed.has(p.id)) claimed.set(p.id, []); claimed.get(p.id).push(c); }
                } else if (r.invoices.some(p => c.links.some(l => l.id === p.id))) {
                    const mine = r.invoices.filter(p => c.links.some(l => l.id === p.id));
                    say(c, "leftover", money(c.rem - c.amt) + " of this " + what + " was applied to " + mine.map(p => p.no).join(", ") + ", which is now closed; " + money(-c.rem) + " is left over. Refund it, or apply it to another invoice of the same customer.", mine.map(p => p.id));
                } else if (r.invoices.length) {
                    say(c, "settled", "Names " + ref.no + ", but invoice " + r.invoices.map(p => p.no).join(", ") + " is already closed"
                        + (r.invoices[0].closedAt ? " (settled " + fmtDate(r.invoices[0].closedAt) + (exact && r.invoices[0].links.length ? " with " + r.invoices[0].links.map(l => (byId.get(l.id) || {}).no).filter(Boolean).join(", ") : "") + ")" : "")
                        + ". Possible double payment, or that invoice was closed with a different payment.", r.invoices.map(p => p.id));
                } else if (r.order && orders.get(r.order).open) {
                    const o = orders.get(r.order), d = o.total != null && !isNaN(o.total) ? cents(o.total) + cents(c.rem) : null;
                    say(c, "prepaid", "Names " + ref.no + (ref.kind === "SQ" ? " (now order " + o.no + ")" : "") + ": the order is still open in Wiise, " + (o.shipped ? "fully shipped but not invoiced" : o.shipments.length ? "part shipped" : "not shipped yet")
                        + (d == null ? "." : d === 0 ? "; order total " + money(o.total) + ", the same amount." : "; order total " + money(o.total) + " against " + money(-c.rem) + " paid."));
                } else if (ref.kind === "SQ" && quotes.get(ref.no).open) {
                    const q = quotes.get(ref.no);
                    say(c, "onquote", "Names quote " + q.no + ", which is still a quote" + (q.total != null && !isNaN(q.total) ? " (" + money(q.total) + ")" : "") + ": no order or invoice has been made from it.");
                } else continue;
                c.order = c.order || r.order; c.quote = c.quote || r.quote;
                done = true; break;
            }
            if (!done && (c.refs || []).length) { say(c, "badref", "Names " + c.refs.map(r => r.no).join(", ") + ", which is not an order, quote or invoice on this account. It may have been deleted, mistyped, or belong to another customer."); c.badref = true; }
        }
        // same amount, nothing else tying them
        const freeOwed = () => openOwed.filter(p => !claimed.has(p.id) && !p.reason);
        for (const c of openCredit) {
            if (c.reason && c.reason !== "badref") continue;
            const hit = freeOwed().filter(p => cents(p.rem) === cents(-c.rem)).sort((x, y) => Math.abs(dayDiff(x.date, c.date)) - Math.abs(dayDiff(y.date, c.date)))[0];
            if (hit) {
                say(c, "guess", (c.badref ? c.why + " " : "No reference on it. ") + "Open invoice " + hit.no + " (" + fmtDate(hit.date) + ") has exactly " + money(hit.rem) + " owing.", [hit.id]);
                say(hit, "amount", (c.type === "Credit Memo" ? "Credit note " : "Payment ") + c.no + " of " + fmtDate(c.date) + " is open for exactly " + money(-c.rem) + ". Nothing else ties them together, so check before applying.", [c.id]);
            } else if (!c.reason) {
                if (c.type === "Credit Memo") say(c, "credit", "Credit note with no invoice named on it and no open invoice of the same amount. It needs applying to an invoice, or refunding.");
                else say(c, "noref", "Nothing in the description says what it is for (\"" + c.desc + "\"), and no open invoice has this amount still owing.");
            }
        }
        for (const p of openOwed) {
            if (p.reason) continue;
            const days = p.date ? dayDiff(p.date, today) : 0, cs = claimed.get(p.id);
            if (cs) {
                const got = cs.reduce((t, c) => t - c.rem, 0), diff = cents(p.rem) - cents(got);
                say(p, "unapplied", cs.map(c => (c.type === "Credit Memo" ? "Credit note " : "Payment ") + c.no + " (" + fmtDate(c.date) + ", " + money(-c.rem) + ")").join(" and ") + " names this invoice or its order"
                    + " but is not applied. " + (diff === 0 ? "Same amount: applying clears it." : diff > 0 ? "Still " + money(diff / 100) + " short after applying." : money(-diff / 100) + " would be left over after applying."), cs.map(c => c.id));
            } else if (p.type === "Refund") say(p, "refund", "Refund to the customer that is not applied to the payment or credit note it pays back.");
            else if (cents(p.rem) < cents(p.amt)) say(p, "part", money(p.amt - p.rem) + " of " + money(p.amt) + " has been applied" + (exact && p.links.length ? " (" + p.links.map(l => (byId.get(l.id) || {}).no).filter(Boolean).join(", ") + ")" : "") + "; " + money(p.rem) + " is still owing and nothing open on the account names it.");
            else if (days <= NEW_DAYS) say(p, "fresh", days < 0 ? "Posting date is in the future (" + fmtDate(p.date) + ")." : "Invoiced " + (days === 0 ? "today" : days === 1 ? "yesterday" : days + " days ago") + ". The payment may not have reached the bank or been keyed yet.");
            else say(p, "nopay", "Nothing open on the account names this invoice" + (p.order ? ", order " + p.order : "") + (p.quote ? " or quote " + p.quote : "") + ", and nothing open has the same amount. " + days + " days since it was invoiced.");
        }
        for (const e of E) { e.days = e.date ? dayDiff(e.date, today) : null; e.overdue = e.open && e.rem > 0 && e.due && e.due < today; }

        const sum = (list, f) => list.reduce((t, e) => t + cents(f(e)), 0) / 100;
        const oldest = E.filter(e => e.open).reduce((a, e) => (!a || e.date < a.date ? e : a), null);
        return {
            entries: E, byId, orders, quotes, exact, logFrom, today,
            balance: sum(E, e => e.rem), ledgerBalance: sum(E, e => e.amt),
            owed: { n: openOwed.length, amt: sum(openOwed, e => e.rem) },
            credit: { n: openCredit.length, amt: sum(openCredit, e => e.rem) },
            overdue: { n: openOwed.filter(e => e.overdue).length, amt: sum(openOwed.filter(e => e.overdue), e => e.rem) },
            // every open entry past its due date, payments and credits included (net)
            overdueNet: sum(E.filter(e => e.open && e.due && e.due < today), e => e.rem),
            nopay: { n: openOwed.filter(e => e.reason === "nopay").length, amt: sum(openOwed.filter(e => e.reason === "nopay"), e => e.rem) },
            oldest,
        };
    }

    // Exact links from Detailed Cust. Ledg. Entries: every application posts one line on each
    // of the two entries it ties together. Returns false (and links nothing) if the rows do
    // not hold together, so the caller falls back to the "likely" rules.
    function linkFromDetailed(dtl, byId) {
        const f = dtl.f, rows = dtl.rows.filter(r => /appl/i.test(String(r[f.type] || "")) && !(f.unapplied && r[f.unapplied]));
        const pairs = [];
        if (f.applied) {
            for (const r of rows) { const a = r[f.cle], b = r[f.applied]; if (a && b && a !== b) pairs.push([a, b, Math.abs(Number(r[f.amt]) || 0), isoDay(r[f.date])]); }
        } else {
            const groups = new Map();
            for (const r of rows) { const k = [f.trans ? r[f.trans] : "", f.doc ? r[f.doc] : "", isoDay(r[f.date])].join("|"); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
            for (const g of groups.values()) {
                g.sort((a, b) => a[f.no] - b[f.no]);
                const pos = g.filter(r => Number(r[f.amt]) > 0), neg = g.filter(r => Number(r[f.amt]) < 0);
                const one = list => new Set(list.map(r => r[f.cle])).size === 1;
                // The applying document itself (its number is on every line of the application) is the hub:
                // each line on the other side is what it was applied to. Lines on its own side that sit on
                // another entry are cent-rounding adjustments and tie to nothing.
                const hubRow = f.doc ? g.find(r => { const x = byId.get(r[f.cle]); return x && x.no === String(r[f.doc]); }) : null;
                if (hubRow && pos.length && neg.length) {
                    const hs = Math.sign(Number(hubRow[f.amt]));
                    for (const r of g) if (Math.sign(Number(r[f.amt])) === -hs && r[f.cle] !== hubRow[f.cle]) pairs.push([r[f.cle], hubRow[f.cle], Math.abs(Number(r[f.amt]) || 0), isoDay(r[f.date])]);
                    continue;
                }
                if (pos.length && neg.length && (one(pos) || one(neg))) {
                    // one entry on one side, applied to each entry on the other
                    const hub = one(neg) ? neg[0][f.cle] : pos[0][f.cle], spokes = one(neg) ? pos : neg;
                    for (const r of spokes) if (r[f.cle] !== hub) pairs.push([r[f.cle], hub, Math.abs(Number(r[f.amt]) || 0), isoDay(r[f.date])]);
                } else {
                    const left = neg.slice();
                    for (const p of pos) { const i = left.findIndex(n => cents(-n[f.amt]) === cents(p[f.amt]) && n[f.cle] !== p[f.cle]); if (i >= 0) { const n = left.splice(i, 1)[0]; pairs.push([p[f.cle], n[f.cle], Math.abs(Number(p[f.amt]) || 0), isoDay(p[f.date])]); } }
                }
            }
        }
        const seen = new Set(); let n = 0;
        for (const [a, b, amt, day] of pairs) {
            const x = byId.get(a), y = byId.get(b), k = Math.min(a, b) + "|" + Math.max(a, b) + "|" + cents(amt) + "|" + day;
            if (!x || !y || seen.has(k)) continue;
            seen.add(k); n++;
            x.links.push({ id: y.id, how: "applied", amt, day }); y.links.push({ id: x.id, how: "applied", amt, day });
        }
        // sanity: nothing may be applied for more than it was posted for
        const bad = [...byId.values()].some(e => e.links.reduce((t, l) => t + cents(l.amt), 0) > Math.abs(cents(e.amt)) + 1);
        if (bad || !n) { for (const e of byId.values()) e.links = []; return false; }
        return true;
    }

    // ---------------------------------------------------------------
    // Reading Wiise
    // ---------------------------------------------------------------
    const S = {
        status: "idle", err: "", notes: [], model: null, at: "",
        f: { reason: "", side: "", branch: "", user: "", q: "" }, sort: { key: "days", dir: "desc" },
        h: { on: false, type: "", state: "", q: "", limit: 150, sort: { key: "date", dir: "desc" } },
        open: new Set(),
    };
    const allowed = () => typeof currentSignInName === "function" && currentSignInName() === RESTRICTED_NAV_OWNER;

    async function load() {
        if (!allowed() || S.status === "loading") return;
        S.status = "loading"; S.err = ""; S.notes = []; AI.out = null; AI.err = ""; AI.note = ""; render();
        showBusy("Loading Trade A/C " + CUST, "Reading the customer ledger from Wiise…"); setBusyProgress(0, true);
        try {
            const od = BC_ODATA_URL + "/Company('" + encodeURIComponent(await bcGetCompanyInternalName()) + "')/";
            const v2 = BC_API_URL + "/companies(" + (await bcGetCompanyId()) + ")/";
            const md = await bcGetODataMetadata(), has = n => !!md.entitySets[n];
            const q = s => "?$filter=" + encodeURIComponent(s);
            const v2f = q("customerNumber eq '" + CUST + "'");
            let done = 0; const total = 8;
            const step = (label, p, optional) => p.then(r => r, e => { if (!optional) throw e; console.warn("[Trade A/C] " + label + " not read:", e); S.notes.push(label + " could not be read (" + String(e.message || e).slice(0, 90) + ")"); return null; })
                .then(r => { done++; setBusyProgress(done / total * 0.9); return r; });
            // Detailed Cust. Ledg. Entries: only if somebody has published it as a web service
            const dName = Object.keys(md.entitySets).find(n => /det.*cust.*ledg/i.test(n));
            let dInfo = null;
            if (dName) {
                const fields = md.entityTypes[md.entitySets[dName]] || [], ff = pats => bcFindField(fields, pats);
                const f = { cle: ff([/^Cust_Ledger_Entry_No_?$/i]), type: ff([/^Entry_Type$/i]), amt: ff([/^Amount_LCY$/i, /^Amount$/i]), no: ff([/^Entry_No_?$/i]), date: ff([/^Posting_Date$/i]),
                    doc: ff([/^Document_No_?$/i]), trans: ff([/^Transaction_No_?$/i]), unapplied: ff([/^Unapplied$/i]), applied: ff([/^Applied_Cust_Ledger_Entry_No_?$/i]), cust: ff([/^Customer_No_?$/i]) };
                if (f.cle && f.type && f.amt && f.no && f.date && f.cust) dInfo = { name: dName, f };
                else S.notes.push("The web service " + dName + " is missing a column this tab needs (Cust. Ledger Entry No., Entry Type, Amount (LCY), Entry No., Posting Date, Customer No.)");
            }
            const clSel = "&$select=Entry_No,Date_and_Time,User_ID,Primary_Key_Field_1_Value,Primary_Key_Field_2_Value";
            const clQ = fieldNo => bcFetchAll(od + "ChangeLogEntries" + q("Table_No eq 36 and Field_No eq " + fieldNo + " and Type_of_Change eq 'Modification'") + clSel, "Change log");
            const [cle, inv, shp, cm, docs, sih, cl, dtl] = await Promise.all([
                step("Customer ledger", bcFetchAll(od + "Customer_Ledger_Entries_Excel" + q("Customer_No eq '" + CUST + "'"), "Customer ledger")),
                step("Posted invoices", bcFetchAll(v2 + "salesInvoices" + v2f, "Posted invoices"), true),
                step("Posted shipments", bcFetchAll(v2 + "salesShipments" + v2f, "Posted shipments"), true),
                step("Posted credit notes", bcFetchAll(v2 + "salesCreditMemos" + v2f, "Posted credit notes"), true),
                step("Open orders and quotes", has("salesDocuments") ? bcFetchAll(od + "salesDocuments" + q("sellToCustomerNumber eq '" + CUST + "'"), "Open orders and quotes")
                    : bcFetchAll(v2 + "salesOrders" + v2f, "Open orders").then(rows => rows.map(o => ({ documentType: "Order", number: o.number, orderDate: o.orderDate, status: o.status, completelyShipped: o.fullyShipped, externalDocumentNumber: o.externalDocumentNumber, amountIncludingVAT: o.totalAmountIncludingTax }))), true),
                step("Quote numbers on invoices", has("salesInvoiceHeader") ? bcFetchAll(od + "salesInvoiceHeader" + q("Sell_to_Customer_No eq '" + CUST + "'") + "&$select=No,Order_No,Quote_No", "Invoice headers") : Promise.resolve([]), true),
                step("Change log (who raised each order)", has("ChangeLogEntries") ? Promise.all([clQ(28), clQ(9000)]).then(a => a[0].concat(a[1])) : Promise.resolve([]), true),
                step("Applied entries", dInfo ? bcFetchAll(od + dInfo.name + q(dInfo.f.cust + " eq '" + CUST + "'"), "Applied entries") : Promise.resolve(null), true),
            ]);
            if (!cle.length) throw new Error("Wiise returned no ledger entries for customer " + CUST + ".");
            const raw = { cle, inv: inv || [], shp: shp || [], cm: cm || [], docs: docs || [], sih: sih || [], cl: cl || [], dtl: dtl && dInfo ? { rows: dtl, f: dInfo.f } : null };
            S.model = build(raw, melToday());
            S.model.hasDetailed = !!dInfo;
            if (dInfo && !S.model.exact) S.notes.push("The applied-entries web service was read but its lines did not add up, so matches are still shown as \"likely\"");
            S.at = new Date().toLocaleTimeString("en-AU", { timeZone: "Australia/Melbourne", hour: "2-digit", minute: "2-digit" });
            S.status = "ready";
            setBusyProgress(1);
        } catch (e) {
            console.error("[Trade A/C] load failed:", e);
            S.status = "error"; S.err = String(e && e.message || e);
        } finally {
            try { if (S.status === "ready") await finishBusy(); } catch (_) {}
            hideBusy(); hideBCProgress();
            render();
        }
    }

    // ---------------------------------------------------------------
    // Drawing
    // ---------------------------------------------------------------
    const CSS = `
        #taRoot .ta-type { display:inline-block; min-width:34px; padding:1px 6px; margin-right:6px; border-radius:4px; font-size:10.5px; font-weight:700; text-align:center; letter-spacing:.4px; background:rgba(128,128,128,.18); }
        #taRoot .ta-type.t-INV { background:#e3f2fd; color:#0d47a1; } #taRoot .ta-type.t-PAY { background:#e8f5e9; color:#1b5e20; }
        #taRoot .ta-type.t-CR { background:#fff3e0; color:#e65100; }  #taRoot .ta-type.t-REF { background:#fce4ec; color:#880e4f; }
        #taRoot .ta-why { white-space:normal; line-height:1.35; }
        /* fixed column shares so all eleven columns always fit the pane */
        #taTable { table-layout:fixed; width:100%; }
        #taTable th, #taTable td { overflow:hidden; text-overflow:ellipsis; }
        #taTable th:nth-child(1) { width:13%; } #taTable th:nth-child(2) { width:8%; } #taTable th:nth-child(3) { width:5%; } #taTable th:nth-child(4) { width:6%; }
        #taTable th:nth-child(5) { width:11%; } #taTable th:nth-child(6) { width:8%; } #taTable th:nth-child(7) { width:7%; } #taTable th:nth-child(8) { width:8%; }
        #taTable th:nth-child(9) { width:8%; } #taTable th:nth-child(10) { width:8%; } #taTable th:nth-child(11) { width:18%; }
        #taRoot .ta-why b { display:block; }
        #taRoot .ta-why span { opacity:.8; font-size:11.5px; }
        #taRoot .ta-neg { color:#1b7a3a; } #taRoot .ta-pos { color:inherit; }
        #taRoot .ta-od { color:#b71c1c; font-weight:700; }
        #taRoot .ta-dim { opacity:.6; }
        #taRoot td.ta-detail { white-space:normal; padding:10px 16px 14px 34px; background:rgba(128,128,128,.06); }
        #taRoot .ta-chain { display:grid; grid-template-columns: 150px 1fr; gap:4px 14px; font-size:12.5px; max-width:1100px; }
        #taRoot .ta-chain dt { font-weight:700; opacity:.75; text-transform:uppercase; font-size:10.5px; letter-spacing:.5px; padding-top:2px; }
        #taRoot .ta-chain dd { margin:0; }
        #taRoot .ta-chain dd div { padding:1px 0; }
        #taRoot .ta-tag { display:inline-block; padding:0 7px; border-radius:9px; font-size:10.5px; font-weight:700; margin-left:6px; background:rgba(128,128,128,.18); }
        #taRoot .ta-tag.sure { background:#e8f5e9; color:#1b5e20; } #taRoot .ta-tag.likely { background:#fff3e0; color:#e65100; }
        #taRoot .ta-note { margin:0 0 14px; padding:9px 14px; border-left:4px solid #f9a825; background:rgba(249,168,37,.10); font-size:12.5px; border-radius:4px; }
        #taRoot .ta-ok { border-left-color:#2e7d32; background:rgba(46,125,50,.10); }
        #taRoot .ta-reasons .kpi .value { font-size:19px; }
        #taRoot .ta-reasons .kpi .label { white-space:normal; line-height:1.25; min-height:26px; }
        #taRoot .ta-side { font-size:11px; font-weight:700; text-transform:uppercase; letter-spacing:.6px; opacity:.75; margin:10px 2px 8px; }
        #taRoot .ta-side span { font-weight:400; text-transform:none; letter-spacing:0; margin-left:8px; }
        #taRoot table.ds-table td { vertical-align:top; }
        #taRoot .kpi-row.ta-tiles { grid-template-columns: repeat(5, minmax(0, 1fr)); }
        @media (max-width: 1300px) { #taRoot .kpi-row.ta-tiles { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
        #taRoot .panel-header { align-items:baseline; }
        #taRoot .panel-header h2 { margin-bottom:0; }
        #taRoot .ta-more { margin:10px 0 4px; text-align:center; }
        #taRoot .ta-ai .panel-header input[type=password] { width:300px; max-width:100%; }
        #taRoot .ta-ai-body { padding:12px 18px 16px; font-size:12.5px; }
        #taRoot .ta-ai-prev { margin-top:12px; max-height:640px; overflow:auto; border:1px solid rgba(128,128,128,.3); }
        #taRoot .ta-ai-prev td, #taRoot .ta-ai-prev div { white-space:normal; overflow-wrap:anywhere; }
        #taRoot .ta-ai .panel-header input[type=text] { width:270px; max-width:100%; }
    `;
    const plural = (n, w) => fmtInt(n) + " " + w + (n === 1 ? "" : "s");
    const signed = n => `<span class="${n < 0 ? "ta-neg" : "ta-pos"}">${fmtMoneyFull(n)}</span>`;
    const ledgerLink = e => ' <a href="' + escapeAttr("https://businesscentral.dynamics.com/" + BC_CONFIG.tenantId + "/" + BC_CONFIG.environment + "?page=25&filter=" + encodeURIComponent("'Entry No.' IS '" + e.id + "'"))
        + '" target="_blank" rel="noopener" title="Open this ledger entry in Wiise" onclick="event.stopPropagation()" style="text-decoration:none; font-size:11px; opacity:0.7;">↗</a>';
    const docLink = e => e.type === "Invoice" && !/GENJNL/i.test(e.src) ? wiiseDocLinkHtml("Posted Sales Invoice", e.no) : e.type === "Credit Memo" && !/GENJNL/i.test(e.src) ? wiiseDocLinkHtml("Posted Sales CR/Adj Note", e.no) : ledgerLink(e);
    const typeBadge = e => `<span class="ta-type t-${TYPE_SHORT[e.type] || "X"}" title="${escapeAttr(e.type)}">${TYPE_SHORT[e.type] || esc(e.type.slice(0, 3).toUpperCase())}</span>`;
    const docCell = e => typeBadge(e) + esc(e.no) + docLink(e);
    const raisedBy = (M, e) => { const o = e.order && M.orders.get(e.order); return o && o.raised ? o.raised.user : o && o.open && o.assigned ? o.assigned : ""; };
    const ageBadge = d => d == null ? "—" : `<span class="sni-age ${d <= 7 ? "a" : d <= 30 ? "b" : "c"}">${fmtInt(d)}</span>`;

    function shell() {
        return `<style>${CSS}</style>
        <div class="hint rr-hint"><span>Customer ${CUST} · Trade A/C-Electrical (COD). This account should always be $0: every invoice here should have its payment applied. The toolbar dates and filters do not apply here. <span id="taAsOf"></span></span>
            <span class="rr-tgt"><button type="button" class="more-btn" id="taReload" title="Read the account again from Wiise">Reload from Wiise</button></span></div>
        <div id="taNotes"></div>
        <div id="taAi"></div>
        <div class="kpi-row ta-tiles">
            <div class="kpi k-rev"><div class="label">Balance Now</div><div class="value" id="taKBal">—</div><div class="sub" id="taKBalSub">&nbsp;</div></div>
            <div class="kpi k-gp"><div class="label">Owing On Open Invoices</div><div class="value" id="taKOwed">—</div><div class="sub" id="taKOwedSub">&nbsp;</div></div>
            <div class="kpi k-inv"><div class="label">Money In, Not Applied</div><div class="value" id="taKCred">—</div><div class="sub" id="taKCredSub">&nbsp;</div></div>
            <div class="kpi k-gpp"><div class="label">No Payment Found</div><div class="value" id="taKNopay">—</div><div class="sub" id="taKNopaySub">&nbsp;</div></div>
            <div class="kpi k-cust"><div class="label">Oldest Open Item</div><div class="value" id="taKOld">—</div><div class="sub" id="taKOldSub">&nbsp;</div></div>
        </div>
        <div class="ta-side">Why the balance is not $0 <span>click a card to show only those entries, click it again to clear</span></div>
        <div class="kpi-row sni-br ta-reasons" id="taReasons"></div>
        <div class="panel">
            <div class="panel-header"><h2>Open entries</h2><div class="meta" id="taMeta"></div>
                <div class="sni-ctl">
                    <select id="taSide" class="mini-select" title="Which side of the account"><option value="">Invoices and payments</option><option value="owed">Owed to us (invoices, refunds)</option><option value="credit">Money in / credits (payments, credit notes)</option></select>
                    <select id="taBranch" class="mini-select" title="Branch"></select>
                    <select id="taUser" class="mini-select" title="Who posted the entry in Wiise"></select>
                    <input type="search" id="taSearch" class="mini-select" placeholder="Search number, reference, order…" title="Search document number, reference, order, quote or description">
                </div>
            </div>
            <div class="table-scroll"><table id="taTable" class="ds-table"><thead><tr>
                <th data-ta-sort="no">Document</th><th data-ta-sort="date">Posted</th><th class="num" data-ta-sort="days" title="Days since the entry was posted">Days</th><th data-ta-sort="branch">Branch</th>
                <th data-ta-sort="ext">Reference</th><th data-ta-sort="order">Order</th><th data-ta-sort="raised" title="Who raised the sales order (first line of the order in the Wiise change log)">Raised by</th><th data-ta-sort="user">Posted by</th>
                <th class="num" data-ta-sort="amt">Amount</th><th class="num" data-ta-sort="rem">Still open</th><th data-ta-sort="reason">Likely reason</th>
            </tr></thead><tbody></tbody></table></div>
        </div>
        <div class="panel">
            <div class="panel-header"><h2>Full history</h2><div class="meta" id="taHMeta"></div>
                <div class="sni-ctl">
                    <button type="button" class="more-btn" id="taHToggle">Show the full history</button>
                    <span id="taHCtl" style="display:none;">
                    <select id="taHType" class="mini-select" title="Document type"><option value="">All types</option><option>Invoice</option><option>Payment</option><option>Credit Memo</option><option>Refund</option></select>
                    <select id="taHState" class="mini-select" title="Open or settled"><option value="">Open and settled</option><option value="open">Open only</option><option value="closed">Settled only</option></select>
                    <input type="search" id="taHSearch" class="mini-select" placeholder="Search the history…" title="Search document number, reference, order, description or person">
                    </span>
                </div>
            </div>
            <div class="table-scroll" id="taHWrap" style="display:none;"><table id="taHTable" class="ds-table"><thead><tr>
                <th data-ta-hsort="date">Posted</th><th data-ta-hsort="no">Document</th><th data-ta-hsort="desc">Description</th><th data-ta-hsort="ext">Reference</th><th data-ta-hsort="branch">Branch</th>
                <th data-ta-hsort="user">Posted by</th><th class="num" data-ta-hsort="amt">Amount</th><th class="num" data-ta-hsort="rem">Still open</th><th data-ta-hsort="closedAt">Settled</th><th>Settled with</th>
            </tr></thead><tbody></tbody></table><div class="ta-more" id="taHMore"></div></div>
        </div>`;
    }

    function wire(root) {
        root.addEventListener("click", e => {
            // "show in history" is a link, so it is handled before ordinary links (the Wiise arrows) are let through
            const jump = e.target.closest("[data-ta-jump]");
            if (jump) { const id = +jump.dataset.taJump, m = S.model.byId.get(id); if (m) { e.preventDefault(); S.h.on = true; S.h.type = ""; S.h.state = ""; S.h.q = m.no; S.open.add("h" + id); render(); $("taHWrap").scrollIntoView({ behavior: "smooth", block: "start" }); } return; }
            if (e.target.closest("a")) return;
            const ai = e.target.closest("[data-ta-ai]");
            if (ai) { aiClick(ai.dataset.taAi); return; }
            if (e.target.closest("#taReload")) { load(); return; }
            if (e.target.closest("#taHToggle")) { S.h.on = !S.h.on; render(); return; }
            if (e.target.closest("#taHMoreBtn")) { S.h.limit += 300; render(); return; }
            const card = e.target.closest("[data-ta-reason]");
            if (card) { S.f.reason = S.f.reason === card.dataset.taReason ? "" : card.dataset.taReason; render(); return; }
            const th = e.target.closest("th[data-ta-sort], th[data-ta-hsort]");
            if (th) {
                const hist = th.dataset.taHsort != null, key = hist ? th.dataset.taHsort : th.dataset.taSort, s = hist ? S.h.sort : S.sort;
                if (s.key === key) s.dir = s.dir === "asc" ? "desc" : "asc"; else { s.key = key; s.dir = ["amt", "rem", "days", "date", "closedAt"].includes(key) ? "desc" : "asc"; }
                render(); return;
            }
            const tr = e.target.closest("tr[data-ta-row]");
            if (tr) { const k = tr.dataset.taRow; if (S.open.has(k)) S.open.delete(k); else S.open.add(k); render(); }
        });
        // the "also send to" box: remember what is typed without redrawing (a redraw would move the cursor)
        root.addEventListener("input", e => { if (e.target.id === "taAiTo") { AI.to = e.target.value; try { localStorage.setItem(AI_TO, AI.to); } catch (_) { } } });
        const on = (id, ev, f) => $(id).addEventListener(ev, e => { f(e.target.value); render(); });
        on("taSide", "change", v => S.f.side = v); on("taBranch", "change", v => S.f.branch = v); on("taUser", "change", v => S.f.user = v); on("taSearch", "input", v => S.f.q = v);
        on("taHType", "change", v => S.h.type = v); on("taHState", "change", v => S.h.state = v); on("taHSearch", "input", v => { S.h.q = v; S.h.limit = 150; });
    }

    const hay = (M, e) => [e.no, e.desc, e.ext, e.order, e.quote, e.user, e.branch, e.type, raisedBy(M, e)].join(" ").toLowerCase();
    const sorter = (M, s) => {
        const val = e => { switch (s.key) {
            case "raised": return raisedBy(M, e).toLowerCase();
            case "reason": return REASON_ORDER.indexOf(e.reason);
            case "days": return e.days == null ? -1 : e.days;
            case "amt": case "rem": return e[s.key];
            default: return String(e[s.key] || "").toLowerCase();
        } };
        const m = s.dir === "asc" ? 1 : -1;
        return (a, b) => { const x = val(a), y = val(b); return ((typeof x === "number" && typeof y === "number") ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * m || b.id - a.id; };
    };

    // The order → shipment → invoice → payment story of one entry.
    function detail(M, e) {
        const rows = [], add = (k, v) => { if (v) rows.push("<dt>" + k + "</dt><dd>" + v + "</dd>"); };
        const o = e.order ? M.orders.get(e.order) : null, qn = e.quote || (o && o.quote) || "", q = qn ? M.quotes.get(qn) : null;
        if (qn) add("Quote", esc(qn) + (q && q.open ? wiiseDocLinkHtml("Sales Quote", qn) + ' <span class="ta-dim">still open as a quote' + (q.total != null && !isNaN(q.total) ? ", " + fmtMoneyFull(q.total) : "") + "</span>" : ""));
        if (o) {
            const raised = o.raised ? "raised " + fmtDate(o.raised.day) + " " + o.raised.time + " by <b>" + esc(o.raised.user) + "</b>"
                : o.open && o.orderDate ? "order date " + fmtDate(o.orderDate) + (o.assigned ? ", assigned to <b>" + esc(o.assigned) + "</b>" : "")
                : '<span class="ta-dim">who raised it is not recorded (the Wiise change log starts ' + (M.logFrom ? fmtDate(M.logFrom) : "26 Oct 2026") + ")</span>";
            add("Sales order", esc(o.no) + (o.open ? wiiseDocLinkHtml("Sales Order", o.no) + ' <span class="ta-tag">still open in Wiise' + (o.shipped ? " · fully shipped" : "") + "</span>" : "") + " · " + raised);
            add("Shipments", o.shipments.length ? o.shipments.map(s => "<div>" + esc(s.no) + wiiseDocLinkHtml("Posted Sales Shipment", s.no) + " · posted " + fmtDate(s.date) + "</div>").join("") : '<span class="ta-dim">no posted shipment found for this order</span>');
            const invs = o.invoices.map(n => (M.entries.find(x => x.type === "Invoice" && x.no === n))).filter(Boolean);
            if (invs.length && !(invs.length === 1 && invs[0] === e))
                add("Invoices", invs.map(i => "<div>" + esc(i.no) + wiiseDocLinkHtml("Posted Sales Invoice", i.no) + " · " + fmtDate(i.date) + " · " + fmtMoneyFull(i.amt) + " · posted by " + esc(i.user)
                    + (i.open ? ' <span class="ta-tag likely">open, ' + fmtMoneyFull(i.rem) + " owing</span>" : ' <span class="ta-tag sure">settled' + (i.closedAt ? " " + fmtDate(i.closedAt) : "") + "</span>") + "</div>").join(""));
        } else if (e.type === "Invoice") add("Sales order", '<span class="ta-dim">no sales order behind this invoice (posted directly' + (/GENJNL/i.test(e.src) ? " from a journal, e.g. the opening balance" : "") + ")</span>");
        add(e.type === "Invoice" ? "This invoice" : "This entry", esc(e.type) + " " + esc(e.no) + " · posted " + fmtDate(e.date) + " by <b>" + esc(e.user || "—") + "</b>" + (e.due && e.type === "Invoice" ? " · due " + fmtDate(e.due) : "")
            + (e.sp ? " · salesperson " + esc(e.sp) : "") + (e.desc ? ' · <span class="ta-dim">' + esc(e.desc) + "</span>" : "") + ledgerLink(e));
        const line = (id, tag) => { const x = M.byId.get(id); return x ? "<div>" + typeBadge(x) + esc(x.no) + docLink(x) + " · " + fmtDate(x.date) + " · " + signed(x.amt) + (x.desc ? ' · <span class="ta-dim">' + esc(x.desc) + "</span>" : "") + " · posted by " + esc(x.user) + tag
            + ` <a href="#" data-ta-jump="${x.id}" onclick="return false" style="font-size:11px;">show in history</a></div>` : ""; };
        if (e.links.length) add(e.amt > 0 ? "Settled with" : "Applied to", e.links.map(l => line(l.id, l.how === "applied" ? ' <span class="ta-tag sure">applied in Wiise' + (l.amt ? " " + fmtMoneyFull(l.amt) : "") + "</span>"
            : l.how === "ref" ? ' <span class="ta-tag likely" title="Settled on the same day and the payment names this order, quote or invoice. Wiise\'s own applied-entries list is not published yet, so this is worked out, not read.">likely · names it</span>'
            : ' <span class="ta-tag likely" title="Settled on the same day for exactly the same amount. Wiise\'s own applied-entries list is not published yet, so this is worked out, not read.">likely · same amount</span>')).join(""));
        if (e.group) add("Settled " + fmtDate(e.group.day), '<div class="ta-dim">together with ' + plural(e.group.ids.length, "other entry").replace("entrys", "entries") + " closed the same day"
            + (Math.abs(e.group.net) < 0.005 ? " (they add up to $0)" : "") + ". Which one paid which is not known until the applied-entries web service is published.</div>" + e.group.ids.slice(0, 12).map(id => line(id, "")).join("")
            + (e.group.ids.length > 12 ? '<div class="ta-dim">… and ' + (e.group.ids.length - 12) + " more</div>" : ""));
        if (e.open && e.match.length) add("Likely match", e.match.map(id => line(id, "")).join(""));
        if (e.open && e.why) add("Why it is open", "<b>" + esc(REASONS[e.reason].label) + ".</b> " + esc(e.why));
        if (!e.open && !e.links.length && !e.group) add("Settled", e.closedAt ? fmtDate(e.closedAt) + ' <span class="ta-dim">(nothing else on the account closed that day, so what it was settled with cannot be worked out)</span>' : '<span class="ta-dim">closed, date not recorded</span>');
        if (e.reversed) add("Note", "This entry was reversed in Wiise.");
        return '<dl class="ta-chain">' + rows.join("") + "</dl>";
    }

    // ---------------------------------------------------------------
    // AI action summary (Faik, 2026-12-10)
    // A panel that is always shown (no button to open it). Claude turns the open entries into a plain to-do list for accounts, the page shows
    // it, and "Email it to" sends it from the signed-in person's own Outlook to the addresses in the box beside it
    // with an Excel list attached. Read-only: nothing is written to Wiise.
    //   - Every figure comes from build(); the AI only writes the words. checkOf() then looks for any
    //     document number the AI mentioned that is not on the account, and any open entry it left out.
    //   - The Claude API key is typed into the page and kept only in this browser. NEVER put a key in
    //     this file: the repository is public and a published key is cancelled within minutes.
    //   - factsOf / pairsOf / summaryHtml / workbookOf take the model and nothing from the page, so a
    //     scheduled robot can reuse them later for a daily email.
    // ---------------------------------------------------------------
    const AI_KEY = "bcstTradeAcAiKey", AI_MODEL = "claude-opus-5-5", AI_SDK = "https://cdn.jsdelivr.net/npm/@anthropic-ai/sdk@0.136.0/+esm";
    const AI_TO = "bcstTradeAcAiSendTo";
    const AI = { busy: "", err: "", note: "", out: null, chk: null, at: "", keyEdit: false, drawn: null, to: (() => { try { return localStorage.getItem(AI_TO); } catch (e) { return null; } })() };      // to = null until something is typed: the box then starts with your own address
    const aiKey = () => { try { return localStorage.getItem(AI_KEY) || ""; } catch (e) { return ""; } };
    const myMail = () => { try { const a = bcMsalInstance.getAllAccounts()[0]; return a ? String(a.username || "").toLowerCase() : ""; } catch (e) { return ""; } };
    // Who the email goes to (Faik, 2026-12-10): one box, filled in with your own address to start with. Change it, or add
    // others after a comma; it does not have to include you. What is typed is remembered in this browser.
    const sendToText = () => AI.to == null ? myMail() : AI.to;
    const sendTo = () => { const all = sendToText().split(/[\s,;]+/).map(a => a.trim().toLowerCase()).filter(Boolean), good = a => /^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(a);
        return { ok: [...new Set(all.filter(good))], bad: all.filter(a => !good(a)) }; };
    const r2 = n => cents(n) / 100;
    const openSorted = M => M.entries.filter(e => e.open).sort((a, b) => REASON_ORDER.indexOf(a.reason) - REASON_ORDER.indexOf(b.reason) || Math.abs(b.rem) - Math.abs(a.rem));
    const nosOf = (M, ids) => ids.map(id => (M.byId.get(id) || {}).no).filter(Boolean);
    const byReason = M => REASON_ORDER.map(k => { const l = M.entries.filter(e => e.open && e.reason === k); return { k, n: l.length, amt: l.reduce((t, e) => t + cents(e.rem), 0) / 100 }; }).filter(r => r.n);

    // Invoice + the payment or credit that looks like it belongs to it.
    function pairsOf(M) {
        const out = [];
        for (const p of openSorted(M)) {
            if (p.reason !== "unapplied" && p.reason !== "amount") continue;
            for (const id of p.match) { const c = M.byId.get(id); if (c) out.push({ inv: p, pay: c, sure: p.reason === "unapplied" }); }
        }
        return out;
    }

    // What the AI is given: the page's own figures and reasons, nothing else.
    function factsOf(M) {
        return {
            account: CUST + " Trade A/C-Electrical (COD), a cash-sale account that should always be $0.00",
            today: M.today,
            balance_now: r2(M.balance),
            owing_on_open_invoices: { entries: M.owed.n, total: r2(M.owed.amt) },
            money_in_not_applied: { entries: M.credit.n, total: r2(M.credit.amt) },
            totals_by_reason: byReason(M).map(r => ({ reason: REASONS[r.k].label, what_it_means: REASONS[r.k].tip, entries: r.n, total_still_open: r.amt })),
            pairs_to_apply: pairsOf(M).map(x => ({ invoice: x.inv.no, invoice_still_open: r2(x.inv.rem), payment_or_credit: x.pay.no, payment_still_open: r2(x.pay.rem),
                how_sure: x.sure ? "the payment names this invoice, its order or its quote" : "same amount only, no reference: check before applying" })),
            open_entries: openSorted(M).map(e => ({
                document: e.no, type: e.type, posted: e.date, days_old: e.days, branch: e.branch, reference: e.ext || e.desc, order: e.order, quote: e.quote,
                raised_by: raisedBy(M, e), posted_by: e.user, amount: r2(e.amt), still_open: r2(e.rem), past_due: !!e.overdue,
                reason: REASONS[e.reason].label, detail: e.why, matches: nosOf(M, e.match),
            })),
        };
    }

    const AI_SCHEMA = {
        type: "object", additionalProperties: false, required: ["headline", "sections", "after"],
        properties: {
            headline: { type: "string" },
            sections: { type: "array", items: { type: "object", additionalProperties: false, required: ["title", "summary", "actions"], properties: {
                title: { type: "string" }, summary: { type: "string" },
                actions: { type: "array", items: { type: "object", additionalProperties: false, required: ["text", "documents"], properties: {
                    text: { type: "string" }, documents: { type: "array", items: { type: "string" } } } } },
            } } },
            after: { type: "string" },
        },
    };
    const AI_SYSTEM = [
        "You write the daily to-do list for the accounts staff of Vic Air Supplies, an Australian HVAC wholesaler that runs Wiise (Microsoft Business Central).",
        "It is about customer account 2420, Trade A/C-Electrical (COD). This is the cash-sale account: every sale on it is paid on the spot, so every invoice should have its payment applied and the balance should be $0.00. When it is not $0.00, somebody has to work out why and fix it by hand. Your list replaces that detective work.",
        "",
        "You are given the open entries on the account as JSON. A program has already read them from Wiise and worked out, for each one, the most likely reason it is open (\"reason\" and \"detail\") and which other entries it matches (\"matches\" and \"pairs_to_apply\"). Those facts are correct; your job is to turn them into clear instructions a busy accounts person can follow from top to bottom.",
        "",
        "Rules that matter most:",
        "- Use only the facts given. Copy every document number and every amount exactly as given. Do not work out new totals yourself: the totals you may quote are the ones in balance_now, owing_on_open_invoices, money_in_not_applied and totals_by_reason. A wrong number here sends someone to apply the wrong payment.",
        "- Every open entry must appear in exactly one action, so nothing is forgotten. In each action, list in \"documents\" every document number that action talks about, copied exactly.",
        "- One action is one thing to do: for example apply one payment to one invoice. When several entries need the very same treatment and no pairing (for example ten unpaid invoices to chase), one action may list them all, each with its amount and date.",
        "- Say plainly how sure the match is. A payment that names the invoice, its order or its quote can be applied. A match on amount alone must be checked first, and say so.",
        "",
        "Put the sections in the order that clears the most with the least effort, and leave out any section that has no entries:",
        "1. Apply now: payments or credits that name an open invoice. Say which payment goes to which invoice, the amount of each, and what is left over or still short if they are not equal.",
        "2. Check, then apply: same amount but no reference.",
        "3. Chase: invoices with no payment found or only part paid. Biggest and oldest first, with who raised and who posted them when known, because that is who to ask.",
        "4. Money sitting on the account: payments made up front on an order or quote (nothing to do until the order is invoiced, then apply), money left over after paying an invoice (refund or apply elsewhere), payments that name something already settled or not found, payments with no reference, credit notes and refunds not applied. Say what to do for each kind.",
        "5. Wait: invoices so new that the payment may not be banked or keyed yet.",
        "",
        "headline: one or two sentences with the balance now and the two or three things that would bring it closest to $0.00.",
        "Each section summary: one or two sentences with how many entries and the total, from totals_by_reason when the section is one reason.",
        "after: one or two sentences on what will still be open once the applying is done and why (for example prepaid orders waiting to be invoiced), without inventing a figure.",
        "",
        "Style: plain Australian English, short sentences, no accounting jargon beyond invoice, payment, credit note, refund and apply. Money as $1,234.56. Dates as 9 Dec 2026. No markdown, no bullet characters, no headings inside the text: the page does the layout.",
    ].join("\n");

    let _sdk = null;
    const sdk = () => window.__anthropicSdk ? Promise.resolve(window.__anthropicSdk) : _sdk || (_sdk = import(AI_SDK).then(m => m.default || m.Anthropic).catch(e => { _sdk = null; throw new Error("The AI library could not be loaded. Check your connection and try again."); }));
    // Returns { out, model, usd }. The model is the owner's choice in the AI model window (ai-models.js), read fresh for
    // every call; forceModel is that window's Test asking for one model in particular (the live choice is left alone).
    async function askAi(M, forceModel) {
        const Anthropic = await sdk();
        const client = new Anthropic({ apiKey: aiKey(), dangerouslyAllowBrowser: true });      // the owner's own key, straight to Claude
        const model = forceModel || (window.aiModels ? await window.aiModels.modelFor("tradeAc") : AI_MODEL);
        let res;
        try {
            res = await client.beta.messages.create({
                model: model,
                max_tokens: 16000,
                // If a safety classifier declines, the API re-runs the request on its default fallback model.
                betas: ["server-side-fallback-2026-07-01"],
                fallbacks: "default",
                output_config: { effort: "high", format: { type: "json_schema", schema: AI_SCHEMA } },
                system: AI_SYSTEM,
                messages: [{ role: "user", content: "Today is " + M.today + ". Here is the account:\n\n" + JSON.stringify(factsOf(M)) }],
            });
        } catch (e) {
            if (Anthropic.AuthenticationError && e instanceof Anthropic.AuthenticationError) throw new Error("Claude did not accept the API key. Press Change key and paste it again.");
            if (Anthropic.PermissionDeniedError && e instanceof Anthropic.PermissionDeniedError) throw new Error("This API key is not allowed to use the model. Check the key's workspace in the Claude Console.");
            if (Anthropic.RateLimitError && e instanceof Anthropic.RateLimitError) throw new Error("The AI service is busy or the key's limit is reached. Wait a minute and try again.");
            if (Anthropic.BadRequestError && e instanceof Anthropic.BadRequestError) throw new Error("The AI service could not take the request (" + String(e.message || "").slice(0, 200) + "). If it mentions credit, add credit to the key's account in the Claude Console.");
            if (Anthropic.APIConnectionError && e instanceof Anthropic.APIConnectionError) throw new Error("The AI service could not be reached. Check your connection and try again.");
            throw new Error("The AI summary failed: " + String((e && e.message) || e).slice(0, 220));
        }
        if (res.stop_reason === "refusal") throw new Error("The AI service declined to write the summary.");
        if (res.stop_reason === "max_tokens") throw new Error("The summary came out too long to finish. Try again.");
        let out;
        try { out = JSON.parse(res.content.filter(b => b.type === "text").map(b => b.text).join("")); } catch (e) { throw new Error("The AI answer could not be understood. Try again."); }
        if (!out || !Array.isArray(out.sections)) throw new Error("The AI answer could not be understood. Try again.");
        const ran = res.model || model, usd = window.aiModels ? window.aiModels.usd(ran, res.usage) : 0;
        if (window.aiModels) window.aiModels.log({ tool: "tradeAc", key: "tradeAc", model: ran, usage: res.usage, usd: usd, what: forceModel ? "Test in the AI model window: Trade A/C action summary" : "Trade A/C action summary written", test: !!forceModel });
        return { out: out, model: ran, usd: usd };
    }
    // The AI model window's Test: the summary written by one given model from the account as it is now. Nothing on the
    // tab's own panel changes and nothing is emailed. Reads the account first when the tab has not loaded it yet.
    async function aiTest(modelId) {
        if (!aiKey()) throw new Error("No Trade A/C key is saved in this browser. Open the Trade A/C 2420 tab and save the key there first.");
        if (!S.model && S.status !== "loading") await load();
        for (let i = 0; i < 400 && S.status === "loading"; i++) await new Promise(r => setTimeout(r, 300));
        const M = S.model;
        if (!M) throw new Error(S.err || "The account could not be read from Wiise. Open the Trade A/C 2420 tab, press Reload, then run the test again.");
        const a = await askAi(M, modelId);
        return { model: a.model, usd: a.usd, html: summaryHtml(M, a.out, checkOf(M, a.out), S.at, pageColours()) };
    }

    // Did the AI stick to the account? unknown = numbers it mentioned that are nowhere on the account; missing = open entries it left out.
    function checkOf(M, out) {
        const known = new Set(M.entries.map(e => e.no)); for (const k of M.orders.keys()) known.add(k); for (const k of M.quotes.keys()) known.add(k);
        const used = new Set();
        for (const s of out.sections) for (const a of s.actions || []) for (const d of a.documents || []) used.add(String(d).trim());
        return { unknown: [...used].filter(d => d && !known.has(d)), missing: [...new Set(M.entries.filter(e => e.open && !used.has(e.no)).map(e => e.no))] };
    }

    // The summary laid out like the Daily Snapshot email: Calibri 11pt, one centred column, a deeper tone behind
    // the whole message, a pale bordered card per part, generous gaps. Tables and inline styles only, so Outlook
    // draws it the same as the page. col = { page, ink } in #rrggbb (the tab's own colours); the same HTML is the
    // on-page preview and the body of the email.
    const AI_WIDTH = 1200;      // as wide as the Daily Snapshot email; it narrows to fit a smaller window
    function pageColours() {
        const hex = (rgb, fb) => { const m = /(\d+)\D+(\d+)\D+(\d+)/.exec(rgb || ""); return m && !/,\s*0\)$/.test(rgb) ? "#" + [1, 2, 3].map(i => (+m[i]).toString(16).padStart(2, "0")).join("") : fb; };
        try { const cs = getComputedStyle(document.body); return { page: hex(cs.backgroundColor, "#ffffff"), ink: hex(cs.color, "#1f2430") }; } catch (e) { return { page: "#ffffff", ink: "#1f2430" }; }
    }
    function summaryHtml(M, out, chk, at, col) {
        col = col || { page: "#ffffff", ink: "#1f2430" };
        const mix = (a, b, t) => "#" + [1, 3, 5].map(i => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, "0")).join("");
        const page = col.page, ink = col.ink, light = [1, 3, 5].reduce((s, i) => s + parseInt(page.slice(i, i + 2), 16), 0) / 3 > 128;
        const outer = mix(page, ink, 0.16), card = light ? mix(page, "#ffffff", 0.7) : mix(page, ink, 0.07), line = mix(page, ink, 0.28), soft = mix(ink, card, 0.38);
        const FONT = "font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt;color:" + ink + ";";
        const gap = h => '<tr><td height="' + h + '" style="height:' + h + 'px;font-size:1px;line-height:1px;">&nbsp;</td></tr>';
        const space = h => '<div style="height:' + h + 'px;line-height:' + h + 'px;font-size:1px;">&nbsp;</div>';
        const cardRow = (inner, bg, edge) => '<tr><td align="left" bgcolor="' + (bg || card) + '" style="background-color:' + (bg || card) + ";border:1px solid " + line + ";" + (edge ? "border-left:5px solid " + edge + ";" : "") + 'padding:20px 24px 18px;">' + inner + "</td></tr>";
        const title = t => '<div style="' + FONT + 'font-size:14pt;font-weight:700;letter-spacing:.3px;">' + t + "</div>";
        const small = t => '<div style="' + FONT + "font-size:10pt;color:" + soft + ';padding-top:3px;">' + t + "</div>";
        const para = (t, more) => '<div style="' + FONT + "line-height:1.5;" + (more || "") + '">' + t + "</div>";
        // document numbers in bold, so the eye finds them
        const bold = (text, docs) => { let h = esc(text); for (const d of [...new Set(docs || [])].filter(Boolean).sort((a, b) => b.length - a.length)) h = h.split(esc(d)).join("\u0001" + esc(d) + "\u0002"); return h.replace(/\u0001/g, '<strong style="font-weight:700;">').replace(/\u0002/g, "</strong>"); };
        const ents = n => plural(n, "entry").replace("entrys", "entries");
        const fig = (label, value, sub, last) => '<td width="25%" valign="top" style="width:25%;padding:14px 16px;' + (last ? "" : "border-right:1px solid " + line + ";") + '">'
            + '<div style="' + FONT + "font-size:8.5pt;font-weight:700;letter-spacing:.6px;text-transform:uppercase;color:" + soft + ';">' + esc(label) + "</div>"
            + '<div style="' + FONT + 'font-size:16pt;font-weight:700;padding-top:4px;">' + esc(value) + "</div>"
            + '<div style="' + FONT + "font-size:9.5pt;color:" + soft + ';padding-top:2px;">' + esc(sub) + "</div></td>";
        let rows = cardRow(title("Trade A/C " + CUST + ": what to do") + small(esc(fmtDate(M.today)) + " &nbsp;·&nbsp; figures read from Wiise" + (at ? " at " + esc(at) : "")) + space(16) + para(esc(out.headline), "font-weight:700;"))
            + gap(20)
            + '<tr><td bgcolor="' + page + '" style="background-color:' + page + ";border:1px solid " + line + ';padding:0;"><table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
            + fig("Balance now", fmtMoneyFull(M.balance), "should be $0.00") + fig("Owing on open invoices", fmtMoneyFull(M.owed.amt), ents(M.owed.n))
            + fig("Money in, not applied", fmtMoneyFull(M.credit.amt), ents(M.credit.n)) + fig("No payment found", fmtMoneyFull(M.nopay.amt), plural(M.nopay.n, "invoice"), true) + "</tr></table></td></tr>";
        out.sections.forEach((s, i) => {
            const acts = (s.actions || []).map((a, j) => '<tr><td valign="top" width="30" style="width:30px;' + FONT + "font-weight:700;line-height:1.5;padding:0 0 " + (j === s.actions.length - 1 ? 0 : 12) + 'px;">' + (j + 1) + ".</td>"
                + '<td valign="top" style="' + FONT + "line-height:1.5;padding:0 0 " + (j === s.actions.length - 1 ? 0 : 12) + 'px;">' + bold(a.text, a.documents) + "</td></tr>").join("");
            rows += gap(24) + cardRow(title((i + 1) + ". " + esc(s.title)) + (s.summary ? small(esc(s.summary)) : "")
                + (acts ? space(16) + '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%">' + acts + "</table>" : ""));
        });
        if (out.after) rows += gap(24) + cardRow(title("After that") + space(10) + para(esc(out.after)));
        if (chk && chk.unknown.length) rows += gap(24) + cardRow(para("<strong>Check before acting.</strong> The summary mentions " + esc(chk.unknown.join(", ")) + ", which is not a document on this account."), null, "#e65100");
        if (chk && chk.missing.length) rows += gap(24) + cardRow(para("<strong>" + ents(chk.missing.length) + " not mentioned above:</strong> " + esc(chk.missing.slice(0, 20).join(", ")) + (chk.missing.length > 20 ? ", …" : "") + ". They are in the attached list."), null, "#f9a825");
        rows += gap(22) + '<tr><td align="center" style="' + FONT + "font-size:9.5pt;line-height:1.5;color:" + mix(ink, outer, 0.3) + ';padding:0 24px;">The figures and matches come straight from Wiise through the Sales Analytics tool; the wording is written by AI.<br>Every open entry is in the attached Excel list. Nothing was changed in Wiise.</td></tr>';
        return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" bgcolor="' + outer + '" style="background-color:' + outer + ';"><tr><td align="center" style="padding:22px 14px 28px;">'
            + '<table role="presentation" align="center" cellpadding="0" cellspacing="0" border="0" width="' + AI_WIDTH + '" style="width:' + AI_WIDTH + 'px;max-width:100%;margin:0 auto;">' + rows + "</table></td></tr></table>";
    }
    const emailDoc = (inner, col) => '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"></head><body style="margin:0;padding:0;">' + inner + "</body></html>";

    // The Excel list: everything open (with what to do), the pairs to apply, and the totals per reason.
    function workbookOf(M) {
        const sheet = (name, head, rows, widths, money) => { const ws = XLSX.utils.aoa_to_sheet([head].concat(rows)); ws["!cols"] = widths.map(w => ({ wch: w }));
            for (const c of money || []) for (let r = 0; ; r++) { const ref = XLSX.utils.encode_cell({ r: r, c: c }), cell = ws[ref]; if (r > XLSX.utils.decode_range(ws["!ref"]).e.r) break; if (cell && cell.t === "n") cell.z = '"$"#,##0.00'; }      // money columns show as $1,234.56 (Faik, 2026-12-10)
            if (rows.length) ws["!autofilter"] = { ref: ws["!ref"] }; XLSX.utils.book_append_sheet(wb, ws, name); };
        const wb = XLSX.utils.book_new();
        sheet("To do", ["Reason", "Type", "Document", "Posted", "Days", "Branch", "Reference", "Order", "Raised by", "Posted by", "Amount", "Still open", "Past due", "What we know", "Matches with", "Done?"],
            openSorted(M).map(e => [REASONS[e.reason].label, e.type, e.no, fmtDate(e.date), e.days, e.branch, e.ext || e.desc, e.order || e.quote, raisedBy(M, e), e.user, r2(e.amt), r2(e.rem), e.overdue ? "yes" : "", e.why, nosOf(M, e.match).join(", "), ""]),
            [34, 12, 14, 12, 6, 8, 26, 12, 14, 14, 14, 14, 9, 90, 22, 8], [10, 11]);
        sheet("Pairs to apply", ["Invoice", "Invoice date", "Invoice still open", "Payment / credit", "Type", "Payment date", "Payment still open", "How sure", "Note", "Done?"],
            pairsOf(M).map(x => [x.inv.no, fmtDate(x.inv.date), r2(x.inv.rem), x.pay.no, x.pay.type, fmtDate(x.pay.date), r2(x.pay.rem), x.sure ? "Names the invoice, order or quote" : "Same amount only: check first", x.inv.why, ""]),
            [14, 12, 16, 16, 12, 12, 18, 32, 90, 8], [2, 6]);
        sheet("Totals by reason", ["Reason", "Entries", "Still open", "What it means"],
            byReason(M).map(r => [REASONS[r.k].label, r.n, r.amt, REASONS[r.k].tip]).concat([["Balance now", M.entries.filter(e => e.open).length, r2(M.balance), "Should be $0.00"]]),
            [40, 9, 14, 110], [2]);
        return wb;
    }
    const xlsxName = M => "Trade AC " + CUST + " to-do " + M.today + ".xlsx";

    // Same shape as the Daily Snapshot subject, every word starting with a capital (Faik, 2026-12-10):
    // "Daily Trade A/C 2420 · Thu, 10 Dec · What To Do · Balance $7,469.89"
    const subjectOf = M => { const d = new Date(M.today + "T00:00:00Z"), p = o => d.toLocaleDateString("en-AU", Object.assign({ timeZone: "UTC" }, o));
        return "Daily Trade A/C " + CUST + " · " + p({ weekday: "short" }) + ", " + d.getUTCDate() + " " + p({ month: "short" }) + " · What To Do · Balance " + fmtMoneyFull(M.balance); };
    async function emailSummary() {
        const me = myMail();
        if (!me) throw new Error("You are not signed in.");
        const also = sendTo();
        if (!also.ok.length && !also.bad.length) throw new Error("Type the email address to send it to in the box next to the button.");
        if (also.bad.length) throw new Error("Not an email address: " + also.bad.join(", ") + ". Fix it in the box and press Email again; nothing was sent.");
        const acc = bcMsalInstance.getAllAccounts()[0], scopes = ["https://graph.microsoft.com/Mail.Send"];
        let token;      // first, while the click still counts for the one-off "send mail as you" approval window
        try { token = (await bcMsalInstance.acquireTokenSilent({ scopes, account: acc })).accessToken; } catch (e) { token = (await bcMsalInstance.acquireTokenPopup({ scopes, account: acc })).accessToken; }
        const M = S.model;
        const msg = { message: { subject: subjectOf(M),
            body: { contentType: "HTML", content: emailDoc(summaryHtml(M, AI.out, AI.chk, AI.at, pageColours())) },
            toRecipients: also.ok.map(a => ({ emailAddress: { address: a } })),      // only the addresses in the box next to the button
            attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: xlsxName(M), contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", contentBytes: XLSX.write(workbookOf(M), { type: "base64", bookType: "xlsx" }) }] }, saveToSentItems: true };
        const r = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", { method: "POST", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify(msg) });
        if (!r.ok) { let t = ""; try { t = ((await r.json()).error || {}).message || ""; } catch (e) { } throw new Error("Outlook refused the email (" + r.status + "). " + t); }
        return also.ok;
    }

    async function aiClick(what) {
        if (AI.busy) return;
        const run = async (busy, f) => { AI.busy = busy; AI.err = ""; AI.note = ""; renderAi(); try { await f(); } catch (e) { console.error("[Trade A/C] AI summary:", e); AI.err = String((e && e.message) || e); } finally { AI.busy = ""; renderAi(); } };
        if (what === "change") AI.keyEdit = true;
        else if (what === "cancel") AI.keyEdit = false;
        else if (what === "remove") { try { localStorage.removeItem(AI_KEY); } catch (e) { } AI.keyEdit = false; AI.note = "The key has been removed from this browser."; }
        else if (what === "save") {
            const v = ($("taAiKey").value || "").trim();
            if (!/^sk-ant-[A-Za-z0-9_-]{20,}$/.test(v)) { AI.err = "That does not look like a Claude API key. It starts with sk-ant- and has no spaces."; AI.drawn = null; renderAi(); return; }
            try { localStorage.setItem(AI_KEY, v); } catch (e) { AI.err = "This browser would not keep the key (private window?)."; renderAi(); return; }
            AI.keyEdit = false; AI.err = ""; AI.note = "Key saved in this browser only.";
        }
        else if (what === "write") return run("write", async () => { const M = S.model; const out = (await askAi(M)).out; AI.out = out; AI.chk = checkOf(M, out); AI.at = S.at; });
        else if (what === "send") return run("send", async () => { const to = await emailSummary(); AI.note = "Sent to " + to.join(", ") + " with " + xlsxName(S.model) + " attached."; });
        else if (what === "xlsx") { try { XLSX.writeFile(workbookOf(S.model), xlsxName(S.model)); } catch (e) { AI.err = "The Excel file could not be made: " + String(e.message || e); } }
        renderAi();
    }

    function renderAi() {
        const box = $("taAi"); if (!box) return;
        const key = aiKey(), M = S.model, dis = AI.busy ? " disabled" : "", me = myMail();
        let ctl, body = "";
        if (!key || AI.keyEdit) {
            ctl = '<input type="password" id="taAiKey" class="mini-select" placeholder="Paste the key here: sk-ant-…" autocomplete="off" spellcheck="false">'
                + '<button type="button" class="more-btn go" data-ta-ai="save">Save key</button>' + (key ? '<button type="button" class="more-btn" data-ta-ai="cancel">Cancel</button>' : "");
            body += '<div>This needs a Claude API key. It is kept only in this browser on this computer: it is not in the tool\'s code, not in SharePoint, and is sent nowhere but to Claude itself.</div>';
        } else {
            // Same row, in the same order, as the Overdue Accounts panel (Faik, 2026-12-10): email, address box, Excel, AI, key.
            // Every button is always there; Email waits for the summary, since the summary is the email.
            ctl = '<button type="button" class="more-btn go" data-ta-ai="send"' + (AI.out && !AI.busy ? "" : " disabled") + ' title="' + (AI.out ? "Sends the summary below from your own Outlook to the addresses in the box, with the Excel list attached" : "Write the summary first: the summary is the email") + '">' + (AI.busy === "send" ? "Sending…" : "Email it to") + "</button>"
                + '<input type="text" id="taAiTo" class="mini-select" value="' + escapeAttr(sendToText()) + '" placeholder="name@vicair.com.au, …" autocomplete="off" spellcheck="false" title="Who gets the email. It starts with your own address; change it or add others, separated by a comma."' + dis + ">"
                + '<button type="button" class="more-btn" data-ta-ai="xlsx"' + (M && !AI.busy ? "" : " disabled") + ">Download the Excel list</button>"
                + '<button type="button" class="more-btn" data-ta-ai="write"' + (M && !AI.busy ? "" : " disabled") + ' title="Have the AI write a to-do list for accounts from the figures on this page">' + ((AI.busy === "write" ? "Writing… (up to a minute)" : AI.out ? "Write the AI summary again" : "Write the AI summary")) + "</button>"
                + '<button type="button" class="more-btn" data-ta-ai="change"' + dis + ' title="Key ending …' + escapeAttr(key.slice(-4)) + ', kept only in this browser">Change key</button><button type="button" class="more-btn" data-ta-ai="remove"' + dis + ">Remove key</button>";
        }
        // The robot (scripts/accounts-emails.js) sends this same summary every working morning (Faik, 2026-12-10).
        const arMail = (window.overdueAc && window.overdueAc.AR_MAIL) || "accountsreceivable@vicair.com.au";
        body = '<div class="ta-note" style="margin:0 0 10px;"><b>Live since 11 Dec 2026.</b> The robot writes this summary and emails it by itself every working morning, about 5 minutes after the Daily Snapshot email, with the Excel list attached. Not on weekends, public holidays or the Christmas shutdown. This panel is for looking and for sending a copy yourself: from here it goes only to the addresses in the box, and nothing is changed in Wiise.</div>'
            + '<div style="line-height:1.6;margin:0 0 10px;"><b>The robot sends it</b> To: ' + esc(arMail) + " &nbsp;·&nbsp; CC: " + esc(RESTRICTED_NAV_OWNER) + (M ? "<br>Subject: " + esc(subjectOf(M)) + " &nbsp;·&nbsp; Attachments: 1 Excel file" : "") + "</div>" + body;
        if (AI.err) body += '<div class="ta-note" style="margin:10px 0 0;">' + esc(AI.err) + "</div>";
        if (AI.note) body += '<div class="ta-note ta-ok" style="margin:10px 0 0;">' + esc(AI.note) + "</div>";
        if (AI.out && M && !AI.keyEdit) body += '<div class="ta-ai-prev">' + summaryHtml(M, AI.out, AI.chk, AI.at, pageColours()) + "</div>";
        const h = '<div class="panel ta-ai"><div class="panel-header"><h2>AI action summary</h2><div class="meta">' + (AI.out ? "written at " + esc(AI.at) : "a to-do list for accounts, written from the figures on this page") + "</div>"
            + '<div class="sni-ctl">' + ctl + "</div></div>" + (body ? '<div class="ta-ai-body">' + body + "</div>" : "") + "</div>";
        if (h !== AI.drawn) { box.innerHTML = h; AI.drawn = h; }      // only redraw on a real change, so a key being typed is not wiped by the page redrawing
    }

    function render() {
        const sec = document.querySelector('section[data-tab-content="tradeAc"]');
        if (!sec) return;
        let root = $("taRoot");
        if (!root) { root = document.createElement("div"); root.id = "taRoot"; sec.appendChild(root); }
        if (!allowed()) { root.innerHTML = ""; return; }
        if (!root.dataset.wired) { root.innerHTML = shell(); wire(root); root.dataset.wired = "1"; }
        if (S.status === "idle") { load(); return; }
        const M = S.model;
        $("taAsOf").textContent = S.status === "loading" ? "Reading Wiise…" : S.status === "error" ? "" : "Live from Wiise at " + S.at + ".";
        const notes = [];
        if (S.status === "error") notes.push('<div class="ta-note"><b>Could not read the account from Wiise.</b> ' + esc(S.err) + "</div>");
        if (M && !M.exact) notes.push('<div class="ta-note"><b>Matches are "likely", not exact.</b> Wiise keeps the real payment-to-invoice links in <b>Detailed Cust. Ledg. Entries (page 573)</b>, which is not published as a web service'
            + (M.hasDetailed ? " in a form this tab can use" : "") + ". Until it is, settled entries are matched by settlement day, the order number typed on the payment, and amount.</div>");
        if (M && M.exact) notes.push('<div class="ta-note ta-ok">Payment-to-invoice links are read straight from Wiise\'s applied entries.</div>');
        if (S.notes.length) notes.push('<div class="ta-note">' + S.notes.map(esc).join("<br>") + "</div>");
        $("taNotes").innerHTML = notes.join("");
        renderAi();
        if (!M) { root.querySelector("#taTable tbody").innerHTML = `<tr><td colspan="11" class="empty">${S.status === "loading" ? "Reading the account from Wiise…" : "Nothing loaded."}</td></tr>`; return; }

        // ---- tiles ----
        $("taKBal").textContent = fmtMoneyFull(M.balance);
        $("taKBalSub").textContent = Math.abs(M.balance) < 0.005 ? "balanced" : "should be $0.00 · " + fmtMoneyFull(M.overdueNet) + " of it past its due date";
        $("taKOwed").textContent = fmtMoneyFull(M.owed.amt);
        $("taKOwedSub").textContent = plural(M.owed.n, "entry").replace("entrys", "entries") + (M.overdue.n ? " · " + fmtMoneyFull(M.overdue.amt) + " past due" : "");
        $("taKCred").textContent = fmtMoneyFull(M.credit.amt);
        $("taKCredSub").textContent = plural(M.credit.n, "payment / credit") + " sitting on the account";
        $("taKNopay").textContent = fmtMoneyFull(M.nopay.amt);
        $("taKNopaySub").textContent = plural(M.nopay.n, "invoice") + " older than " + NEW_DAYS + " days";
        $("taKOld").textContent = M.oldest ? plural(M.oldest.days, "day") : "—";
        $("taKOldSub").textContent = M.oldest ? (TYPE_SHORT[M.oldest.type] || M.oldest.type) + " " + M.oldest.no + " · " + fmtDate(M.oldest.date) : " ";

        // ---- open entries ----
        const openAll = M.entries.filter(e => e.open);
        const pass = (e, skip) => (skip === "reason" || !S.f.reason || e.reason === S.f.reason) && (!S.f.side || (REASONS[e.reason] || {}).side === S.f.side)
            && (skip === "branch" || !S.f.branch || (e.branch || "(none)") === S.f.branch) && (skip === "user" || !S.f.user || e.user === S.f.user)
            && (!S.f.q || hay(M, e).includes(S.f.q.trim().toLowerCase()));
        const opts = (id, vals, all, cur) => { $(id).innerHTML = `<option value="">${all}</option>` + [...vals].sort().map(v => `<option value="${escapeAttr(v)}"${v === cur ? " selected" : ""}>${esc(v)}</option>`).join(""); };
        opts("taBranch", new Set(openAll.filter(e => pass(e, "branch")).map(e => e.branch || "(none)").concat(S.f.branch || [])), "All branches", S.f.branch);
        opts("taUser", new Set(openAll.filter(e => pass(e, "user")).map(e => e.user).concat(S.f.user || []).filter(Boolean)), "Posted by anyone", S.f.user);
        $("taSide").value = S.f.side; if ($("taSearch").value !== S.f.q) $("taSearch").value = S.f.q;

        const per = new Map();
        for (const e of openAll.filter(e => pass(e, "reason"))) { const r = per.get(e.reason) || { n: 0, amt: 0 }; r.n++; r.amt += e.rem; per.set(e.reason, r); }
        $("taReasons").classList.toggle("has-pick", !!S.f.reason);
        $("taReasons").innerHTML = REASON_ORDER.filter(k => per.has(k)).map(k => { const R = REASONS[k], r = per.get(k);
            return `<div class="kpi ${R.tint}${S.f.reason === k ? " active" : ""}" data-ta-reason="${k}" title="${escapeAttr(R.tip)}"><div class="label">${esc(R.label)}</div><div class="value">${fmtMoneyFull(r.amt)}</div>
                <div class="sub">${plural(r.n, R.side === "owed" ? "invoice" : "payment / credit")}</div></div>`; }).join("") || '<div class="ta-dim" style="padding:6px 2px;">Nothing is open on the account.</div>';

        const rows = openAll.filter(e => pass(e)).sort(sorter(M, S.sort));
        root.querySelectorAll("#taTable th[data-ta-sort]").forEach(th => { th.classList.remove("sorted-asc", "sorted-desc"); if (th.dataset.taSort === S.sort.key) th.classList.add("sorted-" + S.sort.dir); });
        const tot = rows.reduce((t, e) => t + cents(e.rem), 0) / 100, totAmt = rows.reduce((t, e) => t + cents(e.amt), 0) / 100;
        root.querySelector("#taTable tbody").innerHTML = rows.length ? rows.map(e => {
            const k = "o" + e.id, open = S.open.has(k), o = e.order && M.orders.get(e.order), by = raisedBy(M, e);
            return `<tr data-ta-row="${k}" style="cursor:pointer;${open ? treeRowStyle(1) : ""}">
                <td><span style="display:inline-block; width:14px; color:var(--tree-tint);">${open ? "▾" : "▸"}</span>${docCell(e)}</td>
                <td>${fmtDate(e.date)}</td><td class="num">${ageBadge(e.days)}</td><td>${esc(e.branch)}</td>
                <td title="${escapeAttr(e.ext || e.desc)}">${esc(e.ext || (e.type === "Invoice" ? "" : e.desc))}</td>
                <td>${e.order ? esc(e.order) + (o && o.open ? wiiseDocLinkHtml("Sales Order", e.order) : "") : e.quote ? esc(e.quote) : '<span class="ta-dim">—</span>'}</td>
                <td>${by ? esc(by) : '<span class="ta-dim" title="' + (e.order ? "Raised before the Wiise change log was switched on (" + (M.logFrom ? fmtDate(M.logFrom) : "26 Oct 2026") + "), so nobody is recorded." : "No sales order behind this entry.") + '">—</span>'}</td>
                <td title="${escapeAttr(e.user)}">${esc(e.user)}</td><td class="num">${signed(e.amt)}</td><td class="num"><b>${signed(e.rem)}</b>${e.overdue ? '<div class="ta-od" title="Past its due date of ' + fmtDate(e.due) + '">past due</div>' : ""}</td>
                <td class="ta-why" title="${escapeAttr(REASONS[e.reason].tip)}"><b>${esc(REASONS[e.reason].label)}</b><span>${esc(e.why)}</span></td></tr>`
                + (open ? `<tr><td colspan="11" class="ta-detail">${detail(M, e)}</td></tr>` : "");
        }).join("") + `<tr class="ds-total"><td colspan="8">Total (${plural(rows.length, "entry").replace("entrys", "entries")})</td><td class="num">${fmtMoneyFull(totAmt)}</td><td class="num">${fmtMoneyFull(tot)}</td><td></td></tr>`
            : `<tr><td colspan="11" class="empty">${openAll.length ? "No open entries match these filters." : "Nothing is open: the account is balanced."}</td></tr>`;
        $("taMeta").textContent = rows.length ? plural(rows.length, "entry").replace("entrys", "entries") + (S.f.reason ? " · " + REASONS[S.f.reason].label : "") : "";

        // ---- full history ----
        $("taHToggle").textContent = S.h.on ? "Hide the full history" : "Show the full history";
        $("taHWrap").style.display = S.h.on ? "" : "none"; $("taHCtl").style.display = S.h.on ? "" : "none";
        const first = M.entries.length ? M.entries[M.entries.length - 1].date : "";
        $("taHMeta").textContent = plural(M.entries.length, "entry").replace("entrys", "entries") + (first ? " since " + fmtDate(first) : "");
        if (!S.h.on) return;
        $("taHType").value = S.h.type; $("taHState").value = S.h.state; if ($("taHSearch").value !== S.h.q) $("taHSearch").value = S.h.q;
        const hq = S.h.q.trim().toLowerCase();
        const hrows = M.entries.filter(e => (!S.h.type || e.type === S.h.type) && (!S.h.state || (S.h.state === "open") === e.open) && (!hq || hay(M, e).includes(hq))).sort(sorter(M, S.h.sort));
        root.querySelectorAll("#taHTable th[data-ta-hsort]").forEach(th => { th.classList.remove("sorted-asc", "sorted-desc"); if (th.dataset.taHsort === S.h.sort.key) th.classList.add("sorted-" + S.h.sort.dir); });
        const withTxt = e => {
            if (e.open) return '<span class="ta-tag likely">open</span>';
            if (e.links.length) return e.links.slice(0, 3).map(l => { const x = M.byId.get(l.id); return x ? esc((TYPE_SHORT[x.type] || "") + " " + x.no) : ""; }).join(", ") + (e.links.length > 3 ? " +" + (e.links.length - 3) : "")
                + (e.links[0].how === "applied" ? "" : ' <span class="ta-dim">(likely)</span>');
            if (e.group) return '<span class="ta-dim">with ' + e.group.ids.length + " others that day</span>";
            return '<span class="ta-dim">—</span>';
        };
        root.querySelector("#taHTable tbody").innerHTML = hrows.length ? hrows.slice(0, S.h.limit).map(e => {
            const k = "h" + e.id, open = S.open.has(k);
            return `<tr data-ta-row="${k}" style="cursor:pointer;${open ? treeRowStyle(1) : ""}">
                <td><span style="display:inline-block; width:14px; color:var(--tree-tint);">${open ? "▾" : "▸"}</span>${fmtDate(e.date)}</td><td>${docCell(e)}</td>
                <td title="${escapeAttr(e.desc)}">${esc(e.desc)}</td><td title="${escapeAttr(e.ext)}">${esc(e.ext)}</td><td>${esc(e.branch)}</td><td>${esc(e.user)}</td>
                <td class="num">${signed(e.amt)}</td><td class="num">${e.open ? "<b>" + signed(e.rem) + "</b>" : '<span class="ta-dim">—</span>'}</td>
                <td>${e.open ? "" : e.closedAt ? fmtDate(e.closedAt) : "—"}</td><td>${withTxt(e)}</td></tr>`
                + (open ? `<tr><td colspan="10" class="ta-detail">${detail(M, e)}</td></tr>` : "");
        }).join("") : '<tr><td colspan="10" class="empty">No entries match.</td></tr>';
        $("taHMore").innerHTML = hrows.length > S.h.limit ? `<button type="button" class="more-btn" id="taHMoreBtn">Show more (${fmtInt(hrows.length - S.h.limit)} hidden)</button>` : "";
    }

    window.renderTradeAc = render;
    window.tradeAc = { state: S, build, reload: load, ai: { state: AI, factsOf, pairsOf, checkOf, summaryHtml, workbookOf, test: aiTest, ask: askAi, subjectOf, xlsxName, emailDoc }, inject(raw, today) { S.model = build(raw, today || melToday()); S.model.hasDetailed = !!raw.dtl; S.status = "ready"; S.at = "test"; render(); } };
})();
