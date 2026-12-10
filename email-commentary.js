// ============================================================
// email-commentary.js: the wording brief for the AI dot points of the
// morning sales email, in ONE place (Faik, 2026-12-10).
//
// Used by two callers, so they can never drift apart:
//   scripts/daily-email.js   the morning robot (Node)
//   ai-models.js             the owner's "Test" in the AI model window (browser)
// The robot sends request(model, system, figures) as it is; the page's
// test sends the very same request with the model the owner picked.
// Nothing here is secret and nothing here calculates a figure.
// ============================================================
(function (root, factory) {
    if (typeof module === "object" && module.exports) module.exports = factory();
    else root.emailCommentary = factory();
})(typeof self !== "undefined" ? self : this, function () {
"use strict";
const STYLE_RULES = [
    "Use only the figures provided. Quote them as given, rounded sensibly (for example $401k, 19% of target); do not derive new totals or forecasts of your own. If something needed is missing, leave it out rather than guessing.",
    "This is read by the whole team, so name a salesperson only to recognise a result that is ahead of pace or on target; describe shortfalls at branch or team level, not by person.",
    "Australian English, matter-of-fact and encouraging without hype. Output format: each dot point on its own line starting with a hyphen and a space, and nothing else: no greeting, no intro line, no sign-off, no headings, no emojis. One point per idea, each a single plain sentence of at most about 25 words, and no two points making the same observation. If the figures do not support that many distinct points, write fewer rather than padding.",
    "So the points can be skimmed, put the one or two things that matter most in each point in bold by wrapping them in double asterisks, like **$401k** or **Dandenong** or **19% of target**: the key figure, and the branch, person or product it belongs to. Bold short phrases only, never a whole sentence, and use no other markdown.",
];
const SUMMARY_KEYS = "In the figures: sales = invoiced sales excluding tax; prev = the same figure for the period before; target = the sales target for the period; pct and every field ending in Pct are percentages already; perDay = sales per selling day; days = selling days; cum = month to date; codes under kits are item codes with units sold.";
const COMMENTARY_SYSTEM = [
    "You write the short opening dot points of a daily sales email at an Australian HVAC wholesaler. It goes to internal staff every morning, above a picture of the sales dashboard they already know.",
    "You are given the dashboard's own figures as JSON: month-to-date sales, goods shipped but not yet invoiced, gross profit, selling days, each branch and each salesperson against their monthly sales target, and two product quantity targets (AirTouch kits and Omniflow units).",
    "Write 10 to 12 dot points that walk a busy reader through where the month stands and what matters today. Cover, in roughly this order: sales so far against the month's target and against where they should be at this point of the month; goods shipped but not yet invoiced and what they add; gross profit and margin; the daily rate achieved so far and the rate now required; each branch in turn; the salespeople picture; the AirTouch kit target; the Omniflow target; and what would most help close the gap.",
].concat(STYLE_RULES).join("\n\n");
const WEEKLY_SYSTEM = [
    "You write the short opening dot points of a weekly sales email at an Australian HVAC wholesaler. It goes to internal staff on Monday morning, above a picture of last week's figures.",
    "You are given last week's figures as JSON: the week's sales, gross profit and target (the week's share of the monthly target), the same for the week before, each branch and each salesperson, two product quantity targets (AirTouch kits and Omniflow units), the month's weeks so far, and where the week left the month.",
    "Write 6 to 8 dot points: how the week went against its target and against the week before; margin; each branch; salesperson results worth recognising; the AirTouch kit and Omniflow units; and where the week leaves the month against its target.",
    SUMMARY_KEYS,
].concat(STYLE_RULES).join("\n\n");
const MONTHLY_SYSTEM = [
    "You write the short opening dot points of a monthly sales email at an Australian HVAC wholesaler. It goes to internal staff on the first working day of the new month, above a picture of the closed month's figures.",
    "You are given the closed month's figures as JSON: sales, gross profit and target, the same for the month before, each branch and each salesperson with target met or missed and margin (gpPct), two product quantity targets (AirTouch kits and Omniflow units), the month week by week, and the financial year to date against budget (fy).",
    "Write 8 to 10 dot points: the month's sales against target; against the month before; gross profit and margin; each branch in turn; salespeople who met target; the AirTouch kit and Omniflow targets; the strongest and weakest week; and the financial year to date against budget.",
    SUMMARY_KEYS,
].concat(STYLE_RULES).join("\n\n");
function commentaryInput(res) {
    const f = res.f;
    const rows = (t, names) => t.rows.filter(r => r.target > 0).map(r => ({ code: r.entity, name: names[r.entity] || undefined, target: Math.round(r.target), sales_so_far: Math.round(r.cyVal),
        pct_of_target: +(r.pctAchieved * 100).toFixed(1), status: r.status, required_daily: Math.round(r.requiredDaily) }));
    const tot = t => ({ target: Math.round(t.total.target), sales_so_far: Math.round(t.total.cyVal), pct_of_target: t.total.pctAchieved == null ? null : +(t.total.pctAchieved * 100).toFixed(1),
        status: t.total.status, target_per_day: Math.round(t.total.targetDaily), actual_per_day: Math.round(t.total.actualDaily), required_per_day: Math.round(t.total.requiredDaily) });
    return {
        date: res.today, month: f.monthLabel, figures_as_of: res.asOf,
        selling_days: { total: f.sd.total, passed: f.sd.passed, remaining: f.sd.remaining, pct_of_month_passed: f.sd.total ? +(f.sd.passed / f.sd.total * 100).toFixed(1) : null },
        month_to_date: { sales_excl_tax: Math.round(f.sales), shipped_not_invoiced: Math.round(f.sni), sales_plus_shipped_not_invoiced: Math.round(f.total),
                         gross_profit: Math.round(f.gp), gross_profit_pct: +(f.gpPct * 100).toFixed(2), invoices: f.invoices },
        branches: { total: tot(f.branch), rows: rows(f.branch, res.names.branch || {}) },
        salespeople: { total: tot(f.salesperson), rows: rows(f.salesperson, res.names.salesperson || {}) },
        quantity_targets: (f.kits || []).map(k => ({ name: k.title, monthly_target_units: k.target, units_sold: k.qty, pct_of_target: +(k.pctAchieved * 100).toFixed(1), status: k.status,
                                                    required_per_day: +Math.max(0, k.requiredDaily).toFixed(1), by_item: k.rows.map(r => ({ item: r.label, units: r.qty })) })),
    };
}
// Rounds the weekly / monthly figures for the model: dollars to whole numbers, ratios to percentages with one decimal.
function slim(v, key) {
    if (Array.isArray(v)) return v.map(x => slim(x));
    if (v && typeof v === "object") { const o = {}; for (const k in v) if (k !== "from" && k !== "to") o[k] = slim(v[k], k); return o; }
    if (typeof v === "number") return /pct$/i.test(key || "") ? +(v * 100).toFixed(1) : /^(qty|prev|mtd|weekTarget)$/.test(key || "") && Math.abs(v) < 1000 ? +v.toFixed(1) : Math.round(v);
    return v;
}

// The request both callers send. Only the model differs between them.
function request(model, system, figures) {
    return {
        model: model,
        max_tokens: 8000,
        // If a safety classifier declines, the API re-runs the request on its default fallback model.
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",
        system: system,
        messages: [{ role: "user", content: "The figures:\n\n" + JSON.stringify(figures, null, 1) }],
    };
}
// The answer's text cut into its dot points (leading hyphens, bullets and numbers dropped).
function pointsOf(text) {
    return text ? String(text).split(/\n+/).map(p => p.replace(/^\s*(?:[-•–]|\*(?!\*)|\d+[.)])\s*/, "").trim()).filter(Boolean) : [];
}
return { STYLE_RULES, SUMMARY_KEYS, COMMENTARY_SYSTEM, WEEKLY_SYSTEM, MONTHLY_SYSTEM, commentaryInput, slim, request, pointsOf };
});
