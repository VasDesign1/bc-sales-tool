// ============================================================
// help.js — Help mode ("?" button in the header).
// OFF by default: no hover explanations. ON: hover anything — a sidebar
// tab, a toolbar filter, a button, a KPI tile, a chart card, a column
// header, a table cell, a status badge — and a floating box says what it
// is and how it is worked out. Clicks keep working while help is on.
// Wording lives here, grouped by what it matches. When something has no
// entry, the element's own title text (if any) is shown instead.
// ============================================================
(function () {
    'use strict';
    let helpOn = false;
    const B = (title, body, note) => '<strong>' + title + '</strong>' + body + (note ? '<em>' + note + '</em>' : '');

    // ---- Sidebar groups ----
    const GROUPS = {
        'Dashboards': B('Dashboards', 'The day-to-day views: overall figures, branch and salesperson results, items, customers, quotes, blanket orders and returns. All of them follow the toolbar period and filters.'),
        'Time Analytics': B('Time Analytics', 'Views that look at how sales move over time: month to date, rolling 12 months, month on month, daily pattern, customer retention, forecasting, Pareto and the decomposition tree.'),
        'Targets & Run Rate': B('Targets & Run Rate', 'Actual sales and margin against the budget. Targets come from the Excel in the Sales Budgets-Targets folder on SharePoint, read with your own sign-in; nothing is typed into the tool.'),
        'Lists': B('Lists', 'Working lists to act on, such as goods shipped but not yet invoiced.'),
        'Finance': B('Finance', 'The general ledger view. Visible to the finance group only; the figures come straight from the Wiise ledger, not from the sales documents.'),
        'Operations': B('Operations', 'How the work gets done rather than how much was sold: who raised, changed, shipped, invoiced and received what. Visible to a short list of people only.'),
    };

    // ---- Sidebar tabs (also used by the tab strip in Tab View) ----
    const TABS = {
        dailySnapshot: B('Daily Snapshot', 'The first page you see: this month so far in one view. Sales plus goods shipped but not yet invoiced, gross profit, and the sales run rate for every branch and salesperson against target. It always shows the current calendar month, whatever the Period in the toolbar says.'),
        overview: B('Overview','The headline figures for the loaded period: sales, gross profit, quantity, the adjusted set (with returns taken off), the open pipeline, and the main charts. Everything follows the Period and the filters in the toolbar.'),
        deepInsights: B('Deep Insights', 'Nineteen visual analyses built from the same loaded invoices: sales flow, sunburst, salesperson radar, funnel, treemap, heatmaps, RFM segments, cohorts, geography and more. Good for spotting patterns rather than reading exact numbers.'),
        branch: B('Branch Sales', 'Sales, gross profit and volume by branch. The branch is the Wiise location on each invoice line, so one invoice can be split across branches. Monthly trend, top branches, GP, volume, a fiscal-year by month table and a drill-down tree.'),
        salesperson: B('Salesperson Sales', 'Sales, gross profit and volume by salesperson. The salesperson is the code on the invoice header. Monthly trend, top salespeople, GP, volume, a fiscal-year by month table and a drill-down tree.'),
        byItem: B('Sales by Item', 'What sold: the top 20 items, the split by item category, an item Pareto, and a searchable table of every item in the period. Click an item to see which customers bought it.'),
        customerItem: B('Customer × Item', 'Who buys what. Builds a universe of customers against items, then shows buyers and non-buyers, how much of the universe each salesperson covers, and the items and customers in scope.'),
        eom: B('EOM Report', 'The end-of-month report at invoice-line level: every line with its sell price, cost, GP and GP %. Flags for unusually low or high margins, a drill-down tree and an export to Excel.'),
        quotes: B('Sales Quote Overview', 'Sales quotes from Wiise, open and historic: value, count, win rate, quoting trend, and the split by salesperson, item category, assigned user and campaign. Expand a customer to see its quotes and lines.'),
        blanketOrders: B('Blanket Sales Order Overview', 'Blanket (standing) sales orders from Wiise: value, count, status, win rate, trend, and the split by salesperson, item category, assigned user and campaign.'),
        returns: B('Sales Returns Overview', 'Posted credit memos in the period: the return rate against sales, credit by customer and by item, the GP impact, and the memo list.'),
        mtd: B('Month-to-Date', 'This month so far, day by day, building up to today. It uses the current calendar month regardless of the Period in the toolbar; the other filters still apply.'),
        mat: B('Moving Annual Total', 'A rolling 12-month total of sales for each month, compared with the same rolling total a year earlier. Smooths out seasonality so the underlying direction is visible.'),
        pop: B('Period-over-Period', 'Each month against the month before it: sales, growth in dollars and percent, and the GP for the month.'),
        dailySales: B('Daily Sales Matrix', 'A calendar grid: one row per week, one column per weekday, sales in each cell. Shows which days of the week carry the sales.'),
        demographics: B('Sales Demographics', 'Sales split three ways: by item category, by the customer’s city, and by the customer posting group from Wiise.'),
        retention: B('Customer Retention', 'For each month, how many customers bought for the first time in the period and how many were returning. Click a month to see the customers.'),
        retentionHistory: B('Customer Retention History', 'One row per customer: first and last purchase, days since, the longest gap, invoices and sales, and a status of Active, New, Returning or Lost with the reason.'),
        forecast: B('Sales Forecasting', 'Monthly sales projected forward. Pick a method and how many months ahead, then Update forecast. Actual months are drawn solid, forecast months dashed.'),
        pareto: B('Sales Pareto (80/20)', 'How concentrated the sales are: the few customers, products, salespeople or days that make up most of the total, with the cumulative percentage line.'),
        decomposition: B('Sales Decomposition', 'A tree that splits the total sales through up to five levels you choose, for example Branch, then Salesperson, then Customer. Each level shows its share of the total.'),
        branchTarget: B('Branch Sales & Targets', 'Every loaded month by branch: Sales $, GP $, GP %, the Sales $ target for that branch and month from the budget file, the difference, and the percent achieved. The month row carries the total of all branch targets.'),
        branchSalesRate: B('Branch Sales Run Rate', 'For the chosen month: each branch’s sales against its target, as a daily run rate across the selling days of the month. Shows whether the branch is on track, what it still needs per day, and comparison charts underneath.'),
        branchMarginRate: B('Branch Margin Run Rate', 'Gross margin dollars by branch for the current month against a target, as a daily run rate. Targets on this tab are typed in and saved on this computer; there is no branch margin budget in the file yet.'),
        salespersonSalesRate: B('Salesperson Sales Run Rate', 'For the chosen month: each salesperson’s sales against their budget target, as a daily run rate across the selling days of the month. Shows whether they are on track, what they still need per day, and comparison charts underneath.'),
        kitTargets: B('AirTouch & Omniflow Targets', 'Units sold of the AirTouch kit codes and the Omniflow codes against their monthly quantity targets, for any month. Click a code to see who sold it, to whom and on which invoice. Each side has its own chart underneath.'),
        salespersonMarginRate: B('Salesperson Margin Run Rate', 'For the chosen month: each salesperson’s gross margin dollars against their GP budget target, as a daily run rate. Same layout as the sales run rate.'),
        pnl: B('Profit & Loss (Ledger)', 'The P&L read straight from the Wiise general ledger for the toolbar period: income, cost of goods sold, gross profit, expenses and net profit, month by month, by account, with the account map. Independent of the sales documents.'),
        overdueAc: B('Overdue Accounts', 'Every customer whose overdue balance is not $0, with its account manager (the Salesperson Code on the customer card), its oldest unpaid overdue invoice and where it is on the way to being put on hold. Day 40 is the due date of that invoice plus 10 days, when the account manager is warned; day 45 is 5 days later, when the account goes on hold. A day on a weekend or public holiday moves to the next working day. The Email draft panel shows the day-40 or day-45 email for all account managers and sends it only to the addresses you type, with one Excel file per account manager. Live since 10 Dec 2026: the robot sends the real emails at 1:00 PM and sets Blocked = All on day 45; from this tab a draft goes only to the addresses you type and nothing is changed in Wiise.'),
        tradeAc: B('Trade A/C 2420', 'The cash-sale account 2420 Trade A/C-Electrical (COD), read live from the Wiise customer ledger. It should always be $0. The cards say why it is not: invoices with no payment, payments that were never applied, money paid up front on an order or quote, and so on. Click a card to filter, click an entry to see its order, shipments, invoice, who raised and posted it, and what it was settled with. The AI action summary button writes a to-do list for accounts from the open entries (apply these payments, chase these invoices, and so on), shows it, and can email it to you with an Excel list attached; it needs a Claude API key, which is kept only in your browser. Nothing is changed in Wiise.'),
        staffActivity: B('Staff Activity', 'Who raised, changed, shipped, invoiced and received what, by employee, branch, customer or supplier, salesperson or period. Orders raised and changed come from the Wiise Change Log; shipments, receipts, invoices and credit memos come from the user recorded on the posting. It reads its own file, written by the robot, and does not follow the toolbar filters.'),
        keyCustomers: B('Key Customer Sales', 'Not built yet.'),
        shippedNotInv: B('Shipped Not Invoiced', 'The list behind the Shipped Not Invoiced figures: every sales order with goods delivered but not invoiced yet, oldest first. Click a branch card to filter, group by branch, salesperson or customer, and click an order to see its item lines. Value is before GST; days waiting counts from the posted shipment.'),
        ordersPastDel: B('Orders past Delivery', 'Not built yet.'),
    };

    // ---- Header, toolbar and other things found by element id ----
    const IDS = {
        headerTitle: B('Current tab', 'The name of the tab you are on.'),
        loadBtn: B('Load sales', 'Loads live data from Wiise for the Period in the toolbar: posted invoices and their lines, credit memos, shipments, value entries for cost, locations and customers. Takes longer for long periods; for a quick look use Fast lookup.'),
        loadLookupBtn: B('Fast lookup', 'Opens a ready-made snapshot of the last 12 months, captured automatically three times a day (morning, midday, evening, Melbourne time). Everything on every tab then works on that snapshot in a few seconds. Needs your Microsoft sign-in and the snapshot passphrase, asked once per device.'),
        loadLookupMenu: B('Snapshot slots', 'Pick the morning, midday or evening capture. The time shown is when that snapshot was taken.'),
        userBadge: B('Signed-in user', 'The Microsoft account the tool is using. Wiise, SharePoint and the targets file are all read with this account’s own permissions.'),
        periodBadge: B('Loaded period', 'The date range of the data currently loaded. The toolbar can narrow it, not widen it; widen the Period and Load sales again for more.'),
        costQualityBadge: B('Cost quality', 'How the cost figures were obtained. Value entries from Wiise give the exact item cost; when they are missing the tool falls back to the unit cost on the line and says so here.'),
        snapshotBadge: B('Figures as of', 'Shown when a Fast lookup snapshot is in use: the time the snapshot was captured. Live Load sales clears it.'),
        themeBtn: B('Theme', 'Changes the colours and fonts of the whole tool. Your choice is kept on this computer.'),
        signOutBtn: B('Sign out', 'Signs the tool out of your Microsoft account.'),
        helpBtn: B('Help (?)', 'Turns help on or off. While it is on, hover over anything to see what it means.'),
        tabViewWrap: B('Tab View', 'ON: the sidebar hides and every tab appears as a strip of buttons under the filters, so the page uses the full width. OFF: the usual sidebar layout. Kept on this computer.'),
        tabViewSwitch: B('Tab View', 'ON: the sidebar hides and every tab appears as a strip of buttons under the filters, so the page uses the full width. OFF: the usual sidebar layout. Kept on this computer.'),
        permBtn: B('Permissions', 'Owner only. Opens a window with every person and every tab, button and section. Click a box to show or hide it for that person, or on the Everyone row for all the others, then Save. People get the change within 5 minutes. It hides things in this tool; it does not change anybody\'s rights in Wiise.'),
        tabStrip: B('Tabs', 'The same tabs as the sidebar, in the same groups. Click one to open it.'),
        fromDate: B('From', 'Start of the Period. Only invoices posted on or after this date count. Typing a date clears Quick range and Month.'),
        toDate: B('To', 'End of the Period. Only invoices posted on or before this date count. Typing a date clears Quick range and Month.'),
        quickRange: B('Quick range', 'Sets From and To in one go: last 30 or 90 days, 6 or 12 months, year to date, or the current fiscal year (July to June).'),
        monthPicker: B('Month', 'Sets the Period to one calendar month. The list runs from Wiise’s first month to now. Picking a month clears Quick range.'),
        monthPickerField: B('Month', 'Sets the Period to one calendar month. The list runs from Wiise’s first month to now. Picking a month clears Quick range.'),
        locationFilter: B('Branch filter', 'Keeps only invoice lines whose Wiise location is this branch. Line-based, so an invoice with lines from two branches is split. “(no location)” is lines with no branch at all, such as freight and other charges.'),
        salespersonFilter: B('Salesperson filter', 'Keeps only invoices whose header carries this salesperson code. The code is the person’s initials in Wiise.'),
        customerFilter: B('Customer filter', 'Keeps only invoices for this customer. The list holds the customers billed in the loaded period.'),
        itemFilterBox: B('Item filter', 'Type part of an item number or description and pick one. Keeps only invoice lines for that item.'),
        itemCombo: B('Item filter', 'Type part of an item number or description and pick one. Keeps only invoice lines for that item.'),
        includeRentalsToggle: B('Rentals', 'Rental income (G/L line 7005, for example the monthly Hunter Leisure rental) is left out of every figure by default. Switch it on to include it, which is what Wiise and Power BI totals do.'),
        includeRentalsKnob: B('Rentals', 'Rental income (G/L line 7005) is left out of every figure by default. Switch it on to include it, which is what Wiise and Power BI totals do.'),
        includeRentalsState: B('Rentals', 'Off: rental income excluded. On: included.'),
        aiModelBtn: B('AI model', 'Owner only. Opens a window listing each Claude API key by name, the part of the tool that uses it and where the key lives. Pick Opus 5.5 or Fable 5.2 for each part (used from the next AI call), see what each key has cost with its History, and run a side-by-side Test of the Daily Snapshot dot points or the Trade A/C summary. A test sends no email and does not change the live model.'),
        filterChips: B('Active filters', 'The filters currently applied, as chips. Click the × on a chip to clear that filter.'),
        // Daily Snapshot tab
        dsPeriodMode: B('Month / Financial year / Calendar year', 'Changes the whole tab from this month to the financial year (1 July to 30 June) or the calendar year (1 January to 31 December): sales, gross profit, selling days, targets and run rates. Targets are the monthly targets added up. If the targets file does not cover every month of the year, only the covered months are counted and a note says so. The tab always opens on Month.'),
        dsPaneSales: B('Sales + Shipped Not Invoiced', 'The big figure is this month’s invoiced sales (excluding tax) plus goods already delivered but not yet invoiced. The two parts are shown underneath, and the thin bar shows how the total splits between them.'),
        dsPaneGp: B('Gross Profit, month to date', 'Gross profit in dollars and as a percentage on this month’s invoiced sales, the same figures as the Month-to-Date tab. The second line adds the margin sitting in goods shipped but not yet invoiced; it is marked as an estimate when the order lines carry no cost.'),
        exportBtn: B('Export', 'Exports what is on this tab to Excel. Pick the whole tab (every pane on its own sheet), the tiles, any one table, or any one chart as numbers or as a picture. Drill-down tables keep their levels: use the + buttons at the left edge in Excel.'),
        sniScope: B('Show', 'Everything not invoiced is the full chase list. This month only keeps the lines scheduled to ship this month, which is what the Daily Snapshot and Month-to-Date figures add up. Toolbar period only matches the Overview tile.'),
        sniBranches: B('By branch', 'Shipped not invoiced value for each branch (the location on the order line). Click a card to show only that branch; click it again to clear.'),
        sniSp: B('Salesperson', 'Show only the orders of one salesperson (the code on the order).'),
        sniAge: B('Days waiting', 'Show only goods that have waited this long since they were shipped.'),
        sniSearch: B('Search', 'Type part of an order number, customer name, item code or description.'),
        orderInbox: B('Order Inbox', 'Drag a customer email here. The AI reads the email and its attachments and drafts a sales order beside the original: customer, delivery date, delivery address and the lines. Check every field, fix what is wrong, then create the order in Wiise. The order is created Open under your own Wiise login and the attachments are added to it.'),
        aiBot: B('AI Bot', 'A sales chat, on trial. Pick the customer (or the no-account button), then type what the customer needs. The bot finds items in Wiise, checks stock in every branch, and keeps a quote in Wiise so every price and discount is the customer\'s own. On the customer\'s yes the quote becomes a sales order. A customer with no account pays a staff member first. Orange boxes are for staff: pricing a made-to-order item, or confirming payment.'),
        itemChanges: B('Item Changes', 'Every change made on an item card: who made it, when, which field, and the old and new value. Also new and deleted items. It comes from the Wiise Change Log and starts on the day the Item table was switched on there; nothing earlier exists. It does not follow the toolbar filters.'),
        customerChanges: B('Customer Changes', 'Every change made on a customer card: who made it, when, which field, and the old and new value. Also new and deleted customers, ship-to addresses and bank accounts. It comes from the Wiise Change Log and starts on the day the Customer table was switched on there. Bank account numbers show by their last three digits only. It does not follow the toolbar filters.'),
        vendorChanges: B('Vendor Changes', 'Every change made on a vendor card: who made it, when, which field, and the old and new value. Also new and deleted vendors, order addresses and bank accounts. It comes from the Wiise Change Log and starts on the day the Vendor table was switched on there. Bank account numbers show by their last three digits only. It does not follow the toolbar filters.'),
        icReload: B('Activity file', 'When the robot last wrote the file this tab reads (the same file as Staff Activity). The arrow reads the latest file again.'),
        icRange: B('Period', 'A quick period, by the day the change was made (Melbourne time). Custom dates keeps whatever you type in the two date boxes.'),
        icSysLbl: B('Wiise’s own updates', 'On an item: Unit Cost, Last Direct Cost and a few similar fields are rewritten by Wiise itself every time a purchase is posted or costs are adjusted. Nobody typed them, so they are hidden until you tick this box.'),
        icSetupLbl: B('New item set-up', 'When somebody creates an item, the fields they fill in during the first hour are part of creating it. They are left out so that only real later changes show; tick this box to see them too.'),
        icUser: B('Employee', 'Show only the changes of one Wiise login. A login shared by several people shows as one employee. The number in brackets is how many lines they have in the period.'),
        icField: B('Field', 'Show only changes to one field of the card, for example Unit Price or Blocked.'),
        icPart: B('Part of the card', 'The item card itself, or one of the lists behind it: the per-branch stock card (stockkeeping unit, where reorder point and maximum inventory are kept by location), units of measure, suppliers, kit contents. The lists only appear when their tables are switched on in the Wiise Change Log Setup.'),
        icType: B('Kind of change', 'Changed = a field was edited. New = an item was created (or a line added to one of the lists). Deleted = an item or a line was removed.'),
        icQ: B('Search', 'Type part of a number, description or name, field name, or an old or new value.'),
        icClear: B('Clear filters', 'Clears employee, field, part, kind and search. The period stays.'),
        icViewTop: B('View by', 'How the summary table is grouped: by employee, by item, customer or vendor, by field, or by day.'),
        icTiles: B('Totals', 'The totals for the period and filters, and each one can be clicked. Changes, New and Deleted narrow the list at the bottom to just those lines (click again to clear). Touched and Employees regroup the summary table. The last tile shows or hides the updates Wiise makes by itself.'),
        icSum: B('Summary', 'The changes grouped by employee, item, field or day. Click a row to list just its changes underneath; click a column heading to sort.'),
        icList: B('Every change', 'One line per changed field, newest first, with the old and the new value. A new or deleted item is one line. Click an item number to keep only that item; the arrow opens its card in Wiise.'),
        saLive: B('Get latest from Wiise', 'The figures normally come from the file the robot writes several times a day. This button reads everything Wiise holds since that file, with your own sign-in, and adds it on screen. Nothing is saved; the arrow goes back to the file. One press brings both Staff Activity and Item Changes up to date.'),
        icLive: B('Get latest from Wiise', 'Reads the item changes made since the robot last wrote its file, straight from Wiise with your own sign-in, and adds them on screen. Nothing is saved; the arrow goes back to the file. One press brings both Item Changes and Staff Activity up to date.'),
        saReload: B('Activity file', 'When the robot last wrote the staff activity file. The arrow reads the latest file again.'),
        saRange: B('Period', 'A quick period. Picking one also sets the step (daily, weekly or monthly) to suit its length. Custom dates keeps whatever you type in the two date boxes.'),
        saFrom: B('From', 'First day counted. Orders raised and changed use the day they were entered (Melbourne time); posted documents use their posting date.'),
        saTo: B('To', 'Last day counted.'),
        saBranch: B('Branch', 'Show only one branch. For orders it is the location on the order; for shipments and receipts the location of the goods; for invoices the location of their lines.'),
        saUser: B('Employee', 'Show only one Wiise login. A login shared by several people shows as one employee.'),
        saSp: B('Salesperson / purchaser', 'Show only documents carrying this salesperson or purchaser code. This is the code on the document, not the person who entered it.'),
        saParty: B('Customer or supplier', 'Type part of a customer or supplier name or number to keep only their documents.'),
        saClear: B('Clear filters', 'Clears branch, employee, salesperson and customer. The period stays.'),
        saTiles: B('Activity tiles', 'One tile per kind of activity for the period and filters. The big figure is the number of documents (or their value, with Show set to Amounts). Click a tile to list its documents below and to chart it.'),
        saViewTop: B('View by / Then by', 'How the activity table is grouped: by employee, branch, customer or supplier, salesperson or period, with up to three further levels inside.'),
        saThen: B('Then by', 'A second level under each row. Pick one, then click a row to open it. Once it is chosen, another box appears for a third level, and then a fourth, for example employee, then branch, then customer.'),
        saThen2: B('Then by, third level', 'A further level inside the second one. Open a row, then open one of the rows inside it.'),
        saThen3: B('Then by, fourth level', 'One more level inside the third.'),
        saTable: B('Activity table', 'The assigned columns (orders, quotes, blanket orders, purchase orders) count the documents raised in the period for the person in their Assigned User ID now, whoever raised them; they are kept out of the All column because the same documents are already counted as raised. An order made from a quote or a blanket order starts with the assigned user of that quote or blanket order until somebody changes it. To see who assigned what to whom, set View by to Employee and Then by to Assigned to: each person opens into the people their documents are assigned to. Blanket orders raised counts new blanket sales orders, like quotes. Blanket orders turned into orders counts each sales order made from a blanket order, for the person who made the order; one blanket order can produce many orders. Deleted = an order removed from Wiise without any shipment, receipt or invoice, or a quote removed without becoming an order. It is counted on the day it was removed, for the person who removed it, and is kept out of the All column so it never looks like work done. One row per employee (or branch, customer, salesperson, period). A document counts once in a row however many times it was touched. Raised = the person on the first Change Log line of the order. Changed = somebody edited the order later; the first hour of the person who raised it, and the fields Wiise fills in by itself on release and posting, are left out. Click any figure to list the documents behind it.'),
        saChartSel: B('Chart', 'Over time: the chosen activity per day, week or month. Ranking: every activity side by side. Share: who holds what part of the total. Customer split: which customers or suppliers each employee works for. Busiest day and hour: when orders are raised and changed.'),
        saChartMeasure: B('Activity', 'Which activity the chart shows. Clicking a tile sets it too.'),
        saDocs: B('Documents', 'The documents behind the tile or figure you clicked, newest first; everything in the period when nothing is picked. The arrow opens the document in Wiise. Click an order number in the Order column for the full story of that order.'),
        saOthers: B('What is in Others', 'A chart names only the largest few and adds the rest together as the grey Others part. This line opens the full list of what Others is made of, largest first. Click a row to list its documents below. In the customer split chart, clicking one employee’s grey part shows that employee’s Others only.'),
        saDocQ: B('Search', 'Type part of a document number, employee, customer or supplier.'),
        saHistTable: B('Order history', 'Who raised the order, who changed it and when, and who posted each shipment or receipt and invoice against it. Read every change from Wiise adds the field-by-field Change Log for this one order.'),
        ktMonthSel: B('Month', 'Which month the two panels show. The current month shows a live run rate against the target; a past month shows the finished result.'),
        ktKit_airtouch_airtouch: B('AirTouch Kit Targets', 'Units of the four AirTouch kit codes invoiced in the chosen month, against a combined target of 120 units a month. Click a code to open it: salesperson, then customer, then the invoices. Click a column heading to sort.'),
        ktKit_omniflow_omniflow: B('Omniflow Targets', 'Units of the five Omniflow codes invoiced in the chosen month, against a combined target of 150 units a month. Click a code to open it: salesperson, then customer, then the invoices. Click a column heading to sort.'),
        ktCmp_airtouch: B('Chart', 'Which chart to draw: units month by month across the financial year against the target (click a month to open it above), the chosen month day by day against the target pace, or the chosen month split by item code, salesperson or branch.'),
        ktCmp_omniflow: B('Chart', 'Which chart to draw: units month by month across the financial year against the target (click a month to open it above), the chosen month day by day against the target pace, or the chosen month split by item code, salesperson or branch.'),
        dsKit_airtouch: B('AirTouch Kit Targets', 'Units of the four AirTouch kit codes invoiced this month, each code on its own and added together, against a combined target of 120 units a month. Click a code to open it: salesperson, then customer, then the invoices, with the branch and quantity on every row.'),
        dsKit_omniflow: B('Omniflow Targets', 'Units of the five Omniflow codes invoiced this month, each code on its own and added together, against a combined target of 150 units a month. Click a code to open it: salesperson, then customer, then the invoices, with the branch and quantity on every row.'),
        // Run-rate tabs
        spsrMonthSel: B('Month', 'Which budgeted month to look at. The current month shows a live run rate; a past month shows the finished result; a future month shows the target only.'),
        spmrMonthSel: B('Month', 'Which budgeted month to look at. The current month shows a live run rate; a past month shows the finished result; a future month shows the target only.'),
        brsrMonthSel: B('Month', 'Which budgeted month to look at. The current month shows a live run rate; a past month shows the finished result; a future month shows the target only.'),
        spsrCmpView: B('Comparison view', 'Which chart to draw underneath: target vs actual, percent achieved, ahead or behind, monthly targets across the year, one person across the year, year-to-date cumulative, or share of total.'),
        spmrCmpView: B('Comparison view', 'Which chart to draw underneath: target vs actual, percent achieved, ahead or behind, monthly targets across the year, one person across the year, year-to-date cumulative, or share of total.'),
        brsrCmpView: B('Comparison view', 'Which chart to draw underneath: target vs actual, percent achieved, ahead or behind, monthly targets across the year, one branch across the year, year-to-date cumulative, or share of total.'),
        spsrCmpRep: B('Salesperson', 'The salesperson drawn in the “one salesperson, whole FY” chart.'),
        spmrCmpRep: B('Salesperson', 'The salesperson drawn in the “one salesperson, whole FY” chart.'),
        brsrCmpRep: B('Branch', 'The branch drawn in the “one branch, whole FY” chart.'),
        // Forecast / decomposition / pareto controls
        fcMethod: B('Forecast method', 'Linear trend fits a straight line through the monthly history. 3-month moving average carries the average of the last three months forward. 3-month MA + trend does the same and adds the recent slope.'),
        fcHorizon: B('Horizon', 'How many months ahead to forecast.'),
        decompL1: B('Level 1', 'The first way the total is split. Each further level splits the one above it.'),
        decompL2: B('Level 2', 'Splits each level-1 group further. Leave blank to stop here.'),
        decompL3: B('Level 3', 'Splits each level-2 group further. Leave blank to stop here.'),
        decompL4: B('Level 4', 'Splits each level-3 group further. Leave blank to stop here.'),
        decompL5: B('Level 5', 'Splits each level-4 group further. Leave blank to stop here.'),
        rhStatusFilter: B('Status', 'Show only customers with this status: New is a first purchase in the last 90 days, Returning came back after a gap of more than 180 days, Active buys regularly, Lost has not bought for more than 180 days.'),
        cxiView: B('View by', 'Customer → items lists the items for one customer; Item → customers lists the customers for one item.'),
        cxiCustomer: B('Customer', 'The customer in scope for the Customer → items view.'),
        cxiItem: B('Item', 'The item in scope for the Item → customers view.'),
        cxiSalesperson: B('Salesperson', 'Narrows the universe to customers who belong to this salesperson on their customer card.'),
        cxiStatus: B('Show', 'Buyers bought the item in the period; non-buyers are in the universe but did not.'),
        diRadarPeriod: B('Radar period', 'Which slice of the loaded data the salesperson radar uses.'),
        diRfmTopN: B('Top N', 'How many customers to include in the RFM segmentation.'),
        diHeatmapTopN: B('Top N', 'How many customers to show on the profit density heatmap.'),
        diSparkTopN: B('Top N', 'How many customers to show in the sparkline grid.'),
        pnlMonthlyType: B('Chart type', 'How to draw the month-by-month P&L.'),
        pnlBreakGroup: B('Breakdown group', 'Which part of the statement the breakdown chart draws: income, COGS, expense accounts, or the four totals.'),
        pnlBreakType: B('Chart type', 'How to draw the breakdown by account.'),
        pnlBreakTop: B('Top N', 'How many accounts to show before the rest are grouped as Other.'),
    };

    // ---- KPI tiles, matched on the tile label ----
    const KPIS = [
        [/^sales \(excl\. tax\)$/i, B('Sales (excl. tax)', 'Posted sales invoice lines in the period, net of invoice discount, before GST. Credit memos are not taken off here; see Adjusted Sales for that.')],
        [/^gross profit \$$/i, B('Gross Profit $', 'Sales less the item cost of what was sold. Cost comes from the Wiise value entries, so it is the real posted cost, not the unit cost on the line.')],
        [/^gross profit %$/i, B('Gross Profit %', 'Gross Profit $ divided by Sales.')],
        [/^quantity sold$/i, B('Quantity sold', 'Units on the invoice lines in the period.')],
        [/^adjusted sales$/i, B('Adjusted Sales', 'Sales less posted credit memos (returns and credits) in the period. The figure to compare with the ledger.')],
        [/^adjusted cost$/i, B('Adjusted Cost', 'Item cost of what was sold, with the cost of returned stock taken back out.')],
        [/^adjusted profit$/i, B('Adjusted Profit', 'Adjusted Sales less Adjusted Cost.')],
        [/^adjusted profit margin$/i, B('Adjusted Profit Margin', 'Adjusted Profit divided by Adjusted Sales.')],
        [/^outstanding sales orders$/i, B('Outstanding Sales Orders', 'Open sales orders in Wiise right now, not yet shipped. Current state, not tied to the Period.')],
        [/^shipped not invoiced$/i, B('Shipped Not Invoiced', 'Goods shipped on sales orders that have not been invoiced yet. Current state, not tied to the Period.')],
        [/^outstanding invoices$/i, B('Outstanding Invoices', 'Posted invoices not yet paid. Current state, not tied to the Period.')],
        [/^revenue$/i, B('Revenue', 'Sales for this customer in the period, net of invoice discount, before GST.')],
        [/^gp\$$/i, B('GP $', 'Sales less item cost for this customer in the period.')],
        [/^invoices$/i, B('Invoices', 'Number of posted invoices in the period.')],
        [/^total selling days$/i, B('Total Selling Days', 'Working days in the month: Monday to Friday, less Victorian public holidays.')],
        [/^selling days passed$/i, B('Selling Days Passed', 'Working days from the 1st up to the last day the figures cover: today once today’s sales are in, otherwise yesterday (a morning snapshot holds nothing for today yet). The line underneath says which day the count stops at. For a past month it equals the total.')],
        [/^remaining selling days$/i, B('Remaining Selling Days', 'Working days left after today in the month.')],
        [/^% year passed$/i, B('% Year Passed', 'Selling days passed divided by total selling days of the year shown.')],
        [/^% month passed$/i, B('% Month Passed', 'Selling days passed divided by total selling days.')],
        [/^universe size$/i, B('Universe size', 'How many customer-and-item pairs are in scope for the chosen view and filters.')],
        [/^buyers$/i, B('Buyers', 'Pairs where the customer did buy the item in the period.')],
        [/^non-buyers$/i, B('Non-buyers', 'Pairs where the customer did not buy the item in the period. Prospects for a follow-up.')],
        [/^sales captured$/i, B('Sales captured', 'Sales in the period from the buyers in scope.')],
        [/^sales amount$/i, B('Sales Amount', 'Sales on the lines in the report, net of invoice discount, before GST.')],
        [/^sales quantity$/i, B('Sales Quantity', 'Units on the lines in the report.')],
        [/^gross profit$/i, B('Gross Profit', 'Sales less item cost on the lines in the report.')],
        [/^gross profit margin$/i, B('Gross Profit Margin', 'Gross Profit divided by Sales.')],
        [/^total quote value$/i, B('Total Quote Value', 'Value of every quote in the period, open and closed.')],
        [/^open quote value$/i, B('Open Quote Value', 'Value of quotes still open.')],
        [/^no\. of quotes$/i, B('No. of Quotes', 'How many quotes were created in the period.')],
        [/^quote quantity$/i, B('Quote Quantity', 'Units across all quote lines.')],
        [/^avg quote value$/i, B('Avg Quote Value', 'Total quote value divided by the number of quotes.')],
        [/^won$/i, B('Won', 'Quotes or orders that turned into a sale.')],
        [/^lost$/i, (tab) => tab === 'retention' || tab === 'retentionHistory' ? B('Lost', 'Customers who have not bought for more than 180 days.') : B('Lost', 'Quotes or orders marked lost.')],
        [/^archived \(historic\)$/i, B('Archived (historic)', 'Quotes that have been archived in Wiise, kept for history.')],
        [/^open \(in progress\)$/i, B('Open (in progress)', 'Quotes still being worked on.')],
        [/^win rate$/i, B('Win rate', 'Won divided by all quotes or orders in view, whatever their status.')],
        [/^total blanket order value$/i, B('Total Blanket Order Value', 'Value of every blanket order in the period.')],
        [/^no\. of blanket orders$/i, B('No. of Blanket Orders', 'How many blanket orders were created in the period.')],
        [/^order quantity$/i, B('Order Quantity', 'Units across all blanket order lines.')],
        [/^avg order value$/i, B('Avg Order Value', 'Total value divided by the number of orders.')],
        [/^follow-up$/i, B('Follow-up', 'Blanket orders marked for follow-up.')],
        [/^uncategorised$/i, B('Uncategorised', 'Blanket orders with no status set.')],
        [/^return rate \(amount\)$/i, B('Return Rate (Amount)', 'Credit memo value divided by sales in the period.')],
        [/^total credit \(amount\)$/i, B('Total Credit (Amount)', 'Value of posted credit memos in the period, shown as a negative.')],
        [/^total credit \(qty\)$/i, B('Total Credit (Qty)', 'Units returned on credit memos.')],
        [/^credit adj profit$/i, B('Credit Adj Profit', 'The GP lost through credits: credit value less the cost that came back into stock.')],
        [/^total unique customers$/i, B('Total unique customers', 'Distinct customers invoiced in the period.')],
        [/^one-time customers$/i, B('One-time customers', 'Customers invoiced in only one month of the period.')],
        [/^repeat customers$/i, B('Repeat customers', 'Customers invoiced in more than one month of the period.')],
        [/^total$/i, (tab) => tab === 'retentionHistory' ? B('Total', 'All customers with at least one invoice in the loaded data.') : null],
        [/^active$/i, B('Active', 'Customers buying regularly, with no long gap.')],
        [/^new \(last 90 days\)$/i, B('New (last 90 days)', 'Customers whose first ever purchase was in the last 90 days.')],
        [/^returning$/i, B('Returning', 'Customers who came back after a gap of more than 180 days.')],
        [/^sales$/i, (tab) => tab === 'branchTarget' ? B('Sales', 'Sales in the loaded period across the branches shown, net of invoice discount, before GST.') : null],
        [/^income$/i, B('Income', 'Every ledger entry in the period on accounts Wiise classes as Income, netted credits less debits. Straight from the ledger, no sales-tool adjustments.')],
        [/^cost of goods sold$/i, B('Cost of Goods Sold', 'Ledger entries on accounts Wiise classes as Cost of Goods Sold, netted debits less credits. Raw ledger COGS, including purchase and accrual postings, not just item cost.')],
        [/^gross margin$/i, B('Gross Margin', 'Gross Profit divided by Income.')],
        [/^expenses$/i, B('Expenses', 'Ledger entries on accounts Wiise classes as Expense: wages, rent, vehicles, bank fees and so on. Accounts with no category are listed as Unclassified instead.')],
        [/^net profit$/i, B('Net Profit', 'Gross Profit less Expenses. Balance-sheet accounts never enter this figure.')],
    ];

    // ---- Column headers, matched on the header text (sort arrows stripped) ----
    const COLS = [
        [/^fiscal year$/i, B('Fiscal Year', 'July to June. FY 2027 runs from July 2026 to June 2027.')],
        [/^month$/i, B('Month', 'The posting month of the invoices in the row.')],
        [/^branch$/i, B('Branch', 'The Wiise location code on the invoice line, with the branch name: 10 Keilor, 20 Shepparton, 30 Dandenong. “(no location)” is lines with no branch, such as freight and charges.')],
        [/^salesperson$/i, B('Salesperson', 'The salesperson code on the invoice header, the person’s initials in Wiise.')],
        [/^sales \$$/i, B('Sales $', 'Invoice lines net of invoice discount, before GST.')],
        [/^gp \$$/i, B('GP $', 'Sales less the item cost from the Wiise value entries.')],
        [/^gp %$/i, B('GP %', 'GP $ divided by Sales $.')],
        [/^qty$/i, B('Qty', 'Units on the invoice lines.')],
        [/^invoices$/i, B('Invoices', 'Number of posted invoices.')],
        [/^customers$/i, B('Customers', 'Number of distinct customers.')],
        [/^customer no$/i, B('Customer No', 'The Wiise customer number. Click the row to open the customer.')],
        [/^name$/i, B('Name', 'The customer or account name.')],
        [/^last invoice$/i, B('Last invoice', 'Posting date of the most recent invoice in the loaded data.')],
        [/^item no$/i, B('Item No', 'The Wiise item number. Click the row to see who bought it.')],
        [/^description$/i, B('Description', 'The item or account description from Wiise.')],
        [/^category$/i, B('Category', 'The item category from the Wiise item card.')],
        [/^item category$/i, B('Item Category', 'The item category from the Wiise item card.')],
        [/^lines$/i, B('Lines', 'How many invoice lines carried this item.')],
        [/^sales \(lcy\)$/i, B('Sales (LCY)', 'Sales in local currency, net of invoice discount, before GST.')],
        [/^adj cost$/i, B('Adj Cost', 'Item cost from the value entries, with the cost of returned stock taken back out.')],
        [/^cost non-inv$/i, B('Cost Non-Inv', 'Cost not tied to stock: item charges, freight and similar postings.')],
        [/^adj profit$/i, B('Adj Profit', 'Sales less Adj Cost and Cost Non-Inv.')],
        [/^margin %$/i, B('Margin %', 'Adj Profit divided by Sales.')],
        [/^% of gt$/i, B('% of GT', 'Share of the grand total at the top of the tree.')],
        [/^customer$/i, B('Customer', 'The customer on the document.')],
        [/^invoice no$/i, B('Invoice No', 'The posted invoice number. The arrow opens it in Wiise.')],
        [/^unit sell$/i, B('Unit Sell', 'Sell price per unit on the line, after line discount.')],
        [/^unit cost$/i, B('Unit Cost', 'Cost per unit on the line.')],
        [/^fy$/i, B('FY', 'Fiscal year, July to June.')],
        [/^quotes$/i, B('Quotes', 'Number of quotes.')],
        [/^status$/i, (tab) => /Rate$/.test(tab || '') ? B('Status', 'ON TRACK when today’s actual run rate is at or above the target run rate; BEHIND when it is under. For a finished month: TARGET MET or TARGET MISSED. No Plan means there is no target for this row.') : B('Status', 'The document status in Wiise.')],
        [/^assigned user$/i, B('Assigned User', 'The Wiise user the quote or order is assigned to.')],
        [/^campaign$/i, B('Campaign', 'The campaign code on the quote or order.')],
        [/^orders$/i, B('Orders', 'Number of blanket orders.')],
        [/^value \(lcy\)$/i, B('Value (LCY)', 'Order value in local currency.')],
        [/^order date$/i, B('Order date', 'The order date on the blanket order.')],
        [/^cr no$/i, B('CR No', 'The posted credit memo number. The arrow opens it in Wiise.')],
        [/^posting date$/i, B('Posting Date', 'The date the document was posted in Wiise.')],
        [/^credit amount$/i, B('Credit Amount', 'Value credited to the customer, shown as a negative.')],
        [/^gp impact$/i, B('GP Impact', 'GP lost through the credit: credit value less the cost that came back into stock.')],
        [/^date$/i, B('Date', 'Calendar day.')],
        [/^sales$/i, (tab) => tab === 'mat' ? B('Sales', 'Sales posted in that month.') : B('Sales', 'Sales for the row, net of invoice discount, before GST.')],
        [/^mtd sales$/i, B('MTD Sales', 'Sales added up from the 1st of the month to this day.')],
        [/^mtd gp$/i, B('MTD GP', 'Gross profit added up from the 1st of the month to this day.')],
        [/^mat$/i, B('MAT', 'Moving annual total: the 12 months ending this month, added up.')],
        [/^py-mat$/i, B('PY-MAT', 'The same 12-month total one year earlier.')],
        [/^growth \$$/i, B('Growth $', 'This figure less the comparison figure.')],
        [/^growth %$/i, B('Growth %', 'Growth $ divided by the comparison figure.')],
        [/^prior month$/i, B('Prior Month', 'Sales in the month before.')],
        [/^period$/i, B('Period', 'The week, by its first day.')],
        [/^(mon|tue|wed|thu|fri|sat|sun)$/i, B('Weekday', 'Sales posted on that day of the week.')],
        [/^total$/i, (tab) => tab === 'dailySales' ? B('Total', 'Sales for the whole week.') : B('Total', 'The column total.')],
        [/^customer posting group$/i, B('Customer Posting Group', 'The posting group on the customer card in Wiise.')],
        [/^% of total$/i, B('% of total', 'Share of the total for the table.')],
        [/^total customers$/i, B('Total Customers', 'Distinct customers invoiced in the month.')],
        [/^first-in-period$/i, B('First-in-period', 'Customers whose first invoice in the loaded period was in this month.')],
        [/^returning$/i, B('Returning', 'Customers invoiced in this month who had already bought earlier in the period.')],
        [/^actual$/i, B('Actual', 'Sales posted in the month.')],
        [/^forecast$/i, B('Forecast', 'Sales projected for the month by the chosen method.')],
        [/^hierarchy$/i, B('Hierarchy', 'The tree: each level splits the one above it. Click a row to expand or collapse it.')],
        [/^first purchase$/i, B('First purchase', 'The customer’s first invoice date in the loaded data.')],
        [/^last purchase$/i, B('Last purchase', 'The customer’s most recent invoice date.')],
        [/^days since$/i, B('Days since', 'Days from the last purchase to today.')],
        [/^max gap \(days\)$/i, B('Max gap (days)', 'The longest stretch between two purchases.')],
        [/^why$/i, B('Why', 'The rule that gave the customer its status.')],
        [/^sales \$ target$/i, B('Sales $ Target', 'The budget target for this branch and month, read from the Branch Targets sheet.')],
        [/^sales vs target$/i, B('Sales vs Target', 'Sales $ less the target: plus when ahead, minus when behind.')],
        [/^% achieved$/i, B('% Achieved', 'Actual divided by target. Red under 50%, orange 50 to 99%, green at 100% and over.')],
        [/^sales for period py$/i, B('Sales For Period PY', 'Sales in the same period one year earlier, as far as the loaded data goes back.')],
        [/^sales for period$/i, B('Sales For Period', 'Sales posted so far in the year shown.')],
        [/^sales for month py$/i, B('Sales For Month PY', 'Sales in the same month one year earlier, if that month is in the loaded data.')],
        [/^gm \$ for month py$/i, B('GM $ For Month PY', 'Gross margin in the same month one year earlier, if that month is in the loaded data.')],
        [/^sales target$/i, B('Sales Target', 'The budget target for the month, read from the targets file.')],
        [/^gm \$ target$/i, B('GM $ Target', 'The gross margin target for the month.')],
        [/^sales for month$/i, B('Sales For Month', 'Sales posted so far in the chosen month.')],
        [/^gm \$ for month$/i, B('GM $ For Month', 'Gross margin dollars posted so far in the chosen month: sales less item cost.')],
        [/^target run rate$/i, B('Target Run Rate', 'Target divided by the total selling days in the month: what is needed per working day.')],
        [/^actual run rate$/i, B('Actual Run Rate', 'Actual so far divided by the selling days passed: what has been done per working day.')],
        [/^balance$/i, B('Balance', 'Actual less target: plus when ahead of target, minus when behind.')],
        [/^required daily$/i, B('Required Daily', 'What is still needed per remaining selling day to reach the target. n/a once the month is over.')],
        [/^account$/i, B('Account', 'The G/L account number. The arrow opens its entries in Wiise.')],
        [/^entries$/i, B('Entries', 'Number of ledger entries on the account in the period.')],
        [/^debit$/i, B('Debit', 'Total debits posted to the account in the period.')],
        [/^credit$/i, B('Credit', 'Total credits posted to the account in the period.')],
        [/^net$/i, B('Net', 'Debits less credits, or the reverse for income accounts, so that income reads positive.')],
        [/^% of income$/i, B('% of income', 'The account’s net as a share of total income.')],
        [/^income$/i, B('Income', 'Income accounts for the month, netted the P&L way.')],
        [/^cogs$/i, B('COGS', 'Cost of goods sold accounts for the month.')],
        [/^gross profit$/i, B('Gross Profit', 'Income less COGS.')],
        [/^gm %$/i, B('GM %', 'Gross Profit divided by Income.')],
        [/^expenses$/i, B('Expenses', 'Expense accounts for the month.')],
        [/^net profit$/i, B('Net Profit', 'Gross Profit less Expenses.')],
        [/^unclassified$/i, B('Unclassified', 'Entries on accounts that have no category in Wiise. They are not in any P&L line until the account is categorised.')],
        [/^ledger check$/i, B('Ledger check', 'Debits should equal credits across every account including balance sheet. Shows the difference if they do not.')],
        [/^wiise category$/i, B('Wiise category', 'The Account Category on the Wiise chart of accounts.')],
        [/^treated as$/i, B('Treated as', 'Where the tool places the account: Income, COGS, Expense, Balance sheet or Unclassified.')],
        [/^net \(p&l sign\)$/i, B('Net (P&L sign)', 'The account’s movement in the period with the sign the P&L uses.')],
        [/^balance now$/i, B('Balance now', 'The account’s current balance in Wiise today, regardless of the period.')],
        [/\/ document|\/ item|\/ customer|\/ doc/i, B('Drill-down', 'A tree: click a row to expand it to the next level. Each row shows its share of the grand total.')],
    ];

    // ---- Chart cards and panel headings, matched on the heading text ----
    const HEADS = [
        [/^revenue over time$/i, B('Revenue over time', 'Sales by day, week or month across the period. Split by branch or salesperson to see who drove it. Click a point to filter the tab to that period.')],
        [/^top 10 customers$/i, B('Top 10 customers', 'The ten customers with the most sales in the period. Click a bar to open the customer; Show more lists them all.')],
        [/^top 10 items$/i, B('Top 10 items', 'The ten items with the most sales in the period. Click a bar to see who bought it.')],
        [/^sales by branch$/i, B('Sales by branch', 'Sales split by the Wiise location on each invoice line. Click a bar to filter by that branch.')],
        [/^sales by salesperson$/i, B('Sales by salesperson', 'Sales split by the salesperson code on each invoice. Click a bar to filter by that person.')],
        [/^invoice status$/i, B('Invoice status', 'Posted invoices by their status in Wiise, as a count or as dollars.')],
        [/^posting pattern by day of week$/i, B('Posting pattern by day of week', 'How much is invoiced on each weekday across the period.')],
        [/^all customers$/i, B('All customers', 'Every customer invoiced in the period with their sales and GP. Click a row to open the customer.')],
        [/^sales by month$/i, B('Sales by month', 'Monthly sales, stacked by branch or salesperson. Click a segment to filter.')],
        [/^top branches by sales$/i, B('Top branches by sales', 'Branches ranked by sales. Click a bar to filter.')],
        [/^top salespeople by sales$/i, B('Top salespeople by sales', 'Salespeople ranked by sales. Click a bar to filter.')],
        [/^gp \$ vs gp % by/i, B('GP $ vs GP %', 'Gross profit dollars as bars and the margin percent as a line, side by side.')],
        [/^invoices · qty · customers/i, B('Volume', 'Number of invoices, units sold and distinct customers, side by side.')],
        [/fiscal year × month$/i, B('Fiscal year by month', 'One row per branch or salesperson per month, with sales, GP, quantity and volume.')],
        [/^drill-down/i, B('Drill-down tree', 'Click a row to expand it to the next level, down to the item line. Each row shows sales, adjusted cost and profit and its share of the grand total.')],
        [/^top 20 items by sales$/i, B('Top 20 items by sales', 'The twenty items with the most sales. Click a bar to filter the table to that item.')],
        [/^sales by item category$/i, B('Sales by item category', 'Sales split by the item category on the item card. Click a slice to filter.')],
        [/^item pareto/i, B('Item Pareto', 'Items ranked by sales with the cumulative share as a line: how many items make up 80% of sales.')],
        [/^items$/i, B('Items', 'Every item sold in the period. Search, sort, and click a row to see who bought it.')],
        [/^buyer coverage by salesperson$/i, B('Buyer coverage by salesperson', 'For each salesperson, how many of their customers in the universe bought and how many did not.')],
        [/^monthly sales captured$/i, B('Monthly sales captured', 'Sales from the buyers in scope, month by month.')],
        [/^top items in scope$/i, B('Top items in scope', 'The items with the most sales within the current universe.')],
        [/^top customers in scope$/i, B('Top customers in scope', 'The customers with the most sales within the current universe.')],
        [/^eom report/i, B('EOM Report', 'Every invoice line in the period with sell, cost and GP. The GP flags highlight lines under 20% or over 90% margin for checking.')],
        [/^quote status$/i, B('Quote status', 'Quotes by status, as a count or as dollars.')],
        [/^quoting trend$/i, B('Quoting trend', 'Quotes created over time, by count or value.')],
        [/^top 10 customers quoted$/i, B('Top 10 customers quoted', 'Customers with the most quote value.')],
        [/^top 10 items quoted$/i, B('Top 10 items quoted', 'Items with the most quote value.')],
        [/^order status$/i, B('Order status', 'Blanket orders by status.')],
        [/^blanket order trend$/i, B('Blanket order trend', 'Blanket orders created over time, by count or value.')],
        [/^top 10 customers \(blanket orders\)$/i, B('Top 10 customers', 'Customers with the most blanket order value.')],
        [/^top 10 items \(blanket orders\)$/i, B('Top 10 items', 'Items with the most blanket order value.')],
        [/^by salesperson$/i, B('By salesperson', 'Split by the salesperson code on the document.')],
        [/^by item category$/i, B('By item category', 'Split by the item category of the lines.')],
        [/^by assigned user$/i, B('By assigned user', 'Split by the Wiise user the document is assigned to.')],
        [/^by campaign$/i, B('By campaign', 'Split by the campaign code on the document.')],
        [/by customer · click/i, B('By customer', 'One row per customer. Click the arrow to expand to the documents and then the lines.')],
        [/^return rate \(amount\) by customer$/i, B('Return rate by customer', 'The customers with the most credit value, with their return rate against sales. Click a bar to open the customer.')],
        [/^total credit \(amount\) by item$/i, B('Credit by item', 'The items with the most credit value. Click a bar to filter.')],
        [/^credit memo detail$/i, B('Credit memo detail', 'Every posted credit memo in the period.')],
        [/^month-to-date sales performance/i, B('Month-to-date', 'Sales building up day by day from the 1st of this month.')],
        [/^mtd details/i, B('MTD details', 'One row per day of the month with the day’s sales and the running totals.')],
        [/^monthly comparison: mat/i, B('MAT vs prior year', 'The rolling 12-month total each month against the same total a year earlier.')],
        [/^moving annual total details$/i, B('MAT details', 'The rolling totals month by month with the growth.')],
        [/^monthly sales — current vs prior month$/i, B('Month vs prior month', 'Each month’s sales beside the month before.')],
        [/^period-over-period growth details$/i, B('Growth details', 'Month-on-month growth in dollars and percent, with the GP for the month.')],
        [/^daily sales by date$/i, B('Daily sales', 'One row per week, one column per weekday.')],
        [/^sales by customer city$/i, B('Sales by customer city', 'Sales split by the city on the customer card.')],
        [/^sales by customer posting group$/i, B('Sales by customer posting group', 'Sales split by the posting group on the customer card.')],
        [/^first-appearance vs returning/i, B('New vs returning', 'Each month: customers buying for the first time in the period against those who had bought before.')],
        [/^monthly retention detail/i, B('Monthly retention detail', 'The same figures as a table. Click a row to see the customers.')],
        [/^actual \+ forecast/i, B('Actual and forecast', 'Monthly sales to date, then the projection. Actual months solid, forecast months dashed.')],
        [/^forecast detail$/i, B('Forecast detail', 'The month-by-month figures behind the chart.')],
        [/^decomposition tree$/i, B('Decomposition tree', 'The total split through the chosen levels. Click a row to expand or collapse it.')],
        [/^customer retention detail/i, B('Customer retention detail', 'One row per customer with purchase dates, gaps and status. Click a row to open the customer.')],
        [/sales vs targets$/i, B('Sales vs targets', 'Every loaded month by branch against the budget target. Fiscal Year and Month headers flip the month order; the other headers sort the branches within each month.')],
        [/^sales run rate · by/i, B('Sales run rate', 'For the chosen month: target, actual so far, both as a per-day rate, the gap, what is still needed per day, and the percent achieved. Click a header to sort.')],
        [/^margin run rate · by/i, B('Margin run rate', 'For the chosen month: gross margin target, actual so far, both as a per-day rate, the gap, what is still needed per day, and the percent achieved.')],
        [/^comparisons ·/i, B('Comparisons', 'Charts of actual against budget. Pick a view in the dropdown: this month by person or branch, percent achieved, ahead or behind, monthly targets across the year, one person or branch across the year, year-to-date cumulative, or share of total.')],
        [/^ledger$/i, B('Ledger', 'What is loaded from the general ledger and the controls: Wiise categories or the mapping table, opening balances, all months.')],
        [/^month by month$/i, B('Month by month', 'Income, COGS, gross profit, expenses and net profit for each month in the period.')],
        [/^breakdown by account$/i, B('Breakdown by account', 'The chosen section of the statement drawn account by account.')],
        [/^profit & loss statement$/i, B('Profit & Loss statement', 'Income less COGS gives gross profit; less expenses gives net profit. Click a category to open its accounts, and an account to see its entries.')],
        [/^monthly summary$/i, B('Monthly summary', 'The statement totals for each month. Click a month to set the period to it.')],
        [/^account map/i, B('Account map', 'Every G/L account with its Wiise category, where the tool places it, and its balance now.')],
        [/^sales flow/i, B('Sales flow', 'Sales flowing from each salesperson into the item categories they sold. Thicker bands are more sales.')],
        [/^sales hierarchy/i, B('Sales hierarchy', 'Rings from the centre out: branch, salesperson, category. Larger arcs are more sales.')],
        [/^salesperson performance radar$/i, B('Salesperson radar', 'Each salesperson on several measures at once: sales, GP, margin, customers, invoices, average sale.')],
        [/^sales pipeline funnel$/i, B('Pipeline funnel', 'From quotes through orders to invoices, showing where value drops off.')],
        [/^monthly revenue ridges/i, B('Revenue ridges', 'One ridge per category: monthly sales stacked so seasonality is easy to see.')],
        [/^sales treemap/i, B('Treemap', 'Categories as blocks sized by sales, split into their items.')],
        [/^customer concentration$/i, B('Customer concentration', 'Sales ranked by customer with the cumulative share: how much depends on the top few.')],
        [/^item bubble matrix$/i, B('Item bubble matrix', 'Each item as a bubble: quantity across, GP% up, size for sales.')],
        [/^period-over-period waterfall$/i, B('Waterfall', 'How sales moved from one period to the next, customer by customer or category by category.')],
        [/^top customers · slope chart$/i, B('Slope chart', 'Top customers in the earlier period against the later one: lines going up grew, down shrank.')],
        [/^seasonality polar chart$/i, B('Seasonality', 'Sales by calendar month around the clock face.')],
        [/^invoice value distribution$/i, B('Invoice value distribution', 'How many invoices fall into each value band.')],
        [/^rfm customer segmentation$/i, B('RFM segmentation', 'Customers scored on Recency, Frequency and Monetary value, then grouped into segments such as champions and at-risk.')],
        [/^profit density heatmap/i, B('Profit density heatmap', 'Customers across, categories down, colour for GP.')],
        [/^customer lifecycle stacked area$/i, B('Customer lifecycle', 'Each month’s sales split into new, returning and lapsed-then-returned customers.')],
        [/^geographic sales/i, B('Geographic sales', 'Sales by state from the customer address.')],
        [/^top customers · sparkline grid$/i, B('Sparkline grid', 'A small monthly trend line for each top customer.')],
        [/^daily sales calendar heatmap$/i, B('Calendar heatmap', 'Every day of the period coloured by its sales.')],
        [/^customer cohort retention$/i, B('Cohort retention', 'Customers grouped by their first month, and how many of each group kept buying in the months after.')],
        [/^sales over time$/i, B('Sales over time', 'This customer’s or item’s sales by day, week or month.')],
    ];

    // ---- Buttons, matched on text or id ----
    const BTNS = [
        [/^load sales$/i, IDS.loadBtn],
        [/^fast lookup/i, IDS.loadLookupBtn],
        [/^theme$/i, IDS.themeBtn],
        [/^sign out$/i, IDS.signOutBtn],
        [/^day$/i, B('Day', 'Group the chart by day.')],
        [/^week$/i, B('Week', 'Group the chart by week.')],
        [/^month$/i, B('Month', 'Group the chart by month.')],
        [/^gross$/i, B('Gross', 'Sales as invoiced, before credit memos.')],
        [/^adj$/i, B('Adj', 'Adjusted: sales less posted credit memos (returns).')],
        [/^show more…$/i, B('Show more', 'Opens the full list behind the chart, searchable and sortable.')],
        [/^hide$/i, B('Hide', 'Closes the list.')],
        [/^count$/i, B('Count', 'Show the number of documents.')],
        [/^\$ amount$/i, B('$ Amount', 'Show the dollar value.')],
        [/^close$/i, B('Close', 'Closes this view and goes back.')],
        [/^load ledger$/i, B('Load ledger', 'Reads the general ledger entries for the toolbar period from Wiise. Needs G/L read rights on your Wiise login.')],
        [/^gp < 20%$/i, B('GP < 20%', 'Show only lines with a gross margin under 20%: possible pricing or cost errors.')],
        [/^gp > 90%$/i, B('GP > 90%', 'Show only lines with a gross margin over 90%: possible missing cost.')],
        [/^export to excel$/i, B('Export to Excel', 'Downloads the table as an Excel file.')],
        [/^export csv$/i, B('Export CSV', 'Downloads the table as a CSV file.')],
        [/^update forecast$/i, B('Update forecast', 'Recalculates the projection with the chosen method and horizon.')],
        [/^build tree$/i, B('Build tree', 'Builds the decomposition tree with the levels chosen above.')],
        [/^wiise$/i, B('Wiise categories', 'Lay the statement out by the Account Category on the Wiise chart of accounts.')],
        [/^mapping$/i, B('Mapping table', 'Lay the statement out by the finance mapping table: revenue, COGS, direct labour, operating expense buckets, other income, non-operating.')],
        [/^← back$/i, B('Back', 'Returns to the period you had before clicking a month.')],
        [/^↻$/i, B('Reload targets', 'Reads the Sales Budgets-Targets folder on SharePoint again and rebuilds the targets.')],
        [/^apply$/i, B('Apply', 'Uses the ticked files and redraws the tab.')],
        [/^reset$/i, B('Reset', 'Clears the filters.')],
    ];

    const BADGES = [
        [/^on track$/i, B('ON TRACK', 'Today’s actual run rate is at or above the target run rate.')],
        [/^behind/i, B('BEHIND', 'The actual run rate is under the target run rate. Required Daily shows what is needed per remaining day to catch up.')],
        [/^target met$/i, B('TARGET MET', 'The month is over and the actual reached the target.')],
        [/^target missed$/i, B('TARGET MISSED', 'The month is over and the actual fell short of the target.')],
        [/^no plan$/i, B('No Plan', 'There is no target for this row in the targets file.')],
        [/^not started$/i, B('Not started', 'The chosen month is in the future.')],
        [/^paid$/i, B('Paid', 'The invoice has been paid.')],
        [/^open$/i, B('Open', 'The invoice is posted and unpaid.')],
        [/^draft$/i, B('Draft', 'Not posted yet.')],
        [/^wip$/i, B('WIP', 'Work in progress: this tab is not built yet.')],
    ];

    // ---- Newer tabs (Faik, 2026-12-10): Trade A/C 2420, Overdue Accounts, Order Inbox, AI Bot ----
    // Each entry only answers on its own tab(s), and they are put at the front of the lists so a general entry
    // further down (for example "Customer") does not answer first.
    const on = (tabs, title, body, note) => { const h = B(title, body, note); return tab => tabs.indexOf(tab) >= 0 ? h : null; };
    const TA = ['tradeAc'], OA = ['overdueAc'], OI = ['orderInbox'], AB = ['aiBot'], KEYED = ['tradeAc', 'overdueAc', 'orderInbox', 'aiBot'];
    Object.assign(IDS, {
        taReload: B('Reload from Wiise', 'Reads account 2420 again from Wiise with your own sign-in. Nothing is changed in Wiise.'),
        taAiTo: B('Email it to', 'Who gets the summary email. It starts with your own address; change it or add others, separated by a comma. It is sent from your own Outlook.'),
        taAiKey: B('Claude API key', 'The key the AI summary runs on. It is kept only in this browser on this computer: not in the tool, not in SharePoint.'),
        taSide: B('Side of the account', 'Show only what is owed to us (invoices, refunds), or only the money and credits sitting on the account (payments, credit notes).'),
        taBranch: B('Branch', 'Show only the open entries of one branch.'),
        taUser: B('Posted by', 'Show only the entries one person posted in Wiise.'),
        taSearch: B('Search', 'Type part of a document number, reference, order, quote or description.'),
        taReasons: B('Why the balance is not $0', 'One card per reason, with how many open entries it covers and their total. Click a card to show only those entries; click it again to clear.'),
        taHType: B('Document type', 'Show only invoices, payments, credit notes or refunds in the full history.'),
        taHState: B('Open or settled', 'Show only entries still open, or only settled ones.'),
        taHSearch: B('Search the history', 'Type part of a document number, reference, order, description or person.'),
        oaReload: B('Reload from Wiise', 'Reads the open customer ledger entries, the customer cards and the account manager list again from Wiise. Nothing is changed in Wiise.'),
        oaKind: B('Which email', '40 days: the warning that the account goes on hold in 5 days. 45 days: the notice that the account is on hold as of today.'),
        oaScope: B('Which accounts', 'Everyone at that stage: every account that has reached that day and not yet moved on, which is what a first or catch-up email would cover. Reaching it today only: just the accounts whose day 40 (or day 45) is today, which is what the daily email will send once it runs by itself.'),
        oaTo: B('Email the draft to', 'Who gets a copy of the draft. It starts with your own address. From this tab the account managers are not emailed; the robot emails them at 1:00 PM.'),
        oaAiKey: B('Claude API key', 'Only needed for the optional AI notes at the top of the email. Kept only in this browser on this computer.'),
        oaStage: B('Stage', 'Show only accounts at one stage: before day 40, day 40 (warning), day 45 (on hold), left out, or credit only.'),
        oaSp: B('Account manager', 'Show only the accounts of one account manager. The account manager is the Salesperson Code on the customer card.'),
        oaSearch: B('Search', 'Type part of an account number, customer name, salesperson code or invoice number.'),
    });
    KPIS.unshift(
        [/^balance now$/i, on(TA, 'Balance Now', 'What the account owes in total right now: every open entry added up. This account should always be $0.00.')],
        [/^owing on open invoices$/i, on(TA, 'Owing On Open Invoices', 'The amount still open on invoices and refunds. The small print shows how much of it is past its due date.')],
        [/^money in, not applied$/i, on(TA, 'Money In, Not Applied', 'Payments and credit notes sitting on the account that have not been applied to an invoice. Applying them is what brings the balance down.')],
        [/^no payment found$/i, on(TA, 'No Payment Found', 'Invoices more than 2 days old with nothing on the account that looks like their payment. These are the ones to chase.')],
        [/^oldest open item$/i, on(TA, 'Oldest Open Item', 'How long the oldest open entry has been on the account, and which entry it is.')],
        [/^overdue accounts$/i, on(OA, 'Overdue Accounts', 'Every customer whose overdue balance is not $0, and the total. Overdue means past the due date on the ledger entry. Accounts that are left out (2420, 2302, closed and inactive) are counted in the small print.')],
        [/^before day 40$/i, on(OA, 'Before Day 40', 'Past the due date but not yet 10 days past it. Nothing is sent for these. Click to show only them.')],
        [/^day 40: warning$/i, on(OA, 'Day 40: Warning', 'Day 40 is the due date of the oldest unpaid invoice plus 10 days. The account manager is told the account goes on hold in 5 days. Click to show only these.')],
        [/^day 45: on hold$/i, on(OA, 'Day 45: On Hold', 'Day 45 is 5 days after day 40. The account is due to be on hold. The small print counts those whose Blocked setting in Wiise is not All yet. Click to show only these.')],
        [/^no account manager email$/i, on(OA, 'No Account Manager Email', 'Accounts with no Salesperson Code on the customer card, or a code that is not a person (for example NO AM). Nobody would be emailed for these; they are flagged in the email.')]
    );
    COLS.unshift(
        [/^document$/i, on(TA, 'Document', 'The ledger entry: INV invoice, PAY payment, CR credit note, REF refund, with its Wiise number. The arrow opens it in Wiise. Click the row for its order, shipments, invoice and what it was settled with.')],
        [/^posted$/i, on(TA, 'Posted', 'The posting date of the entry in Wiise.')],
        [/^days$/i, on(TA, 'Days', 'Days since the entry was posted.')],
        [/^reference$/i, on(TA, 'Reference', 'The external document number, or for a payment the description typed on it. This is where an order, quote or invoice number is looked for.')],
        [/^order$/i, on(TA, 'Order', 'The sales order (or quote) behind the entry, when one is known.')],
        [/^raised by$/i, on(TA, 'Raised by', 'Who raised the sales order: the first line of the order in the Wiise change log. Blank for orders raised before the log was switched on.')],
        [/^posted by$/i, on(TA, 'Posted by', 'The Wiise user who posted the entry.')],
        [/^amount$/i, on(TA, 'Amount', 'The full amount of the entry. Payments and credits are negative.')],
        [/^still open$/i, on(TA, 'Still open', 'What is left on the entry after anything applied to it. Adding this column up gives the balance.')],
        [/^likely reason$/i, on(TA, 'Likely reason', 'Why the entry is still open, worked out from what else is on the account: a payment that names it, the same amount, a part payment, and so on.')],
        [/^description$/i, on(TA, 'Description', 'The description on the ledger entry.')],
        [/^settled$/i, on(TA, 'Settled', 'The day the entry was closed in Wiise.')],
        [/^settled with$/i, on(TA, 'Settled with', 'The entries this one was applied to, read from the applied entries in Wiise.')],
        [/^account$/i, on(OA, 'Account', 'The customer number. The arrow opens the customer card in Wiise. Click the row for its ledger entries.')],
        [/^customer$/i, on(OA, 'Customer', 'The customer name on the card.')],
        [/^account manager$/i, on(OA, 'Account manager', 'The Salesperson Code on the customer card, with the name behind it. "none" means the card has no code.')],
        [/^blocked now$/i, on(OA, 'Blocked now', 'The Blocked setting on the customer card right now: no, Ship, Invoice or All. All means the account is on hold.')],
        [/^oldest overdue invoice$/i, on(OA, 'Oldest overdue invoice', 'The unpaid entry with the earliest due date. Day 40 and day 45 are counted from it.')],
        [/^due date$/i, on(OA, 'Due date', 'The due date of the oldest overdue invoice, from the ledger entry.')],
        [/^days past due$/i, on(OA, 'Days past due', 'Days from that due date to today.')],
        [/^day 40$/i, on(OA, 'Day 40', 'The due date plus 10 days. If that is a weekend or a Victorian public holiday, the next working day. The warning email is for this day.')],
        [/^day 45$/i, on(OA, 'Day 45', 'Day 40 plus 5 days, moved to the next working day the same way. The account goes on hold on this day.')],
        [/^overdue balance$/i, on(OA, 'Overdue balance', 'Everything open on the account that is past its due date, payments and credits included. It matches Overdue Balance on the customer card.')],
        [/^total balance$/i, on(OA, 'Total balance', 'Everything open on the account, due or not.')],
        [/^stage$/i, on(OA, 'Stage', 'Where the account is: before day 40, day 40 (warning), day 45 (on hold), left out (never put on hold), or credit only.')]
    );
    HEADS.unshift(
        [/^ai action summary$/i, on(TA, 'AI action summary', 'A to-do list for accounts written by AI from the figures on this page: which payments to apply to which invoices, which invoices to chase, what money is sitting on the account. It can be emailed with an Excel list attached. Since 11 Dec 2026 the robot also sends it to accounts receivable, with you copied in, every working morning, about 5 minutes after the Daily Snapshot email. Nothing is changed in Wiise.')],
        [/^open entries$/i, on(TA, 'Open entries', 'Every entry still open on the account, with the likely reason. Click a row to see its story.')],
        [/^full history$/i, on(TA, 'Full history', 'Every entry on the account since it started, open and settled, and what each was settled with.')],
        [/^email draft$/i, on(OA, 'Email draft', 'The email as it would be sent: one email to all account managers, each with their accounts and total, and one Excel file per account manager. Pick the 40-day or 45-day email and which accounts it covers. From this tab it goes only to the addresses you type.')],
        [/^overdue accounts$/i, on(OA, 'Overdue accounts', 'One line per account with an overdue balance. Click a line to see its overdue entries and what is open but not due yet.')],
        [/^draft sales order$/i, on(OI, 'Draft sales order', 'What the AI read from the email: the customer, the lines, quantities and prices, matched to Wiise. Check and correct it here before it is created in Wiise.')],
        [/^history$/i, on(['orderInbox', 'aiBot'], 'History', 'What has been read or ordered before on this tab, newest first.')],
        [/^the original$/i, on(OI, 'The original', 'The email and attachments as they arrived, to check the draft against.')],
        [/^customer rule books$/i, on(OI, 'Customer rule books', 'Standing rules for a customer (for example which item they mean by a name they always use). The AI follows them when it reads that customer\u2019s emails.')],
        [/^who is ordering\?$/i, on(AB, 'Who is ordering?', 'Pick the customer first. Prices, the quote and the order are all made for that customer.')]
    );
    BTNS.unshift(
        [/^write the (ai )?summary( again)?$|^write it again$|^writing/i, on(TA, 'Write the AI summary', 'Sends the open entries and the matches on this page to Claude, which writes the to-do list. It takes up to a minute and costs a few cents on your key.')],
        [/^email it to$|^sending/i, on(TA, 'Email it to', 'Sends the summary below from your own Outlook to the addresses in the box, with the Excel list attached.')],
        [/^download the excel list$/i, on(TA, 'Download the Excel list', 'The same Excel file the email carries: everything open, the pairs to apply, and the totals by reason.')],
        [/^(show|hide) the full history$/i, on(TA, 'Full history', 'Opens or closes the list of every entry on the account, settled ones included.')],
        [/^show more/i, on(TA, 'Show more', 'Shows the next 300 entries of the history.')],
        [/^save key$/i, on(KEYED, 'Save key', 'Keeps the Claude API key you pasted in this browser on this computer only.')],
        [/^change key$/i, on(KEYED, 'Change key', 'Replace the saved Claude API key with another one.')],
        [/^remove key$|^forget the saved key$/i, on(KEYED, 'Remove key', 'Deletes the Claude API key from this browser. The AI part stops working until a key is pasted again.')],
        [/^40 days: warning$/i, on(OA, '40 days: warning', 'Shows the warning email: these accounts go on hold in 5 days unless paid.')],
        [/^45 days: on hold$/i, on(OA, '45 days: on hold', 'Shows the on-hold email: these accounts are on hold as of today.')],
        [/^everyone at that stage$/i, on(OA, 'Everyone at that stage', 'Every account that has reached that day and not moved on. Use it for a first or catch-up email.')],
        [/^reaching it today only$/i, on(OA, 'Reaching it today only', 'Only the accounts whose day 40 (or day 45) is today. This is what the daily email will send once it runs by itself.')],
        [/^email the draft to$|^sending/i, on(OA, 'Email the draft to', 'Sends the draft below from your own Outlook to the addresses in the box, with the Excel files attached. The account managers are not emailed.')],
        [/^download the excel files$/i, on(OA, 'Download the Excel files', 'One Excel file per account manager, with a sheet for each of their accounts.')],
        [/^add ai notes$|^write the ai notes again$/i, on(OA, 'AI notes', 'Has Claude add three to five short points at the top of the email, written from the figures in the draft. Optional; it needs the key.')],
        [/^take the notes out$/i, on(OA, 'Take the notes out', 'Removes the AI notes from the draft.')],
        [/^choose files/i, on(OI, 'Choose files', 'Pick a customer email (or its attachments) from your computer instead of dragging it in.')],
        [/^read again$|^try again$|^ai reading/i, on(OI, 'Read again', 'Has the AI read the same email again from the start.')],
        [/^\+ add line$/i, on(OI, 'Add line', 'Adds an empty line to the draft order for you to fill in.')],
        [/^create sales order in wiise$/i, on(OI, 'Create sales order in Wiise', 'Creates the sales order in Wiise from the draft as it stands, after a last check. This is the one step that writes to Wiise.')],
        [/^customer rule books$|^start rule book$|^save rules$/i, on(OI, 'Customer rule books', 'Standing rules the AI follows for a customer\u2019s emails.')],
        [/^use the stock item instead$/i, on(OI, 'Use the stock item instead', 'Swaps the line to the matching stocked item.')],
        [/^use this cost and price$/i, on(OI, 'Use this cost and price', 'Takes the cost and price shown for this line.')],
        [/^set as default$/i, on(OI, 'Set as default', 'Remembers this choice for the customer, so the next email from them is read the same way.')],
        [/^email$/i, on(OI, 'Email', 'Emails the document for this order. In the trial it goes only to the test address.')],
        [/^export to excel$/i, on(['orderInbox', 'aiBot'], 'Export to Excel', 'Saves the history shown as an Excel file.')],
        [/^clear history$/i, on(OI, 'Clear history', 'Removes the history list on this tab after a confirmation. Orders already in Wiise are not touched.')],
        [/^open wiise sign-in$/i, on(OI, 'Open Wiise sign-in', 'Opens the Wiise sign-in for the local robot that prints and emails documents.')],
        [/^send$/i, on(AB, 'Send', 'Sends your message to the AI Bot.')],
        [/^continue to items$/i, on(AB, 'Continue to items', 'Moves on from the customer details to choosing items.')],
        [/change customer$/i, on(AB, 'Change customer', 'Goes back to pick a different customer.')],
        [/^add to (the quote|order)$/i, on(AB, 'Add to the quote', 'Adds this item to the live quote in Wiise for this customer.')],
        [/^more info$|^see it$/i, on(AB, 'More info', 'Shows more about this item.')],
        [/^delivery$|^pick up$/i, on(AB, 'Delivery or pick up', 'How the customer wants to get the goods.')],
        [/^payment received$|^not paid$|^not yet$/i, on(AB, 'Payment', 'Records whether the customer has paid.')],
        [/^yes, place the order$/i, on(AB, 'Place the order', 'Turns the quote into a sales order in Wiise.')],
        [/^all done, end this order$|^start again$/i, on(AB, 'Start again', 'Ends this chat and goes back to the first step for the next customer.')],
        [/^keep the quote and start again$/i, on(AB, 'Keep the quote and start again', 'Leaves the quote in Wiise and starts a new chat.')],
        [/^delete the quote and start again$/i, on(AB, 'Delete the quote and start again', 'Deletes the quote in Wiise and starts a new chat.')],
        [/^unlock$/i, on(AB, 'Unlock', 'Unlocks the AI Bot on this screen.')]
    );
    GROUPS['Orders'] = B('Orders', 'Taking orders with AI help: the Order Inbox turns a customer email into a sales order, the AI Bot is a sales chat that quotes and orders. On trial, visible to the owner only.');

    // ---- Lookup ----
    const text = el => (el.textContent || '').replace(/[▲▼⇅]/g, '').replace(/\s+/g, ' ').trim();
    const matchList = (list, t, tab) => {
        for (const [re, h] of list) if (re.test(t)) { const v = typeof h === 'function' ? h(tab) : h; if (v) return v; }
        return null;
    };
    function tabOf(el) {
        const sec = el.closest && el.closest('section[data-tab-content]');
        if (sec) return sec.dataset.tabContent;
        return (typeof state !== 'undefined' && state && state.tab) || '';
    }
    function helpFor(target) {
        if (!target || !target.closest) return null;
        const tab = tabOf(target);
        // Sidebar / tab strip
        const navA = target.closest('.sidebar a[data-tab], #tabStrip [data-ts-tab]');
        if (navA) { const k = navA.dataset.tab || navA.dataset.tsTab; if (TABS[k]) return TABS[k]; }
        const grp = target.closest('.sidebar .group-label, #tabStrip .ts-group');
        if (grp) return GROUPS[text(grp)] || B(text(grp), 'A group of tabs.');
        if (target.closest('.sidebar .brand')) return B('Sales Analytics', 'Sales reporting read live from Wiise (Business Central), or from the automatic snapshots.');
        // The AI model window (owner only): it sits outside every tab
        if (target.closest('#aimCard')) { const tt = target.closest('[title]'); return tt && tt.title ? B(text(tt).slice(0, 60) || 'AI models', tt.title) : B('AI models', 'Which Claude model each AI part of the tool uses, the key each one runs on and where that key is kept, this month\u2019s cost, a history per key and a side-by-side test. A change is used from the very next AI call. Only you see this window.'); }
        // Badges and run-rate bits
        const badge = target.closest('.badge');
        if (badge) { const h = matchList(BADGES, text(badge), tab); if (h) return h; }
        if (target.closest('.rr-bar')) return matchList(COLS, '% Achieved', tab);
        if (target.closest('.rr-legend')) return B('Colour legend', 'The % Achieved bar is red under 50%, orange from 50 to 99%, green at 100% and over.');
        if (target.closest('.rr-tgt-pop')) return B('Targets files', 'The Excel files found in the Sales Budgets-Targets folder. Tick the ones to use, then Apply. Where two files cover the same month, the newer file wins.');
        if (target.closest('.rr-tgt')) return B('Targets', 'Which targets file is in use and when it was last changed. Click the name to choose files; ↻ reads the folder again. Every file in the folder is read and merged; the newest wins where months overlap.');
        if (target.closest('.rr-name')) return B('Name', 'The person or branch behind the code, from the targets file.');
        if (target.closest('.chip')) return B('Filter chip', 'A filter in force. Click × to clear it.');
        // Elements with a known id (walk up a few levels)
        let el = target;
        for (let i = 0; i < 6 && el && el !== document.body; i++, el = el.parentElement) {
            if (el.id && IDS[el.id]) return IDS[el.id];
            if (el.id && /MonthSel$/.test(el.id)) return IDS.spsrMonthSel;
            if (el.id && /CmpView$/.test(el.id)) return IDS.spsrCmpView;
            if (el.id && /TgtStatus$/.test(el.id)) return B('Targets file', 'The file in use and when it was last changed. Click to choose which files to use.');
        }
        // Tiles
        const kpi = target.closest('.kpi');
        if (kpi) {
            const lab = kpi.querySelector('.label');
            const h = lab && matchList(KPIS, text(lab), tab);
            if (h) return h;
            if (kpi.title) return B(text(lab) || 'Tile', kpi.title);
            const row = kpi.closest('.kpi-row'); if (row && row.title) return B(text(lab) || 'Tile', row.title);
        }
        // Column header, or a cell under one
        const th = target.closest('th');
        if (th) { const h = matchList(COLS, text(th), tab); if (h) return h; if (th.title) return B(text(th), th.title); }
        const td = target.closest('td');
        if (td) {
            const tr = td.parentElement, table = td.closest('table');
            const ths = table ? table.querySelectorAll('thead th') : [];
            const idx = tr ? Array.prototype.indexOf.call(tr.children, td) : -1;
            const hth = idx >= 0 && ths[idx];
            if (hth) { const h = matchList(COLS, text(hth), tab); if (h) return h; if (hth.title) return B(text(hth), hth.title); }
        }
        // Buttons, selects
        const btn = target.closest('button, .toggle button, .chart-view-toggle button');
        if (btn) {
            const h = matchList(BTNS, text(btn), tab); if (h) return h;
            if (btn.title) return B(text(btn) || 'Button', btn.title);
        }
        const sel = target.closest('select');
        if (sel) {
            if (/ChartType$|Type$/.test(sel.id)) return B('Chart type', 'How to draw this chart. The figures do not change.');
            if (/Split$/.test(sel.id)) return B('Split by', 'Stack the chart by branch or salesperson, or show it as one series.');
            if (/Metric$/.test(sel.id)) return B('Measure', 'Which figure the chart shows.');
            if (sel.title) return B('Option', sel.title);
            const lab = sel.id && document.querySelector('label[for="' + sel.id + '"]');
            if (lab && IDS[sel.id]) return IDS[sel.id];
        }
        const lab = target.closest('label[for]');
        if (lab && IDS[lab.htmlFor]) return IDS[lab.htmlFor];
        // Cards and panels: heading text
        const card = target.closest('.card, .panel');
        if (card) {
            const hd = card.querySelector('.head h3, .panel-header h2, h3, h2');
            const h = hd && matchList(HEADS, text(hd), tab);
            if (h) return h;
        }
        // Anything with its own title text
        const titled = target.closest('[title]');
        if (titled && titled.title) return B(text(titled).slice(0, 60) || 'Info', titled.title);
        return null;
    }

    // ---- Floating box ----
    let box = document.getElementById('helpTip');
    if (!box) { box = document.createElement('div'); box.id = 'helpTip'; document.body.appendChild(box); }
    let lastTarget = null, lastHtml = null, mx = 0, my = 0, raf = 0;
    function place() {
        raf = 0;
        if (box.style.display !== 'block') return;
        const w = box.offsetWidth, h = box.offsetHeight;
        let left = mx + 16, top = my + 18;
        if (left + w > window.innerWidth - 8) left = Math.max(8, mx - w - 12);
        if (top + h > window.innerHeight - 8) top = Math.max(8, my - h - 12);
        box.style.left = left + 'px'; box.style.top = top + 'px';
    }
    function hide() { box.style.display = 'none'; lastTarget = null; lastHtml = null; }
    document.addEventListener('mousemove', function (e) {
        if (!helpOn) return;
        mx = e.clientX; my = e.clientY;
        if (e.target !== lastTarget) {
            lastTarget = e.target;
            const h = helpFor(e.target);
            if (!h) { box.style.display = 'none'; lastHtml = null; }
            else if (h !== lastHtml) { box.innerHTML = h; lastHtml = h; box.style.display = 'block'; }
            else box.style.display = 'block';
        }
        if (!raf) raf = requestAnimationFrame(place);
    }, true);
    document.addEventListener('mouseleave', hide);
    window.addEventListener('blur', hide);

    window.toggleHelpMode = function (force) {
        helpOn = typeof force === 'boolean' ? force : !helpOn;
        document.body.classList.toggle('help-mode', helpOn);
        const b = document.getElementById('helpBtn');
        if (b) b.classList.toggle('on', helpOn);
        if (!helpOn) hide();
        else {
            const r = b ? b.getBoundingClientRect() : null;
            if (r) { mx = r.left; my = r.bottom; }
            box.innerHTML = B('Help is on', 'Hover over anything — tabs, filters, buttons, tiles, charts, column headers, numbers — to see what it means. Click ? again to turn help off.');
            box.style.display = 'block'; lastHtml = null; lastTarget = null; place();
        }
    };
    window.isHelpMode = () => helpOn;
})();
