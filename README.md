# B2B Travel Agency Accounting Excel Template (.xlsx) — Tour Operator & DMC Financial Tracker<img width="2880" height="1428" alt="image" src="https://github.com/user-attachments/assets/8f993db7-a3a0-4b87-907b-05d5c203ae30" />


**Version 2.0.0** · **Microsoft 365 & Excel 2021+** · **Zero VBA Macros** · **Multi-Currency with Automatic Cross-Rates** · **Built-In Data Health Check** · **Blank Generic Template + Separate Sample Data Pack**

Running a fully booked tour calendar while your bank balance still feels tight is one of the most common operational bottlenecks in B2B travel. This **B2B Travel Agency Accounting Excel Template (`.xlsx`)** gives **small and medium travel agencies**, **inbound tour operators**, and **growing DMCs** a structured management-accounting workbook in native Microsoft Excel—combining **per-tour job costing**, **revenue per passenger (`PAX`)**, **split B2B customer receivables (AR)**, **local hotel & coach payables (AP)**, **multi-currency normalization**, and **real bank cash flow** in one offline package.

Instead of relying on fragile ad-hoc spreadsheets or recurring `$300–$500/month` travel ERP subscriptions, you log bookings, invoices, supplier bills, and bank movements in a clean **4-layer, 8-worksheet** model that recalculates fully on open and aligns annual KPIs, monthly tables, and partner rankings to the exact same analysis year. Version 2.0.0 ships as a **blank, destination-neutral and currency-neutral template**: you choose your own base currency, reporting year, destinations, buyers, suppliers, and sales owners—no formula edits required. Your package also includes a **separate paste-ready Sample Data Pack workbook** with realistic multi-currency DMC scenarios, deliberate error-trap rows, expected benchmark results, and hands-on test recipes, so you can verify every alert and dashboard calculation before entering your own records.

> **Demonstration data:** Theseus Vacations Workshop is a fictional sample operator that appears only in the Sample Data Pack. All customer, supplier, bank-channel, and sales-representative names in the pack and browser demo are fictional placeholders; any resemblance to actual businesses or people is coincidental. Real place names are used only to make itinerary examples concrete.
>
> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/travel-agency-accounting/). Explore a representative tour costing, partial B2B deposit, and cash-gap scenario in your browser. This browser experience demonstrates the problem-solving process; it does **not** include the full multi-booking ledger, year-aligned ranking engine, automatic cross-currency conversion, FX locking, Data Health Check, or Sample Data Pack included in the Excel package.
>
> **Use the Excel workbench:** [Get the Excel Workbook Package (.xlsx) on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting). Obtain the complete 8-sheet offline Excel workbook plus the companion paste-ready Sample Data Pack and validation testing workbook.

---

## What's New in 2.0.0

| Area | Change |
|---|---|
| **Generic template** | The main workbook now ships **blank** with neutral example master lists (`Destination A`, `Client A`, `Sales Owner A` …). Sample data lives only in the separate Sample Data Pack. |
| **Currency unit** | Change the reporting currency by editing **`C5` / `C6` only**. Enter each currency's value once in a common reference currency (`H5:H16`) and cross-rates are computed automatically. The currency table grows from 6 to **12 currencies**. |
| **Data Health Check** | New block in `01_Setup_Lists` (rows 35–44) counts duplicate IDs, broken booking/document links, currency mismatches, missing FX rates, and ranking tables over capacity. The total is repeated in the dashboard subtitle. |
| **Capacity guards** | Dashboard ranking tables (15 clients, 10 sales owners, 17 destinations) now truncate cleanly and show a note when more exist, instead of colliding with the table below. |
| **Fewer hard-coded values** | The `Paid` expense label and the high-outstanding collection-rate threshold are now parameters (`C18`, `C19`). |
| **Self-adjusting dates** | `Analysis Base Date` (`C11`) defaults to today and `Analysis Year` (`C12`) to its year; overwrite either with a fixed value at any time. |
| **Dashboard printing** | The dashboard print area now includes the destination table. |
| **Sample Data Pack** | Fully fictional entity names, a currency table and settings block for the generic template, and refreshed Expected Results. |

See the [v2.0.0 release notes](https://github.com/HyVoid/travel-agency-accounting/releases/tag/v2.0.0) for migration guidance from v1.0.0.

---

## Browser Trial Experience vs. Excel Workbook Package at a Glance

The browser trial and the Excel workbook package are built around the same tour-costing and cash-flow logic, but they serve distinct purposes. The **Browser Trial Experience** is a lightweight walkthrough for testing how tour margins and deposit timing interact before you open Excel. The **Excel Workbook Package** delivers the complete operational workbook with unified Analysis-Year filtering across rankings, monthly tables, and annual KPIs, full recalculation on open, and a separate Sample Data Pack for verification and team onboarding.

| Capability / Component | Browser Trial Experience *(GitHub Pages)* | Excel Workbook Package *(Blank `.xlsx` Template + Sample Data Pack `.xlsx`)* |
|---|:---:|:---:|
| **Best For** | Exploring how tour margin and deposit timing interact before purchasing | Running complete tour costing, AR/AP, multi-currency conversion, and cash flow offline |
| **Privacy & Offline Use** | Web-based walkthrough *(avoid entering confidential production data)* | 100% local offline `.xlsx` files; zero VBA macros or external connections |
| **Save & Reuse Work** | Session-only demonstration; no persistent multi-booking ledger | Permanent local workbook; 2,000 rows per ledger as shipped |
| **Core 8-Sheet Architecture & Dynamic Array Engine** | Simplified representative web logic only | Included — full 4-layer, 8-sheet model with full recalculation on open |
| **Analysis-Year Alignment (`01_Setup_Lists!C12`)** | — | Included — `07_Calculation_Engine` filters valid bookings by travel start year so rankings, monthly tables, and annual KPIs share one year basis |
| **Per-Tour Job Costing & Revenue per PAX** | Basic single-tour simulation | Included across all FIT & Group bookings (`On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, `Missing Supplier Cost`) |
| **Split B2B AR & Local Supplier AP Tracking** | Representative partial-deposit preview | Included (append-only `05_Payment_Register`, deposit + balance invoicing, partial payments, `Settled` / `Overdue` / `Due Soon` / `On Track` / `Over-collected` / `Over-paid` statuses) |
| **Multi-Currency Conversion & Historical Rate Locking** | — *(not a multi-currency ledger)* | Included (up to 12 currencies in `01_Setup_Lists`, automatic cross-rates against any base currency, optional per-document locked rate) |
| **Dual-Timeline Tour P&L vs. Real Bank Cash Flow + SG&A** | Simplified cash-gap illustration | Included (`06_Operating_Expenses` + `08_Financial_Dashboard` covering budget attainment, operating profit/loss, cash flow, and client credit ratings) |
| **Data Health Check & Row-Level Alerts** | — | Included (7 automated health counters plus row-level flags for duplicate IDs, invalid links, currency mismatches, completeness, and margin alerts) |
| **Bundled Sample Data & Verification Suite** | Pre-populated single-tour browser scenario | Separate **Sample Data Pack workbook** (27 bookings, 45 invoices, 67 supplier bills, 96 payments, 39 expenses, 8 deliberate trap rows, `Scenario Map`, `Expected Results`, and `Test Recipes`); the main workbook ships blank |
| **Access Route** | [Open Browser Trial](https://hyvoid.github.io/travel-agency-accounting/) | [Get the Excel Workbook Package on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting) |

> **Compatibility & Scope Notice (Please Read Before Downloading):**
> - **Software Required:** Requires **Microsoft 365, Excel 2021+, Excel 2024, or Microsoft Excel for the Web**. Uses native Dynamic Array formulas (`XLOOKUP`, `FILTER`, `LET`, `UNIQUE`, `SORT`, `SEQUENCE`, `SUMIFS`) with **zero VBA macros**. *Not compatible with Google Sheets, Apple Numbers, or legacy Excel 2016/2019.*
> - **Management Accounting Scope:** Built for internal tour job costing, AR/AP control, and cash flow management. It complements—rather than replaces—your country's statutory tax filing software or certified CPA general ledger.

---

## What It Helps You Track

Most growing travel agencies and DMCs need dependable answers to three recurring questions: **Did this tour actually make money? Who owes us—and which supplier must be paid before cut-off? Why is bank cash tight when sales look strong?**

The Excel workbook connects your operational records directly to six automated management controls:

| User Question / Operational Problem | What the Workbook Handles | Result or Decision Supported |
|---|---|---|
| **"We sold €15,000, but did we actually keep any profit?"** | **Tour Job Costing & Revenue per PAX (`02`–`04`, `07`)** — Links every hotel, charter coach, guide, meal, and ticket bill to one `Booking ID`. | Exact **Booking Gross Profit**, **Gross Margin (%)**, **Revenue per PAX**, and automated order diagnosis (`On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, `Missing Supplier Cost`). |
| **"Did that overseas buyer wire the 30% deposit or the final balance?"** | **B2B Customer Receivables & Aging (`03_Sales_Invoices`, `05_Payment_Register`)** — Logs deposit + balance invoices and split wires without overwriting original invoice amounts. | Real-time **Unpaid AR Balances**, collection rates, client credit ratings, and automated `Settled`, `On Track`, `Due Soon`, `Overdue`, and `Over-collected` statuses. |
| **"Is the local hotel prepayment due before room release cut-off?"** | **Supplier Payables & Cut-Off Register (`04_Supplier_Bills`, `05_Payment_Register`)** — Ties vendor bills and partial prepayments to each booking and due date. | Clear list of remaining **Unpaid AP Balances** and `Due Soon`, `Overdue`, or `Over-paid` supplier alerts. |
| **"Our tours are profitable, so why is the bank balance low?"** | **Real Cash Flow vs. Paper Profit Reconciler (`07`, `08_Financial_Dashboard`)** — Separates travel-month sales from actual monthly bank receipts and disbursements. | Side-by-side **Monthly Accrual P&L** and **Actual Net Cash Flow** to expose working-capital squeezes early. |
| **"Are office costs quietly eating all our tour margins?"** | **Agency Operating Profit & SG&A Separation (`06_Operating_Expenses`, `08`)** — Tracks rent, payroll, trade shows, and bank fees separately with `Paid` / `Unpaid` cash tags. | True monthly **Operating Profit / Operating Loss** and budget attainment against your monthly revenue budget and profit target. |
| **"Which destinations, B2B buyers, and sales reps are worth our time?"** | **Year-Aligned Commercial Analytics (`07`, `08_Financial_Dashboard`)** — Aggregates valid bookings for the selected `Analysis Year` across partners and routes. | Consistent rankings by **gross profit** and **collection reliability** aligned to the same analysis year as your monthly table and annual KPIs. |

### Concrete Example: Why One "Profit" Number Is Never Enough

Consider an illustrative 20-passenger B2B group tour (`BK-2026-088` — *Sarajevo & Mostar*):

| Transaction Record | Value | Automated Dashboard Output | Calculation | Result |
|---|---:|---|---|---:|
| **Passengers (`PAX`)** | `20` | **Booking Gross Profit** | $8{,}000 - 6{,}200$ *(EUR)* | **€1,800** |
| **B2B Sales Invoice** | **€8,000** | **Gross Margin (%)** | $1{,}800 \div 8{,}000$ | **22.5%** |
| **Land Supplier Bills** | **€6,200** | **Revenue per PAX** | $8{,}000 \div 20$ | **€400** |
| **Client Deposit Collected** | **€4,000** | **Unpaid Client Balance (AR)** | $8{,}000 - 4{,}000$ | **€4,000** |
| **Supplier Prepayment Paid** | **€3,100** | **Unpaid Supplier Bills (AP)** | $6{,}200 - 3{,}100$ | **€3,100** |

**What this tells you in five seconds:** The tour generated a healthy **22.5% gross margin (€1,800)**, yet you are still waiting on **€4,000** from the overseas buyer while owing **€3,100** to local hotels and coaches. Instead of guessing from your bank balance, you have an immediate operational priority: collect the remaining buyer wire before final supplier cut-off dates hit. *(Gross profit per passenger — here €90 — is a one-step division of the engine's Gross Profit by its PAX column.)*

---

## Quick Start Workflow

The complete operational workflow runs natively in the Excel workbook:

1. **Configure Currency, Rates, Year & Thresholds (`01_Setup_Lists` — ~3 minutes):** Set your base currency code and symbol (`C5` / `C6`). List each currency you use in `F5:G16` and enter its value in **one common reference currency** in `H5:H16` *(the template ships with illustrative `USD` / `EUR` / `GBP` values—replace them)*. Review the target gross margin (`C7`), loss threshold (`C8`), due-soon warning days (`C9`), and monthly budget and profit target (`C13` / `C14`). `Analysis Base Date` (`C11`) and `Analysis Year` (`C12`) default to today and its year—overwrite either to freeze a date or review another year. Replace the example master lists in `K5:R100` with your own destinations, buyers, suppliers, and sales owners.
2. **Explore with the Included Sample Data Pack *(Optional Onboarding & QA Step)*:** To test the full range of multi-currency (`EUR` / `USD` / `JPY`), cross-year, credit-rating, and alert scenarios, paste the pack's settings and currency table (`C5` / `C6` / `C11` / `C12`, `F5:H7`), its master-data list (`K5:R17`), and its ready-made `02`–`06` tabs into the template, then compare outputs against the pack's `Expected Results` and `Test Recipes` tabs. Clear the sample rows before entering live records.
3. **Log Live Bookings, Invoices, Bills & Bank Movements (`02`–`06`):** Assign each confirmed FIT or Group trip one unique `Booking ID` in `02_Booking_Register`. Record B2B invoices (`03_Sales_Invoices`) and hotel/coach/guide bills (`04_Supplier_Bills`) under that same `Booking ID`. Whenever a partial deposit or supplier wire hits the bank, append one dated row in `05_Payment_Register`—never overwrite original document figures. Log fixed agency overhead in `06_Operating_Expenses` tagged as `Paid` or `Unpaid`. When pasting raw exports, use **Paste Special → Values** into the input columns only.
4. **Check Data Health, Then Run a Calm 10-Minute Weekly Review (`01`, `07`–`08`):** Confirm `TOTAL ISSUES` in the **Data Health Check** block of `01_Setup_Lists` reads `0` (the dashboard subtitle repeats it). `07_Calculation_Engine` and `08_Financial_Dashboard` update automatically—filtering bookings to your selected `Analysis Year` so rankings, monthly P&L, and annual KPIs match on one basis while flagging missing invoices, missing supplier bills, overdue B2B balances, and upcoming AP cut-offs. Press `Ctrl + P` on `08_Financial_Dashboard` to export a print-ready one-page landscape PDF report.

> **Browser Trial vs. Excel Workbook Workflow Boundary:** You can preview **Step 1 and a simplified slice of Steps 3–4** (testing a single tour's revenue, supplier costs, partial deposit timing, and cash gap) in the [GitHub Pages browser trial](https://hyvoid.github.io/travel-agency-accounting/). Multi-booking ledgers, Analysis-Year filtering, append-only AR/AP settlement tracking, automatic cross-currency conversion, historical rate locking, SG&A separation, the Data Health Check, executive partner rankings, and the Sample Data Pack require the **Excel Workbook Package (`.xlsx`)**.

---

## The Business Logic & Methodology

### The Industry Logic Behind DMC Accounting (and 6 Costly Cash Flow Blind Spots)

Across inbound travel and B2B tour operations, agencies regularly experience the same operational paradox: record bookings on the calendar alongside persistent cash pressure when local hotel invoices arrive. The underlying principle is simple:

$$\text{Invoiced B2B Tour Sales} \neq \text{Real Tour Gross Profit} \neq \text{Actual Cash in Bank}$$

To keep operational decisions grounded in reality, this workbook enforces **three strict financial boundaries**—separating *invoiced revenue from collected cash*, *booking gross profit from operating profit*, and *travel-month accrual P&L from bank settlement dates*. Doing so protects against six recurring blind spots:

1. **The "Top-Line Illusion" (High Sales $\neq$ High Profit):**
   - *In practice:* Selling an illustrative 25-PAX tour for €15,000 looks strong on a sales tracker—until €13,200 in hotel, bus, guide, meal, and ticket bills leaves only €1,800 (12%) before office rent.
   - *Why common tracking fails:* Tracking revenue without tying every fragmented vendor bill back to the specific trip hides low-margin itineraries.
   - *Workbook fix:* Strict **booking-level job costing** ties all sales invoices and direct land bills to one `Booking ID` ($\text{Booking Gross Profit} = \text{Sales Revenue} - \text{Booking Direct Costs}$).

2. **The "Profitable Bankruptcy" Trap (Paper Profit Cannot Pay Hotels):**
   - *In practice:* An overseas wholesaler pays a 20% deposit (€3,000) and settles the rest after travel, while local hotels require 100% prepayment (€10,500) 14 days prior to arrival—temporarily draining €7,500 from working capital on a profitable trip.
   - *Why common tracking fails:* Looking only at booked profit or monthly sales ignores the timing gap between customer receipts and supplier prepayments.
   - *Workbook fix:* Parallel **Accrual Tour P&L** and **Actual Monthly Bank Cash Flow** ($\text{Monthly Net Cash Flow} = \text{Customer Receipts} - \text{Supplier Payments} - \text{Paid Operating Expenses}$).

3. **The "Calendar & Cross-Year Distortion" Mistake:**
   - *In practice:* A single tour booked in December for next summer—or a trip crossing year-end—can generate deposits, prepayments, and departures across multiple months or calendar years.
   - *Why common tracking fails:* Mixing next-year bookings into current-year KPIs or recording profit purely by bank date distorts seasonal performance and makes rankings disagree with annual summaries.
   - *Workbook fix:* **Dual-timeline attribution** anchors Tour P&L to the **Travel Month** (`yyyy-mm`) while `07_Calculation_Engine!A5` filters valid bookings strictly to the selected `Analysis Year` (`01_Setup_Lists!C12`)—keeping annual KPIs, monthly tables, and rankings aligned while Cash Flow tracks actual bank settlement dates.

4. **The "Partial Payment Overwrite" Chaos:**
   - *In practice:* An agency invoices €10,000, receives a €4,000 deposit, and manually edits the invoice cell down to €6,000.
   - *Why common tracking fails:* Overwriting original invoice or bill values destroys the payment audit trail whenever bank fees, split wires, over-collections, or client disputes arise.
   - *Workbook fix:* An **append-only `05_Payment_Register`** preserves original document amounts intact and calculates remaining balances, tolerance settlement, overpayments, and aging dynamically.

5. **The "Silent FX Leakage":**
   - *In practice:* Quoting buyers in `USD` or `JPY`, reporting in `EUR`, and settling local suppliers in another currency using rough mental conversion quietly erodes margin when exchange rates move.
   - *Why common tracking fails:* Updating a single global FX rate cell in a basic spreadsheet retroactively alters closed historical bookings—and switching the reporting currency usually means re-keying every rate by hand.
   - *Workbook fix:* **Transaction-level conversion** through a single reference-currency rate table (cross-rates computed automatically, so changing the base currency needs no rate edits), optional **manually locked historical rates** per document, automated payment-currency checks, and a Data Health counter that exposes any row valued at a missing rate.

6. **The "Overhead Blind Spot & Top-Buyer Mirage":**
   - *In practice:* A high-volume buyer bringing €150,000 in sales at an 8% margin and paying 60 days late consumes far more working capital than a buyer bringing €80,000 at a 24% margin paid upfront—while office rent and payroll silently erode thin tour margins.
   - *Why common tracking fails:* Blending fixed overhead into ad-hoc tour sheets—or ranking B2B partners solely by gross sales—distorts pricing and credit decisions.
   - *Workbook fix:* Dedicated **Operating Expenses (`06_Operating_Expenses`)** separation ($\text{Operating Profit} = \text{Total Booking Gross Profit} - \text{Operating Expenses}$) paired with side-by-side **Revenue, Gross Profit, Credit Rating, and Outstanding AR** rankings by destination, buyer, and sales rep.

### Why Understanding Tour Profit & Cash Flow Is Easy — But Applying It Manually Breaks Down

Every tour operator understands that $\text{Profit} = \text{Sales} - \text{Costs}$ and that cash should arrive before hotels are paid. On a single trip, you can check that on the back of an envelope. Once 30+ active bookings, partial wires, multi-currency suppliers, cross-year departures, and monthly office overhead overlap, maintaining those rules manually breaks down across six interacting factors:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Split deposits & staggered supplier prepayments** | Editing balance cells directly erases payment history, causing disputes over which wire covered which installment. | Append-only `05_Payment_Register` links every partial receipt or payout to an exact `Invoice ID` or `Bill ID` without modifying original documents. |
| **Multi-currency invoices & local vendor bills** | Updating a global FX rate cell silently shifts last quarter's reported profits; changing the reporting currency silently mis-converts everything; mismatched payment currencies slip through unnoticed. | One reference-currency rate table (`01_Setup_Lists!F5:I16`) with automatic cross-rates, optional per-document historical locks, `Currency Mismatch` validation in `05_Payment_Register`, and a Data Health counter for unmapped currencies. |
| **Cross-year & next-year bookings** | Early next-year bookings leak into current-year partner rankings while monthly tables show only the current year, causing summary totals to conflict. | `07_Calculation_Engine!A5` filters valid bookings strictly to the selected `Analysis Year` (`01_Setup_Lists!C12`) so rankings, monthly P&L, and annual KPIs share one year basis. |
| **Fragmented supplier bills per booking** | One unlogged coach or hotel bill makes a break-even tour look artificially profitable until the vendor chases payment weeks later. | `Booking ID` foreign-key validation across `03` & `04`, plus strict diagnostic ordering in `07_Calculation_Engine` (`Missing Customer Invoice` / `Missing Supplier Cost` flagged before margin). |
| **Fixed office overhead (`SG&A`) vs. direct tour costs** | Dropping rent or marketing into tour sheets distorts per-PAX pricing; forgetting unpaid overhead overstates available cash. | Dedicated `06_Operating_Expenses` ledger keeps SG&A out of tour gross margin and deducts only expenses tagged `Paid` from monthly net cash flow. |
| **Growing row counts & stale recalculations** | Copy-pasting formulas down new rows breaks formulas or skips rows; cached values go stale when moving files across machines; pasted raw data hides typos. | Pre-built Dynamic Array formula ranges (`rows 5–2000`) calculate new entries automatically, the workbook forces full recalculation on open, and the Data Health Check surfaces data errors before you rely on the dashboard. |

### Everyday DIY Spreadsheets & Bloated ERPs vs. This Workbook

| Real-World Challenge | Common DIY Spreadsheet / Manual Approach | Bloated Travel ERP Software | How This Workbook Handles It |
|---|---|---|---|
| **Per-tour & per-PAX margin calculation** | Separate tab per tour or manual `SUM` ranges that drift out of sync as bills arrive. | Powerful, but buried inside complex menus requiring weeks of onboarding. | Centralized `Booking ID` job costing in `07_Calculation_Engine` automatically computes Booking Gross Profit, Margin (%), Revenue per PAX, and order diagnosis. |
| **Monday AR/AP & cut-off review** | Scanning email threads, bank statements, and color-coded cells to guess who is overdue. | Automated, at `$300–$500/month` recurring per-seat or platform fees. | Update one `Analysis Base Date` (`C11`) to refresh `Overdue`, `Due Soon`, `On Track`, `Over-collected`, and `Over-paid` tags across all invoices and supplier bills. |
| **Multi-currency reporting consistency** | Ad-hoc FX formulas that overwrite past periods when rates are refreshed, or a manual re-base of every rate when the reporting currency changes. | Full multi-currency accounting with dedicated finance admin overhead. | Static management rate table with automatic cross-rates and optional manual rate lock per document for stable, auditable internal reporting *(realized FX gain/loss journals remain with your CPA)*. |
| **Data integrity & verification before go-live** | Typos in booking IDs, duplicate entries, or missing supplier bills go unnoticed—and there is no benchmark dataset to verify formulas. | Enforced via rigid enterprise workflows. | A built-in **Data Health Check** (7 automated counters), row-level alert columns, plus a separate **Sample Data Pack** with 8 deliberate trap rows, `Expected Results`, and `Test Recipes` so you can verify alerts firsthand. |
| **Ownership, cost & setup speed** | Free, but costly in hours spent fixing broken formulas. | Vendor lock-in and ongoing monthly subscriptions. | One-time purchase, 100% offline `.xlsx` (zero macros) with full recalculation on open—ready to configure in under 10 minutes. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **Growing Travel Agency Founders & Boutique DMC Owners:** Operators seeking clear control over per-tour margins, B2B credit exposure, and bank cash flow without committing to `$300–$500/month` enterprise ERP software.
- **Tour Planners & Operations Coordinators:** Teams coordinating multi-day group tours, FIT itineraries, and MICE programs across dozens of local hotels, guides, and transport suppliers who need one reliable `Booking ID` cost tracker.
- **Agency Managers & Part-Time Bookkeepers:** Hands-on managers who want dropdown-driven data entry, built-in error checks, verifiable test scenarios, and a print-ready weekly executive summary without needing complex accounting software training.

### Supported Real-World Scenarios

- **Catching Peak-Season Cash Crunches Early:** Filtering overdue B2B client deposits 30 days ahead of summer hotel rooming prepayments so you collect cash before releasing supplier wires.
- **Protecting Multi-Currency Group Tour Margins:** Quoting overseas wholesalers in `USD` or `JPY` while reporting in `EUR` (or any base you choose) and settling local hotels and coaches—locking per-document rates and tying every bill under one `Booking ID` to verify actual margin against target.
- **Moving to a New Market or Reporting Currency:** Switching the base currency, reporting year, and master lists of destinations, buyers, and sales owners yourself—without editing a single formula.
- **Auditing Wholesale Buyers Before Next Season's Contracting:** Comparing B2B buyers side by side on Analysis-Year revenue, gross profit, credit rating, and overdue AR to renegotiate rates or deposit terms using hard evidence.
- **Training Staff & Testing Controls Safely:** Loading the separate **Sample Data Pack** (including its 8 trap rows and `Test Recipes`) to train operations or finance staff on spotting duplicate IDs, invalid links, currency mismatches, and missing vendor bills before touching live records.

### Out-of-Scope & Operational Boundaries

To avoid surprises, verify that your use case fits these intentional boundaries:

- **Not Statutory Tax or CPA General Ledger Software:** Designed for internal management accounting and operational cash control, not double-entry statutory tax filings, VAT/TOMS government returns, or audited balance sheets.
- **No Live FX Feeds or FX Gain/Loss Journals:** Uses static management rates (with per-document manual locks) for stable reporting; realized and unrealized FX gains/losses are not separately journaled.
- **Excel Desktop / Web Requirement:** Relies on modern Excel Dynamic Arrays (`Microsoft 365`, `Excel 2021+`, `Excel 2024`, or `Excel for the Web`). Not supported in Google Sheets, Apple Numbers, or Excel 2016/2019.

---

## Technical Details

Expand any section below to inspect the workbook architecture, Sample Data Pack specification, formula mechanics, the validation and alert inventory, operational boundaries, daily SOP, and troubleshooting guide.

<details>
<summary><strong>1. Package Contents & Workbook Architecture (4-Layer, 8-Worksheet Design + Sample Data Pack)</strong></summary>

The Excel Workbook Package contains **two `.xlsx` files**:

1. **Main Operational Workbook (Generic Template):** The 4-layer, 8-worksheet management accounting model (`42` input columns on `02`–`06`, `27` ledger formula columns plus `16` engine columns, across `rows 5–2000` per ledger). Configured to **recalculate fully whenever opened** and delivered **blank**, with neutral example master lists and illustrative currency values to overwrite.
2. **Sample Data Pack (Separate `.xlsx` Workbook):** A paste-ready testing, demo, and onboarding dataset designed to match the main workbook's exact input layout (`02`–`06`, master-data lists `K5:R17`, currency table `F5:H7`, and settings `C5` / `C6` / `C11` / `C12`).

*(The GitHub Pages Browser Trial is a standalone lightweight web illustration and does not run this 8-sheet Excel engine.)*

| Layer & Tab Color | Worksheet | Role in Your Workflow |
|---|---|---|
| **1. Configuration** *(no tab color)* | `01_Setup_Lists` | Base currency, reference rate table, target margin %, aging thresholds, `Analysis Base Date` (`C11`), `Analysis Year` (`C12`), monthly budgets, dropdown master lists (`K5:R100`), operating notes, and the **Data Health Check**. |
| **2. Transactions** *(Deep navy)* | `02_Booking_Register` | Confirmed FIT & Group trips; establishes the central unique `Booking ID` and travel month. |
| **2. Transactions** *(Deep navy)* | `03_Sales_Invoices` | B2B customer invoices, currency conversion, locked rates, collected cash, and AR aging status. |
| **2. Transactions** *(Deep navy)* | `04_Supplier_Bills` | Hotel, coach, guide, meal, and ticket bills linked to `Booking ID`, paid totals, and AP cut-off status. |
| **2. Transactions** *(Deep navy)* | `05_Payment_Register` | Append-only ledger for every split customer receipt and supplier prepayment (with currency-match validation). |
| **2. Transactions** *(Deep navy)* | `06_Operating_Expenses` | Fixed agency overhead (rent, payroll, marketing, trade shows) tagged as `Paid` or `Unpaid`. |
| **3. Engine** *(Deep teal)* | `07_Calculation_Engine` | Dynamic Array engine filtering valid bookings to `Analysis Year` (`C12`) and computing per-booking revenue, cost, gross profit, margin, revenue per PAX, AR/AP, and the profitability diagnosis. |
| **4. Reporting** *(Brand blue)* | `08_Financial_Dashboard` | Executive KPIs, monthly P&L vs. actual net cash flow, budget attainment, credit ratings, and Destination / Buyer / Sales Owner rankings. |

Within each ledger, **cream cells with a navy header are input columns** and **grey cells with a blue header are locked-by-convention formula columns**.

```text
                  01_Setup_Lists (Settings, Rates, Analysis Year, Master Lists, Data Health)
                                                   |
                                                   v
                       02_Booking_Register (Unique Booking ID & Travel Dates)
                                        /                      \
                                       v                        v
                           03_Sales_Invoices              04_Supplier_Bills
                          (B2B Revenue & AR)             (Direct Costs & AP)
                                        \                      /
                                         v                    v
                              05_Payment_Register (Split Receipts & Payouts)
                                                   |
                                                   v
                              06_Operating_Expenses (Fixed Overhead / SG&A)
                                                   |
                                                   v
                  07_Calculation_Engine (Analysis-Year Filter, Profit & Diagnosis)
                                                   |
                                                   v
                       08_Financial_Dashboard (Executive P&L, Cash Flow & Rankings)
```

</details>

<details>
<summary><strong>2. Included Sample Data Pack Specification (Separate Workbook)</strong></summary>

The main workbook is delivered blank. Whenever you want to explore comprehensive operational scenarios, verify every alert, or train team members, paste the matching columns from the separate **Sample Data Pack** workbook into the main workbook.

#### Dataset Structure & Volume (Fictional DMC Data)
- **Paste-ready input tabs:** Matching columns for `02_Booking_Register`, `03_Sales_Invoices`, `04_Supplier_Bills`, `05_Payment_Register`, and `06_Operating_Expenses`, plus the master-data lists (`K5:R17`), a currency table (`F5:H7`), and the settings used by the pack (`C5` / `C6` / `C11` / `C12`).
- **Transaction volume:** `27` bookings, `45` sales invoices, `67` supplier bills, `96` payments, and `39` operating expenses.
- **Fictional entities:** Theseus Vacations Workshop is the fictional operator. Buyers, suppliers, bank channels, office payees, and sales owners (`Sales Rep 01`–`06`) are invented placeholders; real place names are kept as travel destinations.
- **Core set:** Realistic B2B DMC business scenarios suitable for walkthroughs, training, and screenshots.
- **Trap set (`8` rows):** Deliberate data-entry errors (duplicate ID, invalid booking or document links, currency mismatch, and a cancelled booking with a paid deposit) designed specifically to verify validation alerts. Paste these only for testing—they distort dashboard totals by design.
- **Supporting reference tabs:**
  - `Scenario Map` — maps specific dataset rows to their business scenarios and triggered alerts.
  - `Expected Results` — reference calculation outputs for the Core set alone and for the Core + Trap set combined.
  - `Test Recipes` — "change one input, observe the expected output" exercises (base date, warning days, target margin, cancelling an order, posting a receipt, clearing a locked rate, changing the analysis year, and more).

#### Scenarios Demonstrated by the Pack
- **Order Diagnosis:** `On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, and `Missing Supplier Cost`.
- **Receivables & Payables:** `Settled`, `Overdue`, `Due Soon`, `On Track`, `Over-collected`, `Over-paid`, partial payments, and deposit-plus-balance invoicing.
- **Dashboard Dynamics:** `Operating Loss`, `Below Target`, and `On Target` months; budget attainment ranging from `3%` to `183%`; positive and negative monthly net cash flow; and all three client credit ratings.
- **Multi-Currency Handling:** `EUR`, `USD`, and `JPY` transactions—including locked historical rates *(all `JPY` records in the pack use per-document locked rates)*.
- **Calendar & Status Edge Cases:** Cancelled booking, in-progress cross-year trip, and a next-year booking automatically excluded from the `2026` analysis year.
- **Trap-Set Validation Alerts:** Duplicate `Booking ID`, invalid booking or document links, and settlement currency mismatch.

</details>

<details>
<summary><strong>3. Core Formula Mechanics, Year-Basis Alignment & Global Parameters (<code>01_Setup_Lists</code>)</strong></summary>

Most calculation columns use native Excel **Dynamic Array** formulas (`XLOOKUP`, `FILTER`, `SUMIFS`, `COUNTIFS`, `UNIQUE`, `SORT`, `SEQUENCE`, `LET`, `IFS`) pre-built across `rows 5–2000`. The workbook is set to **recalculate fully on open** to prevent stale cached figures across sessions.

- **Unified Analysis-Year Filtering (`07_Calculation_Engine!A5`):**
  - `07_Calculation_Engine!A5` filters `02_Booking_Register` to include **only valid bookings whose travel start year equals the Analysis Year (`01_Setup_Lists!C12`)**.
  - This ensures that partner rankings (Destination, Customer, Sales Owner), the monthly performance table, and annual KPIs all evaluate on the exact same analysis-year basis, automatically excluding cancelled bookings and bookings departing in other years from the active year's profitability summary.

- **Currency Conversion, Automatic Cross-Rates & Historical Rate Locking:**
  - `01_Setup_Lists!F5:H16` lists each currency code, its name, and its **value in one common reference currency** (any currency you like—the same one for every row).
  - The effective rate to your base currency is computed automatically (`I5:I16`):
    ```excel
    =IF(F5:F16="","",IFERROR(H5:H16/INDEX(H5:H16,MATCH($C$5,F5:F16,0)),0))
    ```
  - The base currency (`C5`) therefore always resolves to `1`, and **changing `C5` / `C6` re-bases the whole workbook without touching the rate table**.
  - If a manual historical rate is populated on a document (a rate expressed as *base-currency units per 1 unit of the document currency*), that locked rate overrides the table so historical reports never shift. Clear locked rates before changing the base currency, because they were expressed against the old base.
  - A currency code that is missing from the table, or has no value, resolves to `0`; the Data Health Check counts such rows.
  - Reporting values compute as:

    $$\text{Reporting Amount} = \text{Original Currency Amount} \times \text{Effective Exchange Rate}$$

- **Booking Duration, Travel Month & Validity (`02_Booking_Register`):**
  ```excel
  Trip Duration:    =IF(A5:A2000="", "", G5:G2000 - F5:F2000 + 1)
  Travel Month:     =IF(A5:A2000="", "", TEXT(F5:F2000, "yyyy-mm"))
  Booking Validity: =IF(A5:A2000="", "", IF(J5:J2000<>'01_Setup_Lists'!$C$15, 1, 0))
  ```

- **Document-Level AR & AP Settlement (`03_Sales_Invoices` & `04_Supplier_Bills`):**

  $$\text{Outstanding AR} = \text{Original Invoice Amount} - \text{Accumulated Customer Receipts}$$

  $$\text{Outstanding AP} = \text{Original Bill Amount} - \text{Accumulated Supplier Payments}$$

  $$\text{Base-Currency Balance} = \text{Outstanding Original Currency} \times \text{Document Effective Rate}$$

- **Booking-Level Profitability (`07_Calculation_Engine`):**

  $$\text{Gross Profit} = \text{Sales Revenue} - \text{Direct Costs}, \qquad \text{Gross Margin} = \frac{\text{Gross Profit}}{\text{Sales Revenue}}, \qquad \text{Revenue per PAX} = \frac{\text{Sales Revenue}}{\text{Passenger Count}}$$

- **Diagnostic Evaluation Priority:** To prevent incomplete bookings from displaying misleading margins, `07_Calculation_Engine` evaluates checks in strict order: **(1)** `Missing Customer Invoice` → **(2)** `Missing Supplier Cost` → **(3)** `Loss-Making Order` → **(4)** `Below Target Margin` → **(5)** `On Target`.

#### Centralized Global Parameters (`01_Setup_Lists`)

| Cell | Parameter | Downstream Impact |
|---|---|---|
| `C5` / `C6` | Base Currency Code & Symbol | Effective rates, dynamic dashboard and column labels. Must exist in `F5:F16`. |
| `C7` / `C8` | Target Margin & Loss Threshold | Automated profitability diagnostic alerts in `07_Calculation_Engine`. |
| `C9` / `C11` | Due-Soon Warning Days & Analysis Base Date | Dynamic `Overdue` and `Due Soon` alerts on invoices and supplier bills. `C11` defaults to `=TODAY()`. |
| `C10` | Settlement Tolerance | Treats balances at or below this amount as settled (bank rounding, rate residue). |
| `C12` | Analysis Year | Filters `07_Calculation_Engine!A5` and regenerates the Jan–Dec timeline. Defaults to `=YEAR(C11)`. |
| `C13` / `C14` | Monthly Revenue Budget & Profit Target | Monthly budget attainment and operating performance status (`Operating Loss`, `Below Target`, `On Target`). |
| `C15` | Excluded Booking Status | Filters cancelled/invalid bookings out of profitability calculations. |
| `C16` / `C17` | Receipt & Payment Type Labels | Links `05_Payment_Register` rows to AR, AP, and monthly cash flow. |
| `C18` | Expense Paid Status Label | Text in `06_Operating_Expenses` column `H` that counts an expense as paid in monthly net cash flow. |
| `C19` | High-Outstanding Threshold | Clients with a collection rate below this value are rated `High Outstanding Ratio`. |
| `F5:H16` | Currency Code, Name & Reference Value | Source of all effective rates (`I5:I16`). *Replace the illustrative values shipped in the template.* |

</details>

<details>
<summary><strong>4. Validation, Alerts & the Data Health Check (What Is Checked Automatically)</strong></summary>

**A. Input-time validation (typed entries).** Dropdowns, date, and number rules guard `29` of the `42` input columns on `02`–`06`:

| Sheet | Validated input columns |
|---|---|
| `02_Booking_Register` | Booking date, travel start and return dates; tour type, client, destination, sales owner, status (dropdowns); PAX (whole number ≥ 0) |
| `03_Sales_Invoices` | Invoice and due dates; currency (dropdown); locked rate (> 0) |
| `04_Supplier_Bills` | Bill and due dates; supplier, cost category, currency (dropdowns); locked rate (> 0) |
| `05_Payment_Register` | Payment date; transaction type, currency (dropdowns); amount (> 0); locked rate (> 0) |
| `06_Operating_Expenses` | Expense date; category, currency, payment status (dropdowns); locked rate (> 0) |

> **Important:** Excel does not apply dropdown or number validation to pasted values. That is why the formula-driven alerts below and the Data Health Check exist.

**B. Row-level alert columns (always on, formula-driven):**

| Sheet / Column | What It Flags |
|---|---|
| `02` col `M` / `N` | Valid-for-costing flag (excluded status = `0`); `Duplicate ID` / `OK` |
| `03` col `H` / `N` | `Invalid Booking ID`; `Over-collected`, `Settled`, `Overdue`, `Due Soon`, `On Track` |
| `04` col `J` / `P` | `Invalid Booking ID`; `Over-paid`, `Settled`, `Overdue`, `Due Soon`, `On Track` |
| `05` col `I` / `J` | `Invalid Invoice ID` / `Invalid Bill ID`; `Document Not Found`, `Currency Mismatch`, `OK` |
| `07` col `P` | `Missing Customer Invoice`, `Missing Supplier Cost`, `Loss-Making Order`, `Below Target Margin`, `On Target` |
| `08` dashboard | Monthly `Operating Loss` / `Below Target` / `On Target`; client credit rating `Fully Settled` / `Partially Outstanding` / `High Outstanding Ratio`; capacity notes under ranking tables |

**C. Data Health Check (`01_Setup_Lists`, rows 35–44).** Seven counters feed `TOTAL ISSUES` (cell `C43`), which must read `0`; the dashboard subtitle repeats the result.

| # | Counter | Typical Cause |
|---:|---|---|
| 1 | Duplicate booking IDs (rows flagged) | Same `Booking ID` entered twice—doubles revenue and cost |
| 2 | Invoices linked to an unknown booking | Typo, trailing space, or missing booking |
| 3 | Supplier bills linked to an unknown booking | Typo, trailing space, or missing booking |
| 4 | Payments linked to an unknown document | `Invoice ID` / `Bill ID` matches nothing |
| 5 | Payments in a different currency than their document | Settlement summed without conversion |
| 6 | Rows with a missing FX rate | Currency not in the table, or no reference value |
| 7 | Ranking tables over capacity | More than 15 clients, 10 sales owners, or 17 destinations |

Row `44` is an informational line (not counted): valid bookings whose travel start year differs from `C12` and are therefore intentionally absent from the dashboard.

</details>

<details>
<summary><strong>5. Operational Boundaries & Accounting Notes</strong></summary>

- **Net AR/AP Exposure vs. Ranking AR Totals (Year-Basis Scope):** **Net AR/AP Exposure** covers **all open documents** across the full invoice and bill registers regardless of travel year (because cash obligations remain open across year-ends). By contrast, **Customer Rankings, Destination Rankings, Monthly P&L, and Annual KPIs** filter strictly to bookings whose travel start year matches `Analysis Year` (`01_Setup_Lists!C12`). When invoices or bills for other years exist, total Net AR/AP Exposure will intentionally differ from the Analysis-Year ranking AR total.
- **Cancelled Bookings:** Documents and payments recorded against a cancelled booking are excluded from profitability and rankings but still appear in document-level AR/AP, Net Exposure, and monthly cash flow. Record forfeited deposits with this in mind.
- **Reference Rate Verification:** The template ships illustrative reference values (`USD`, `EUR`, `GBP`). Replace them with your own rates in `01_Setup_Lists!H5:H16` before logging unlocked foreign-currency transactions. *(All `JPY` records in the companion Sample Data Pack use explicit per-document locked rates so they remain unaffected by table values.)*
- **Rate Locks and Base-Currency Changes:** Locked per-document rates are expressed against the base currency in force when they were entered. Clear them (or re-enter them) before changing `C5`.
- **Ledger Capacity:** Formulas cover `rows 5–2000` per ledger and `12` currencies. Dashboard rankings list up to `15` clients, `10` sales owners, and `17` destinations; a note appears below a table when more exist. Extending these ranges requires editing the formula ranges.
- **Identifier Uniqueness:** Automated duplicate checking runs explicitly on `Booking ID`. Maintain sequential unique IDs for `Invoice ID`, `Supplier Bill ID`, `Payment ID`, and `Expense ID`.
- **FX Gains/Losses:** Realized/unrealized FX gains and losses are not separately booked; AR/AP balances report at each parent document's effective rate. Static management rates are used (no live API feeds) for stable, auditable reporting.
- **Settlement Currency:** Collected and paid totals are summed in the document's original currency, so a payment must be posted in the same currency as its invoice or bill (otherwise `Currency Mismatch` is raised).
- **Overpayments & Multi-Invoice Wires:** Over-collections and overpayments (`Over-collected`, `Over-paid`) are flagged rather than auto-allocated across documents. If one wire covers multiple invoices, log separate allocation rows using a shared reference suffix (e.g., `PMT-2026-050-A`, `PMT-2026-050-B`).
- **Customer Credit-Risk Indicator:** Classifies buyers into three operational tiers using a collection-rate benchmark (default **50%**, parameter `C19`) alongside outstanding balances—it is a quick management alert, not a formal credit bureau score.
- **Expected Bill Completeness:** The diagnostic engine flags bookings with *zero* recorded supplier bills, but cannot independently know if an additional vendor bill has not yet arrived.
- **Sheet Protection:** Sheet protection is **off** in the delivered file. Input cells are already unlocked, so you can enable *Review → Protect Sheet* (no password needed; tick *Use AutoFilter* and *Format columns*) to prevent accidental overwrites of formula columns.

</details>

<details>
<summary><strong>6. Recommended 7-Step Daily SOP, Quick-Lookup Map & Safe Maintenance</strong></summary>

#### Quick-Lookup Map: Where to Find Every Answer

| Management Question | Worksheet | Where to Look |
|---|---|---|
| Is an individual booking profitable? | `07_Calculation_Engine` | Gross profit (`Col J`) & Gross margin (`Col K`) |
| Is a booking missing an invoice or hotel bill? | `07_Calculation_Engine` | Diagnostic status (`Col P`) |
| Which overseas B2B invoices are unpaid/overdue? | `03_Sales_Invoices` | Outstanding AR & Invoice status (`Col N`) |
| Which local supplier bills are unpaid/due soon? | `04_Supplier_Bills` | Outstanding AP & Bill status (`Col P`) |
| Is my data clean enough to trust the dashboard? | `01_Setup_Lists` | Data Health Check, `TOTAL ISSUES` (`C43`); dashboard subtitle |
| What is our monthly operating profit? | `08_Financial_Dashboard` | Monthly performance table (rows 9–20) |
| How much real cash entered/left the bank? | `08_Financial_Dashboard` | Monthly Actual Net Cash Flow (`Col K`) |
| Which destinations, buyers, or sales owners perform best? | `08_Financial_Dashboard` | Client (rows 25+), Sales Owner (`G25+`) and Destination (`A43+`) tables |

#### Recommended 7-Step Standard Operating Procedure (SOP)

1. **Register the Booking (`02_Booking_Register`):** When a B2B client confirms a trip, enter a unique `Booking ID`, type (`FIT`/`Group`), customer, destination, travel dates, PAX count, salesperson, and status.
2. **Issue & Log Customer Invoices (`03_Sales_Invoices`):** Enter the `Invoice ID`, linked `Booking ID`, invoice/due dates, currency, amount, and optional locked rate. *(Never treat an invoice as collected cash.)*
3. **Log Local Supplier Bills (`04_Supplier_Bills`):** Enter each hotel, coach, guide, meal, or ticket bill linked to the same `Booking ID` with supplier name, cost category, due date, currency, and amount.
4. **Record Split Receipts & Payouts (`05_Payment_Register`):** Whenever money moves in or out of your bank, add a new row (`Customer Receipt` or `Supplier Payment`) linked to the exact `Invoice ID` or `Bill ID`. **Never overwrite original invoice or bill amounts.**
5. **Log Monthly Overhead (`06_Operating_Expenses`):** Record rent, payroll, marketing, and trade shows separately from tour costs, marking each as `Paid` or `Unpaid`.
6. **Run a 60-Second Pre-Review Audit:** Review `C11` (`Analysis Base Date`) and `C12` (`Analysis Year`) in `01_Setup_Lists`, then confirm the **Data Health Check** reads `TOTAL ISSUES = 0`. If it does not, use the alert columns to locate the rows:
   - `02_Booking_Register` (`Col N`): Zero duplicate Booking IDs.
   - `03_Sales_Invoices` (`Col H`) & `04_Supplier_Bills` (`Col J`): Zero invalid Booking ID references.
   - `05_Payment_Register` (`Cols I & J`): Zero invalid document references or currency mismatches.
   - `03` col `I`, `04` col `K`, `05` col `K`, `06` col `I`: No applied rate of `0` (missing currency or rate).
   - `07_Calculation_Engine` (`Col P`): Review any `Missing Customer Invoice`, `Missing Supplier Cost`, `Below Target Margin`, or `Loss-Making Order` flags.
7. **Review & Export the Dashboard (`08_Financial_Dashboard`):** Check KPIs, monthly P&L vs. net cash flow, credit ratings, and partner rankings. Press `Ctrl + P` to export the one-page landscape report to PDF.

#### Safe Maintenance & Customization Tips

- **Color Convention:** Enter data **only** in the cream input columns (`rows 5–2000`). Never type over grey formula columns or drag formulas down manually. Use *Paste Special → Values* when pasting raw exports.
- **Adding Clients, Suppliers, Destinations or Staff:** The dashboard picks up any new name automatically. Add the name to the master-data dictionary (`01_Setup_Lists!K5:R100`) only if you want it in the dropdowns.
- **Changing the Base Currency:** Update `C5` (code) and `C6` (symbol); make sure the new base code exists in `F5:F16`. Rates need no re-keying. Clear any locked per-document rates first.
- **Adding a Currency:** Add its code, name, and value in the common reference currency on the next free row of `F5:H16`.
- **Changing the Analysis Year:** Overwrite `C12` (or change `C11`) to roll KPIs, monthly tables, and rankings into another reporting year.

</details>

<details>
<summary><strong>7. Troubleshooting & Frequently Asked Questions</strong></summary>

- **Q: The dashboard subtitle says "Data health: N issue(s)". What do I do?**
  - **Cause:** One or more Data Health counters in `01_Setup_Lists` (rows 36–42) is above zero.
  - **Fix:** Read the counter names, then filter the matching alert column (for example `02` col `N` for duplicates, `03` col `H` for invalid booking links) and correct the flagged rows.

- **Q: Why does a column show `#SPILL!`?**
  - **Cause:** A stray value, number, or blank space was typed inside the Dynamic Array output area of a formula column.
  - **Fix:** Click the `#SPILL!` cell to inspect Excel's dashed spill outline, clear the obstructing cell(s), and let Excel recalculate automatically.

- **Q: Why isn't a newly entered booking showing up on `07_Calculation_Engine` or `08_Financial_Dashboard`?**
  - **Cause:** The booking's travel start year does not match `Analysis Year` (`01_Setup_Lists!C12`), its status (`Col J`) is set to the excluded status (e.g., `Cancelled`), the `Booking ID` is blank/duplicated, or the row is below row `2000`.
  - **Fix:** Confirm the travel start year matches `01_Setup_Lists!C12` (the informational line in the Data Health block counts bookings outside that year), and check `02_Booking_Register` `Col J` (status), `Col M` (validity `1`/`0`), and `Col N` (duplicate alert).

- **Q: Why does a ranking table end with a note such as "Showing the first 15 of 18 clients"?**
  - **Cause:** More clients (limit `15`), sales owners (limit `10`), or destinations (limit `17`) exist than the table can list.
  - **Fix:** Review the extra names in `07_Calculation_Engine`, or extend the ranking ranges. Until then the Data Health Check counts the overflow as an issue.

- **Q: Why is an invoice or bill valued at `0`?**
  - **Cause:** Its currency code is not in `01_Setup_Lists!F5:F16`, has no value in `H`, or is mistyped.
  - **Fix:** Add or correct the currency code and reference value. The row is counted by Data Health counter 6.

- **Q: Why did all amounts change when I switched the base currency?**
  - **Cause:** That is expected—every amount is now converted into the new base using cross-rates from the reference-value column. Rows that carry a locked per-document rate still use that old rate, so clear or re-enter locked rates after a base change.

- **Q: Why does total Net AR/AP Exposure not equal the sum of AR in the Customer Ranking table?**
  - **Cause:** Net AR/AP Exposure reflects **all open invoices and bills** across the entire register (including prior-year or next-year bookings), whereas the Customer Ranking table evaluates only valid bookings whose travel start year matches `Analysis Year` (`01_Setup_Lists!C12`).
  - **Fix:** This is expected behavior so cash exposure is never hidden across year boundaries.

- **Q: Why isn't a logged customer receipt updating the invoice's collected balance?**
  - **Cause:** The `Invoice ID` in `05_Payment_Register` (`Col D`) does not exactly match `03_Sales_Invoices` (`Col A`)—including stray spaces—or `Col C` was set to `Supplier Payment`.
  - **Fix:** Check `05_Payment_Register` `Col I` for document validation warnings, match the exact `Invoice ID`, and verify `Col C` is set to `Customer Receipt`.

- **Q: Why didn't an older invoice update after I changed a rate in the currency table?**
  - **Cause:** That invoice has a manually locked historical rate in `03_Sales_Invoices` (`Col G`).
  - **Fix:** Only clear `Col G` if you intentionally want that historical transaction to adopt the current rate.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and operator feedback. If you use the browser trial or Excel workbook package, you can ask questions, suggest workflow improvements, report issues, or follow updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement in Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas) or [submit a feature/workflow request](https://github.com/HyVoid/travel-agency-accounting/issues/new?template=toolkit-request.yml)
- **Report a bug or issue:** [Open the bug report form](https://github.com/HyVoid/travel-agency-accounting/issues/new?template=bug-report.yml) *(include your Excel version, affected sheet, and steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates) · [Release notes](https://github.com/HyVoid/travel-agency-accounting/releases)

*Privacy reminder: Share anonymized or synthetic sample data only. Do not publish real client, overseas buyer, local hotel/supplier, employee, traveler (`PAX`), booking, or bank account information in public GitHub Issues or Discussions. For the browser trial demo, avoid entering confidential production data without independently verifying its current privacy and data-handling terms; this README does not claim that browser demo inputs are processed solely on-device or never transmitted.*

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook:** [View Travel Agency & DMC Tour Profitability and Cash Control Workbook in the Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

Related workbooks that support adjacent financial decisions for travel agency founders, DMCs, and cross-border service operators:

- [**rolling-cashflow-forecast**](https://github.com/HyVoid/rolling-cashflow-forecast) — Map out upcoming multi-week cash inflows and supplier payment commitments under changing seasonal assumptions before working-capital crunches hit.
- [**Multi-Currency-Trade-Financial-Analyzer**](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer) — Measure true multi-currency profitability across cross-border operations after foreign-exchange rate shifts.
- [**Personal-Business-Dual-Track-Budget-Manager**](https://github.com/HyVoid/Personal-Business-Dual-Track-Budget-Manager) — Cleanly separate founder personal drawings from company operating cash for disciplined small-agency cash management.
- [**freight-forwarder-job-costing-excel**](https://github.com/HyVoid/freight-forwarder-job-costing-excel) — Apply booking-level multi-currency job costing to ancillary freight, charter, or cross-border logistics operations.
- [**3-statement-financial-forecast**](https://github.com/HyVoid/3-statement-financial-forecast) — Project integrated income statement, balance sheet, and cash flow statements when planning annual agency growth or financing.

---

## License

The documentation and repository assets hosted in this GitHub repository are licensed under the [**Apache License 2.0**](https://www.apache.org/licenses/LICENSE-2.0). See the `LICENSE` file in this repository for the complete license text.

*Scope note: The commercial Excel Workbook Package (including the main `.xlsx` workbook and the companion Sample Data Pack) distributed via Theseus Workshop is provided under the commercial access and usage terms specified on its [product page](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting), rather than this repository's Apache License 2.0.*

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Travel Agency & DMC Tour Profitability and Cash Control Workbook in the Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting) to inspect workbook previews and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore the Journal](https://blog.theseusworkshop.com/) for operational guides on calculation rules, assumptions, and decision trade-offs.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
