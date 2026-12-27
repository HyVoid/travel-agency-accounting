# B2B Travel Agency Accounting Excel Template (.xlsx) — Tour Operator & DMC Financial Tracker

**Microsoft 365 & Excel 2021+** · **Zero VBA Macros** · **Multi-Currency FX** · **21 Built-In Audit Checks** · **Includes Full Workbook + Separate Sample Data Pack**

Running a fully booked tour calendar while your bank balance still feels tight is one of the most common operational bottlenecks in B2B travel. This **B2B Travel Agency Accounting Excel Template (`.xlsx`)** gives **small and medium travel agencies**, **inbound tour operators**, and **growing DMCs** a structured management-accounting workbook in native Microsoft Excel—combining **per-tour job costing**, **profit per passenger (`PAX`)**, **split B2B customer receivables (AR)**, **local hotel & coach payables (AP)**, **multi-currency FX normalization**, and **real bank cash flow** in one offline package.

Instead of relying on fragile ad-hoc spreadsheets or recurring `$300–$500/month` travel ERP subscriptions, you log bookings, invoices, supplier bills, and bank movements in a clean **4-layer, 8-worksheet** model (`Theseus Vacations Workshop`) configured to recalculate fully on open and align annual KPIs, monthly tables, and partner rankings to the exact same analysis year. Your package also includes a **separate paste-ready Sample Data Pack workbook** containing realistic multi-currency DMC scenarios, deliberate error-trap rows, expected benchmark results, and hands-on test recipes—so you can verify every alert and dashboard calculation before clearing the sample data for your own destination and currency (`EUR`, `USD`, `GBP`, `JPY`, `AUD`, `CAD`, `BAM`, etc.).


> **Demonstration data:** Theseus Vacations Workshop is a fictional sample operator. All customer, supplier, and sales-representative names in the browser demo and sample data are fictional placeholders; any resemblance to actual businesses or people is coincidental. Real place names are used only to make itinerary examples concrete.
> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/travel-agency-accounting/) — Explore a representative tour costing, partial B2B deposit, and cash-gap scenario in your browser. This browser experience demonstrates the problem-solving process; it does **not** include the full multi-booking ledger, year-aligned ranking engine, FX locking, 21 audit checks, or Sample Data Pack included in the Excel package.
>
> **Use the Excel workbench:** [Get the Excel Workbook Package (.xlsx) on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting) — Obtain the complete 8-sheet offline Excel workbook plus the companion paste-ready Sample Data Pack and validation testing workbook.

---

## Browser Trial Experience vs. Excel Workbook Package at a Glance

The browser trial and the Excel workbook package are built around the same tour-costing and cash-flow logic, but they serve distinct purposes. The **Browser Trial Experience** is a lightweight walkthrough for testing how tour margins and deposit timing interact before you open Excel. The **Excel Workbook Package** delivers the complete, single-edition operational workbook—now with unified Analysis-Year filtering across rankings, monthly tables, and annual KPIs, full recalculation on open, and a separate Sample Data Pack for verification and team onboarding.

| Capability / Component | Browser Trial Experience *(GitHub Pages)* | Excel Workbook Package *(Main `.xlsx` + Sample Data Pack `.xlsx`)* |
|---|:---:|:---:|
| **Best For** | Exploring how tour margin and deposit timing interact before purchasing | Running complete tour costing, AR/AP, multi-currency FX, and cash flow offline |
| **Privacy & Offline Use** | Web-based walkthrough *(avoid entering confidential production data)* | 100% local offline `.xlsx` files; zero VBA macros or external connections |
| **Save & Reuse Work** | Session-only demonstration; no persistent multi-booking ledger | Permanent local workbook; up to 2,000 rows per ledger (expandable) |
| **Core 8-Sheet Architecture & Dynamic Array Engine** | Simplified representative web logic only | Included — full 4-layer, 8-sheet model with full recalculation on open |
| **Analysis-Year Alignment (`01_Setup_Lists!C12`)** | — | Included — `07_Calculation_Engine` filters valid bookings by travel start year so rankings, monthly tables, and annual KPIs share one consistent year basis |
| **Per-Tour Job Costing & Per-PAX Margin** | Basic single-tour simulation | Included across all FIT & Group bookings (`On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, `Missing Supplier Cost`) |
| **Split B2B AR & Local Supplier AP Tracking** | Representative partial-deposit preview | Included (append-only `05_Payment_Register`, deposit + balance invoicing, partial payments, `Settled` / `Overdue` / `Due Soon` / `On Track` / `Over-collected` / `Over-paid` statuses) |
| **Multi-Currency FX & Historical Rate Locking** | — *(not a multi-currency ledger)* | Included (`01_Setup_Lists` FX table + per-document manual FX lock; demonstrated with `EUR`, `USD`, and `JPY`) |
| **Dual-Timeline Tour P&L vs. Real Bank Cash Flow + SG&A** | Simplified cash-gap illustration | Included (`06_Operating_Expenses` + `08_Financial_Dashboard` covering budget attainment, operating profit/loss, cash flow, and client credit ratings) |
| **21 Built-In Automated Audit & Validation Checks** | — | Included (duplicate ID, invalid booking/document links, currency mismatch, completeness & margin alerts) |
| **Bundled Sample Data & Verification Suite** | Pre-populated single-tour browser scenario | Baseline sample data pre-loaded in the main workbook **plus** a separate **Sample Data Pack workbook** (27 bookings, 45 invoices, 67 supplier bills, 96 payments, 39 expenses, 8 deliberate trap rows, `Scenario Map`, `Expected Results`, and `Test Recipes`) |
| **Access Route** | [Open Browser Trial](https://hyvoid.github.io/travel-agency-accounting/) | [Get the Excel Workbook Package on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting) |

> **Compatibility & Scope Notice (Please Read Before Downloading):**
> - **Software Required:** Requires **Microsoft 365, Excel 2021+, Excel 2024, or Microsoft Excel for the Web**. Uses native Dynamic Array formulas (`XLOOKUP`, `FILTER`, `LET`, `UNIQUE`, `SORT`, `SUMIFS`) with **zero VBA macros**. *Not compatible with Google Sheets, Apple Numbers, or legacy Excel 2016/2019.*
> - **Management Accounting Scope:** Built for internal tour job costing, AR/AP control, and cash flow management. It complements—rather than replaces—your country's statutory tax filing software or certified CPA general ledger.

---

## What It Helps You Track

Most growing travel agencies and DMCs need dependable answers to three recurring questions: **Did this tour actually make money? Who owes us—and which supplier must be paid before cut-off? Why is bank cash tight when sales look strong?**

The Excel workbook connects your operational records directly to six automated management controls:

| User Question / Operational Problem | What the Workbook Handles | Result or Decision Supported |
|---|---|---|
| **"We sold €15,000, but did we actually keep any profit?"** | **Tour Job Costing & Per-PAX Margin (`02`–`04`, `07`)** — Links every hotel, charter coach, guide, meal, and ticket bill to one `Booking ID`. | Exact **Booking Gross Profit**, **Gross Margin (%)**, **Revenue / Profit per PAX**, and automated order diagnosis (`On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, `Missing Supplier Cost`). |
| **"Did that overseas buyer wire the 30% deposit or the final balance?"** | **B2B Customer Receivables & Aging (`03_Sales_Invoices`, `05_Payment_Register`)** — Logs deposit + balance invoices and split wires without overwriting original invoice amounts. | Real-time **Unpaid AR Balances**, collection rates, client credit ratings, and automated `Settled`, `On Track`, `Due Soon`, `Overdue`, and `Over-collected` statuses. |
| **"Is the local hotel prepayment due before room release cut-off?"** | **Supplier Payables & Cut-Off Register (`04_Supplier_Bills`, `05_Payment_Register`)** — Ties vendor bills and partial prepayments to each booking and due date. | Clear list of remaining **Unpaid AP Balances** and `Due Soon`, `Overdue`, or `Over-paid` supplier alerts. |
| **"Our tours are profitable, so why is the bank balance low?"** | **Real Cash Flow vs. Paper Profit Reconciler (`07`, `08_Financial_Dashboard`)** — Separates invoiced travel-month sales from actual monthly bank receipts and disbursements. | Side-by-side **Monthly Accrual P&L** and **Actual Net Cash Flow** to expose working-capital squeezes early. |
| **"Are office costs quietly eating all our tour margins?"** | **Agency Operating Profit & SG&A Separation (`06_Operating_Expenses`, `08`)** — Tracks rent, payroll, trade shows, and bank fees separately with `Paid` / `Unpaid` cash tags. | True monthly **Operating Profit / Operating Loss**, budget attainment tracking, and visibility into your monthly **PAX breakeven** requirement. |
| **"Which destinations, B2B buyers, and sales reps are worth our time?"** | **Year-Aligned Commercial Analytics (`07`, `08_Financial_Dashboard`)** — Aggregates valid bookings for the selected `Analysis Year` across partners and routes. | Consistent rankings by **actual net margin** and **collection reliability** aligned to the same analysis year as your monthly table and annual KPIs. |

### Concrete Example: Why One "Profit" Number Is Never Enough

Consider an illustrative 20-passenger B2B group tour (`BK-2026-088` — *Sarajevo & Mostar*):

| Transaction Record | Value | Automated Dashboard Output | Calculation | Result |
|---|---:|---|---|---:|
| **Passengers (`PAX`)** | `20` | **Booking Gross Profit** | $8{,}000 - 6{,}200$ *(EUR)* | **€1,800** |
| **B2B Sales Invoice** | **€8,000** | **Gross Margin (%)** | $1{,}800 \div 8{,}000$ | **22.5%** |
| **Land Supplier Bills** | **€6,200** | **Revenue / Profit per PAX** | $8{,}000 \div 20$ / $1{,}800 \div 20$ | **€400 / €90** |
| **Client Deposit Collected** | **€4,000** | **Unpaid Client Balance (AR)** | $8{,}000 - 4{,}000$ | **€4,000** |
| **Supplier Prepayment Paid** | **€3,100** | **Unpaid Supplier Bills (AP)** | $6{,}200 - 3{,}100$ | **€3,100** |

**What this tells you in five seconds:** The tour generated a healthy **22.5% gross margin (€1,800)**, yet you are still waiting on **€4,000** from the overseas buyer while owing **€3,100** to local hotels and coaches. Instead of guessing from your bank balance, you have an immediate operational priority: collect the remaining buyer wire before final supplier cut-off dates hit.

---

## Quick Start Workflow

The complete operational workflow runs natively in the Excel workbook:

1. **Configure Currency, FX Rates, Analysis Year & Thresholds (`01_Setup_Lists` — ~2 minutes):** Set your base currency (`EUR`, `USD`, `GBP`, `BAM`, or any local currency), verify reference FX rates, choose your `Analysis Year` (`C12`) and `Analysis Date` (`C11`), and define your target gross margin (%), loss threshold, overdue warning days, and master dropdown lists (`K5:R100`).
2. **Explore with the Included Sample Data Pack *(Optional Onboarding & QA Step)*:** The main workbook opens with baseline sample data pre-loaded and recalculates automatically on open. To test the full range of multi-currency (`EUR` / `USD` / `JPY`), cross-year, credit-rating, and audit-alert scenarios, paste the ready-made `02`–`06` tabs and master-data list (`K5:R17`) from the companion **Sample Data Pack** workbook and compare outputs against its `Expected Results` and `Test Recipes` tabs.
3. **Log Live Bookings, Invoices, Bills & Bank Movements (`02`–`06`):** Clear the sample input rows and assign each confirmed FIT or Group trip one unique `Booking ID` in `02_Booking_Register`. Record B2B invoices (`03_Sales_Invoices`) and hotel/coach/guide bills (`04_Supplier_Bills`) under that same `Booking ID`. Whenever a partial deposit or supplier wire hits the bank, append one dated row in `05_Payment_Register`—never overwrite original document figures. Log fixed agency overhead in `06_Operating_Expenses` tagged as `Paid` or `Unpaid`.
4. **Run a Calm 10-Minute Weekly Review (`07`–`08`):** Update `Analysis Date` (`01_Setup_Lists!C11`) each Monday. `07_Calculation_Engine` and `08_Financial_Dashboard` update automatically—filtering bookings to your selected `Analysis Year` so rankings, monthly P&L, and annual KPIs match on one basis while flagging missing invoices, missing supplier bills, overdue B2B balances, and upcoming AP cut-offs. Press `Ctrl + P` on `08_Financial_Dashboard` to export a print-ready one-page landscape PDF report.

> **Browser Trial vs. Excel Workbook Workflow Boundary:** You can preview **Step 1 and a simplified slice of Steps 3–4** (testing a single tour's revenue, supplier costs, partial deposit timing, and cash gap) in the [GitHub Pages browser trial](https://hyvoid.github.io/travel-agency-accounting/). Multi-booking ledgers, Analysis-Year filtering, append-only AR/AP settlement tracking, historical FX rate locking, SG&A separation, the 21 audit rules, executive partner rankings, and the Sample Data Pack require the **Excel Workbook Package (`.xlsx`)**.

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
   - *In practice:* Quoting buyers in `USD` or `JPY`, reporting in `EUR`, and settling local suppliers in local currency using rough mental conversion quietly erodes margin when exchange rates move.
   - *Why common tracking fails:* Updating a single global FX rate cell in a basic spreadsheet retroactively alters closed historical bookings.
   - *Workbook fix:* **Transaction-level FX normalization** with optional **manually locked historical exchange rates** per invoice or bill, plus automated currency-match checks on payments.

6. **The "Overhead Blind Spot & Top-Buyer Mirage":**
   - *In practice:* A high-volume buyer bringing €150,000 in sales at an 8% margin and paying 60 days late consumes far more working capital than a buyer bringing €80,000 at a 24% margin paid upfront—while office rent and payroll silently erode thin tour margins.
   - *Why common tracking fails:* Blending fixed overhead into ad-hoc tour sheets—or ranking B2B partners solely by gross sales—distorts pricing and credit decisions.
   - *Workbook fix:* Dedicated **Operating Expenses (`06_Operating_Expenses`)** separation ($\text{Operating Profit} = \text{Total Booking Gross Profit} - \text{Operating Expenses}$) paired with side-by-side **Revenue, Margin, Credit Rating, and Overdue AR** rankings by destination, buyer, and sales rep.

### Why Understanding Tour Profit & Cash Flow Is Easy — But Applying It Manually Breaks Down

Every tour operator understands that $\text{Profit} = \text{Sales} - \text{Costs}$ and that cash should arrive before hotels are paid. On a single trip, you can check that on the back of an envelope. Once 30+ active bookings, partial wires, multi-currency suppliers, cross-year departures, and monthly office overhead overlap, maintaining those rules manually breaks down across six interacting factors:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Split deposits & staggered supplier prepayments** | Editing balance cells directly erases payment history, causing disputes over which wire covered which installment. | Append-only `05_Payment_Register` links every partial receipt or payout to an exact `Invoice ID` or `Bill ID` without modifying original documents. |
| **Multi-currency invoices & local vendor bills** | Updating a global FX rate cell silently shifts last quarter's reported profits; mismatched payment currencies slip through unnoticed. | `01_Setup_Lists` reference rates paired with optional per-document historical FX locks and automated `Currency Mismatch` validation in `05_Payment_Register`. |
| **Cross-year & next-year bookings** | Early next-year bookings leak into current-year partner rankings while monthly tables show only the current year, causing summary totals to conflict. | `07_Calculation_Engine!A5` filters valid bookings strictly to the selected `Analysis Year` (`01_Setup_Lists!C12`) so rankings, monthly P&L, and annual KPIs share one year basis. |
| **Fragmented supplier bills per booking** | One unlogged coach or hotel bill makes a break-even tour look artificially profitable until the vendor chases payment weeks later. | `Booking ID` foreign-key validation across `03` & `04`, plus strict diagnostic ordering in `07_Calculation_Engine` (`Missing Customer Invoice` / `Missing Supplier Cost` flagged before margin). |
| **Fixed office overhead (`SG&A`) vs. direct tour costs** | Dropping rent or marketing into tour sheets distorts per-PAX pricing; forgetting unpaid overhead overstates available cash. | Dedicated `06_Operating_Expenses` ledger keeps SG&A out of tour gross margin and deducts only `Paid` expenses from monthly net cash flow. |
| **Growing row counts & stale recalculations** | Copy-pasting formulas down new rows breaks cell locks or skips rows; cached values go stale when moving files across machines. | Native Dynamic Array spill formulas (`rows 5–2000`) auto-calculate new entries, the workbook forces full recalculation on open, and 21 built-in audit checks catch data errors. |

### Everyday DIY Spreadsheets & Bloated ERPs vs. This Workbook

| Real-World Challenge | Common DIY Spreadsheet / Manual Approach | Bloated Travel ERP Software | How This Workbook Handles It |
|---|---|---|---|
| **Per-tour & per-PAX margin calculation** | Separate tab per tour or manual `SUM` ranges that drift out of sync as bills arrive. | Powerful, but buried inside complex menus requiring weeks of onboarding. | Centralized `Booking ID` job costing in `07_Calculation_Engine` automatically computes Booking Gross Profit, Margin (%), Profit per PAX, and order diagnosis. |
| **Monday AR/AP & cut-off review** | Scanning email threads, bank statements, and color-coded cells to guess who is overdue. | Automated, at `$300–$500/month` recurring per-seat or platform fees. | Update one `Analysis Date` (`C11`) to refresh `Overdue`, `Due Soon`, `On Track`, `Over-collected`, and `Over-paid` tags across all invoices and supplier bills. |
| **Multi-currency reporting consistency** | Ad-hoc FX formulas that overwrite past periods when rates are refreshed. | Full multi-currency accounting with dedicated finance admin overhead. | Static management FX table with optional manual rate lock per document for stable, auditable internal reporting *(realized FX gain/loss journals remain with your CPA)*. |
| **Data integrity & verification before go-live** | Typos in booking IDs, duplicate entries, or missing supplier bills go unnoticed—and there is no benchmark dataset to verify formulas. | Enforced via rigid enterprise workflows. | **21 built-in automated validation & audit checks** plus a separate **Sample Data Pack** with 8 deliberate trap rows, `Expected Results`, and `Test Recipes` so you can verify alerts firsthand. |
| **Ownership, cost & setup speed** | Free, but costly in hours spent fixing broken formulas. | Vendor lock-in and ongoing monthly subscriptions. | One-time purchase, 100% offline `.xlsx` (zero macros) with full recalculation on open—ready to configure in under 10 minutes. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **Growing Travel Agency Founders & Boutique DMC Owners:** Operators seeking clear control over per-tour margins, B2B credit exposure, and bank cash flow without committing to `$300–$500/month` enterprise ERP software.
- **Tour Planners & Operations Coordinators:** Teams coordinating multi-day group tours, FIT itineraries, and MICE programs across dozens of local hotels, guides, and transport suppliers who need one reliable `Booking ID` cost tracker.
- **Agency Managers & Part-Time Bookkeepers:** Hands-on managers who want dropdown-driven data entry, built-in error guardrails, verifiable test scenarios, and a print-ready weekly executive summary without needing complex accounting software training.

### Supported Real-World Scenarios

- **Catching Peak-Season Cash Crunches Early:** Filtering overdue B2B client deposits 30 days ahead of summer hotel rooming prepayments so you collect cash before releasing supplier wires.
- **Protecting Multi-Currency Group Tour Margins:** Quoting overseas wholesalers in `USD` or `JPY` while reporting in `EUR` and settling local hotels and coaches—locking per-document FX rates and tying every bill under one `Booking ID` to verify actual margin against target.
- **Auditing Wholesale Buyers Before Next Season's Contracting:** Comparing B2B buyers side by side on Analysis-Year revenue, realized gross margin, credit rating, and overdue AR to renegotiate rates or deposit terms using hard evidence.
- **Training Staff & Testing Controls Safely:** Loading the separate **Sample Data Pack** (including its 8 trap rows and `Test Recipes`) to train operations or finance staff on spotting duplicate IDs, invalid links, currency mismatches, and missing vendor bills before touching live records.

### Out-of-Scope & Operational Boundaries

To avoid surprises, verify that your use case fits these intentional boundaries:

- **Not Statutory Tax or CPA General Ledger Software:** Designed for internal management accounting and operational cash control, not double-entry statutory tax filings, VAT/TOMS government returns, or audited balance sheets.
- **No Live FX Feeds or FX Gain/Loss Journals:** Uses static management FX rates (with per-document manual locks) for stable reporting; realized and unrealized FX gains/losses are not separately journaled.
- **Excel Desktop / Web Requirement:** Relies on modern Excel Dynamic Arrays (`Microsoft 365`, `Excel 2021+`, `Excel 2024`, or `Excel for the Web`). Not supported in Google Sheets, Apple Numbers, or Excel 2016/2019.

---

## Technical Details

Expand any section below to inspect the workbook architecture, Sample Data Pack specification, formula mechanics, all 21 automated audit rules, operational boundaries, daily SOP, and troubleshooting guide.

<details>
<summary><strong>1. Package Contents & Workbook Architecture (4-Layer, 8-Worksheet Design + Sample Data Pack)</strong></summary>

The Excel Workbook Package contains **two `.xlsx` files**:

1. **Main Operational Workbook (`Theseus Vacations Workshop`):** The 4-layer, 8-worksheet management accounting model (`66` structured input fields feeding `77` automated output fields across `rows 5–2000` per ledger, expandable anytime). Configured to **recalculate fully whenever opened** and delivered pre-loaded with the baseline sample dataset.
2. **Sample Data Pack (Separate `.xlsx` Workbook):** A paste-ready testing, demo, and onboarding dataset designed to match the main workbook's exact input layout (`02`–`06` plus master-data list `01_Setup_Lists!K5:R17`).

*(The GitHub Pages Browser Trial is a standalone lightweight web illustration and does not run this 8-sheet Excel engine.)*

| Layer & Tab Color | Worksheet | Role in Your Workflow |
|---|---|---|
| **1. Configuration** *(Orange)* | `01_Setup_Lists` | Base currency, FX rates, target margin %, aging thresholds, `Analysis Date` (`C11`), `Analysis Year` (`C12`), monthly budgets, and dropdown master lists (`K5:R100`). |
| **2. Transactions** *(Blue — Input)* | `02_Booking_Register` | Confirmed FIT & Group trips; establishes the central unique `Booking ID` and travel month. |
| **2. Transactions** *(Blue — Input)* | `03_Sales_Invoices` | B2B customer invoices, currency conversion, locked FX rates, collected cash, and AR aging status. |
| **2. Transactions** *(Blue — Input)* | `04_Supplier_Bills` | Hotel, coach, guide, meal, and ticket bills linked to `Booking ID`, paid totals, and AP cut-off status. |
| **2. Transactions** *(Blue — Input)* | `05_Payment_Register` | Append-only ledger for every split customer receipt and supplier prepayment (with currency-match validation). |
| **2. Transactions** *(Blue — Input)* | `06_Operating_Expenses` | Fixed agency overhead (rent, payroll, marketing, trade shows) tagged as `Paid` or `Unpaid`. |
| **3. Engine** *(Green — Auto)* | `07_Calculation_Engine` | Zero-touch Dynamic Array engine filtering valid bookings to `Analysis Year` (`C12`) and computing per-booking profit, PAX metrics, AR/AP, and 21 diagnostic checks. |
| **4. Reporting** *(Green — Auto)* | `08_Financial_Dashboard` | Executive KPIs, monthly P&L vs. actual net cash flow, budget attainment, credit ratings, and Destination / Buyer / Sales Rep rankings. |

```text
                       01_Setup_Lists (Settings, FX, Analysis Year & Master Lists)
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
                  07_Calculation_Engine (Analysis-Year Filter, Profit & 21 Audit Checks)
                                                   |
                                                   v
                       08_Financial_Dashboard (Executive P&L, Cash Flow & Rankings)
```

</details>

<details>
<summary><strong>2. Included Sample Data Pack Specification (Separate Workbook)</strong></summary>

The delivered main workbook retains the earlier baseline sample dataset out of the box. Whenever you want to explore comprehensive operational scenarios, verify every validation alert, or train team members, paste the matching columns from the separate **Sample Data Pack** workbook into the main workbook (`01_Setup_Lists!K5:R17` and input tabs `02`–`06`).

#### Dataset Structure & Volume (Fictional DMC Data)
- **Paste-ready input tabs:** Matching columns for `02_Booking_Register`, `03_Sales_Invoices`, `04_Supplier_Bills`, `05_Payment_Register`, and `06_Operating_Expenses`, plus a matching master-data list (`K5:R17`).
- **Transaction volume:** `27` bookings, `45` sales invoices, `67` supplier bills, `96` payments, and `39` operating expenses.
- **Core set:** Realistic B2B DMC business scenarios suitable for walkthroughs, training, and screenshots.
- **Trap set (`8` rows):** Deliberate data-entry errors (duplicate ID, invalid booking or document links, and currency mismatch) designed specifically to verify validation alerts.
- **Supporting reference tabs:**
  - `Scenario Map` — maps specific dataset rows to their business scenarios and triggered alerts.
  - `Expected Results` — reference calculation outputs for both the Core set alone and the Core + Trap set combined.
  - `Test Recipes` — step-by-step "change one input, observe the exact expected output" exercises.

#### Scenarios Demonstrated by the Pack
- **Order Diagnosis:** `On Target`, `Below Target Margin`, `Loss-Making Order`, `Missing Customer Invoice`, and `Missing Supplier Cost`.
- **Receivables & Payables:** `Settled`, `Overdue`, `Due Soon`, `On Track`, `Over-collected`, `Over-paid`, partial payments, and deposit-plus-balance invoicing.
- **Dashboard Dynamics:** `Operating Loss`, `Below Target`, and `On Target` months; budget attainment ranging from `3%` to `183%`; positive and negative monthly net cash flow; and all three client credit ratings.
- **Multi-Currency Handling:** `EUR`, `USD`, and `JPY` transactions—including locked historical FX rates *(all `JPY` records in the pack use per-document locked FX rates)*.
- **Calendar & Status Edge Cases:** Cancelled booking, in-progress cross-year trip, and a next-year booking automatically excluded from the `2026` analysis year.
- **Trap-Set Validation Alerts:** Duplicate `Booking ID`, invalid booking or document links, and settlement currency mismatch.

</details>

<details>
<summary><strong>3. Core Formula Mechanics, Year-Basis Alignment & Global Parameters (<code>01_Setup_Lists</code>)</strong></summary>

Most calculation columns use native Excel **Dynamic Array** formulas (`XLOOKUP`, `FILTER`, `SUMIFS`, `UNIQUE`, `SORT`, `SEQUENCE`, `LET`, `IFS`) entered in row `5` that spill automatically down `rows 5–2000`. The workbook is set to **recalculate fully on open** to prevent stale cached figures across sessions.

- **Unified Analysis-Year Filtering (`07_Calculation_Engine!A5`):**
  - `07_Calculation_Engine!A5` filters `02_Booking_Register` to include **only valid bookings whose travel start year equals the Analysis Year (`01_Setup_Lists!C12`)**.
  - This ensures that partner rankings (Destination, Customer, Salesperson), the monthly performance table, and annual KPIs all evaluate on the exact same analysis-year basis, automatically excluding cancelled bookings and next-year departures from the active year's profitability summary.

- **Currency Conversion & Historical Rate Locking:**
  - If a transaction uses the base currency (`01_Setup_Lists!$C$5`), the effective rate is `1`.
  - If a manual historical exchange rate is populated on an invoice or supplier bill, that locked rate overrides the global FX table so historical reports never shift.
  - Otherwise, the workbook pulls the active reference rate from `01_Setup_Lists!F5:I10`:
    ```excel
    =IF(F5:F10="", "", IF(F5:F10=$C$5, 1, H5:H10))
    ```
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

- **Diagnostic Evaluation Priority:** To prevent incomplete bookings from displaying misleading margins, `07_Calculation_Engine` evaluates checks in strict order: **(1)** `Missing Customer Invoice` $\rightarrow$ **(2)** `Missing Supplier Cost` $\rightarrow$ **(3)** `Loss-Making Order` $\rightarrow$ **(4)** `Below Target Margin` $\rightarrow$ **(5)** `On Target`.

#### Centralized Global Parameters (`01_Setup_Lists`)

| Cell | Parameter | Downstream Impact |
|---|---|---|
| `C5` / `C6` | Base Currency Code & Symbol | Effective FX rates, dashboard labels, and monetary formatting. |
| `C7` / `C8` | Target Margin & Loss Threshold | Automated profitability diagnostic alerts in `07_Calculation_Engine`. |
| `C9` / `C11` | Aging Warning Days & Analysis Date | Dynamic `Overdue` and `Due Soon` alerts on invoices and supplier bills. |
| `C10` | Settlement Tolerance | Handles minor bank wire rounding differences; customer risk flags. |
| `C12` | Analysis Year | Filters `07_Calculation_Engine!A5` and regenerates the Jan–Dec timeline so KPIs, monthly tables, and rankings share one year basis. |
| `C13` / `C14` | Monthly Revenue Budget & Profit Target | Monthly budget attainment and operating performance status (`Operating Loss`, `Below Target`, `On Target`). |
| `C15` | Excluded Booking Status | Filters cancelled/invalid bookings out of profitability calculations. |
| `C16` / `C17` | Receipt & Payment Type Labels | Links `05_Payment_Register` rows to AR, AP, and monthly cash flow. |
| `F5:I10` | Currency & Reference FX Table | Default currency conversion for transactions without locked FX rates *(always review preset rates before entering unlocked foreign-currency rows)*. |

</details>

<details>
<summary><strong>4. All 21 Built-In Automated Validation & Audit Rules</strong></summary>

| # | Ledger Field / Control Area | Validation Rule | Automated Diagnostic Behavior |
|---:|---|---|---|
| 1 | `Booking ID` (Master Register) | Must be 100% unique across `02_Booking_Register`. | Triggers immediate `Duplicate ID` alert in Column `N`. |
| 2 | `Booking Status` | Standardized states (`Confirmed`, `Completed`, `Cancelled`). | Enforced via settings-linked dropdown validation; excluded status filtered out. |
| 3 | `Travel Start & End Dates` | Valid chronological calendar dates; start year checked against `C12`. | Flags invalid formats/inverted durations; excludes non-analysis-year bookings from `07_Calculation_Engine!A5`. |
| 4 | `Passenger Count (PAX)` | Positive integer representing paying travelers. | Blocks negative or non-numeric entries. |
| 5 | `Sales Invoice` $\rightarrow$ `Booking ID` | Foreign key must exist in `02_Booking_Register`. | Flags `Invalid Booking Reference` in Column `H`. |
| 6 | `Supplier Bill` $\rightarrow$ `Booking ID` | Foreign key must exist in `02_Booking_Register`. | Flags `Invalid Booking Reference` in Column `J`. |
| 7 | `Transaction Currency` | Must match a configured ISO currency code (`EUR`, `USD`, `JPY`, `BAM`, etc.). | Controlled via settings-linked dropdown menu. |
| 8 | `FX Rate Override` | Manual locked rate overrides global table when populated. | Unmapped currency codes return `0` to force review. |
| 9 | `Customer Receipt` $\rightarrow$ `Invoice ID` | Must reference a valid issued B2B Sales Invoice. | Flags `Invalid Document Reference` in Column `I`. |
| 10 | `Supplier Payment` $\rightarrow$ `Bill ID` | Must reference a valid logged Supplier Bill. | Flags `Invalid Document Reference` in Column `I`. |
| 11 | `Settlement Currency Match` | Payment currency must match parent Invoice/Bill currency. | Triggers `Currency Mismatch` audit warning in Column `J`. |
| 12 | `Payment Amount` | All cash receipts and disbursements entered as positive values. | Negative entries trigger audit warning. |
| 13 | `Settlement Balance Tolerance` | Minor bank rounding variances within threshold (`C10`) auto-settle. | Dynamically tags `Settled`, `On Track`, `Over-collected`, or `Over-paid`. |
| 14 | `Invoice & Bill Due Dates` | Evaluated dynamically against `Analysis Date` (`C11`). | Highlights `Overdue` or `Due Soon` aging alerts. |
| 15 | `Direct Cost Completeness` | Active bookings require linked supplier cost bills. | Diagnoses `Missing Supplier Cost` (inflated margin risk). |
| 16 | `Revenue Completeness` | Active bookings require linked B2B customer invoices. | Diagnoses `Missing Customer Invoice` (unbilled tour risk). |
| 17 | `Gross Margin Threshold` | Checked against target margin (`C7`) and loss floor (`C8`). | Flags `Below Target Margin`, `Loss-Making Order`, or `On Target`. |
| 18 | `Operating Overhead Separation` | SG&A expenses recorded strictly in `06_Operating_Expenses`. | Prevents office overhead from distorting tour gross margin. |
| 19 | `Expense Cash Status` | Tagged explicitly as `Paid` or `Unpaid`. | Only `Paid` expenses deduct from Monthly Net Cash Flow. |
| 20 | `Dynamic Array Spill Zones` | Output areas kept clear of manual edits; full recalculation enabled on open. | Native Excel `#SPILL!` obstruction protection. |
| 21 | `Default Ledger Capacity` | Pre-configured for `rows 5–2000` per transaction sheet (`66` inputs / `77` outputs). | Expandable consistently up to ~10,000+ rows (recommended $< 50{,}000$ for speed). |

</details>

<details>
<summary><strong>5. Operational Boundaries & Accounting Notes</strong></summary>

- **Net AR/AP Exposure vs. Ranking AR Totals (Year-Basis Scope):** **Net AR/AP Exposure** covers **all open documents** across the full invoice and bill registers regardless of travel year (because cash obligations remain open across year-ends). By contrast, **Customer Rankings, Destination Rankings, Monthly P&L, and Annual KPIs** filter strictly to bookings whose travel start year matches `Analysis Year` (`01_Setup_Lists!C12`). When cross-year or next-year invoices exist, total Net AR Exposure will intentionally differ from the Analysis-Year ranking AR total.
- **Reference FX Table Verification:** Before logging unlocked foreign-currency transactions, review and update your reference FX rates in `01_Setup_Lists!H5:H10` to match your current base currency. *(All `JPY` records in the companion Sample Data Pack use explicit per-document locked FX rates so they remain unaffected by preset table rates.)*
- **Identifier Uniqueness:** Automated duplicate checking runs explicitly on `Booking ID`. Maintain sequential unique IDs for `Invoice ID`, `Supplier Bill ID`, `Payment ID`, and `Expense ID`.
- **FX Gains/Losses:** Realized/unrealized FX gains and losses are not separately booked; AR/AP balances report at each parent document's effective exchange rate. Static management FX rates are used (no live API feeds) for stable, auditable reporting.
- **Overpayments & Multi-Invoice Wires:** Over-collections and overpayments (`Over-collected`, `Over-paid`) are flagged rather than auto-allocated across documents. If one wire covers multiple invoices, log separate allocation rows using a shared reference suffix (e.g., `PMT-2026-050-A`, `PMT-2026-050-B`).
- **Customer Credit-Risk Indicator:** Classifies buyers into three operational credit-rating tiers using a collection-rate benchmark (default **50% collection threshold**) alongside outstanding balances—it is a quick management alert, not a formal credit bureau score.
- **Expected Bill Completeness:** The diagnostic engine flags bookings with *zero* recorded supplier bills, but cannot independently know if an additional vendor bill has not yet arrived.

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
| What is our monthly operating profit? | `08_Financial_Dashboard` | Monthly Operating Performance table |
| How much real cash entered/left the bank? | `08_Financial_Dashboard` | Monthly Actual Net Cash Flow (`Col K`) |
| Which destinations, buyers, or reps perform best? | `08_Financial_Dashboard` | Destination, Customer & Salesperson tables |

#### Recommended 7-Step Standard Operating Procedure (SOP)

1. **Register the Booking (`02_Booking_Register`):** When a B2B client confirms a trip, enter a unique `Booking ID`, type (`FIT`/`Group`), customer, destination, travel dates, PAX count, salesperson, and status.
2. **Issue & Log Customer Invoices (`03_Sales_Invoices`):** Enter the `Invoice ID`, linked `Booking ID`, invoice/due dates, currency, amount, and optional locked FX rate. *(Never treat an invoice as collected cash.)*
3. **Log Local Supplier Bills (`04_Supplier_Bills`):** Enter each hotel, coach, guide, meal, or ticket bill linked to the same `Booking ID` with supplier name, cost category, due date, currency, and amount.
4. **Record Split Receipts & Payouts (`05_Payment_Register`):** Whenever money moves in or out of your bank, add a new row (`Customer Receipt` or `Supplier Payment`) linked to the exact `Invoice ID` or `Bill ID`. **Never overwrite original invoice or bill amounts.**
5. **Log Monthly Overhead (`06_Operating_Expenses`):** Record rent, payroll, marketing, and trade shows separately from tour costs, marking each as `Paid` or `Unpaid`.
6. **Run a 60-Second Pre-Review Audit:** Update `C11` (`Analysis Date`) in `01_Setup_Lists`, confirm `C12` (`Analysis Year`), and check validation columns:
   - `02_Booking_Register` (`Col N`): Zero duplicate Booking IDs.
   - `03_Sales_Invoices` (`Col H`) & `04_Supplier_Bills` (`Col J`): Zero invalid Booking ID references.
   - `05_Payment_Register` (`Cols I & J`): Zero invalid document references or currency mismatches.
   - `07_Calculation_Engine` (`Col P`): Review any `Missing Customer Invoice`, `Missing Supplier Cost`, `Below Target Margin`, or `Loss-Making Order` flags.
7. **Review & Export the Dashboard (`08_Financial_Dashboard`):** Check KPIs, monthly P&L vs. net cash flow, credit ratings, and partner rankings. Press `Ctrl + P` to export the pre-formatted one-page landscape report to PDF.

#### Safe Maintenance & Customization Tips

- **Color Convention:** Enter data **only** in light-blue input columns (`rows 5–2000`). Never type over formula-generated columns or drag formulas down manually.
- **Adding Clients, Suppliers, Destinations or Staff:** Add new entries inside the master-data dictionary (`01_Setup_Lists!K5:R100`) so they appear automatically in dropdowns.
- **Changing Base Currency or Analysis Year:** Update `C5` (code), `C6` (symbol), and `H5:H10` (FX rates) to switch reporting currency; update `C12` to roll KPIs, monthly tables, and rankings into a new reporting year.

</details>

<details>
<summary><strong>7. Troubleshooting & Frequently Asked Questions</strong></summary>

- **Q: Why does a formula column show `#SPILL!`?**
  - **Cause:** A stray value, number, or blank space was typed inside the Dynamic Array output area below row `5`.
  - **Fix:** Click the `#SPILL!` cell to inspect Excel's dashed spill outline, clear the obstructing cell(s) below row `5`, and let Excel recalculate automatically.

- **Q: Why isn't a newly entered booking showing up on `07_Calculation_Engine` or `08_Financial_Dashboard`?**
  - **Cause:** The booking's travel start year does not match `Analysis Year` (`01_Setup_Lists!C12`), its status (`Col J`) is set to the excluded status (e.g., `Cancelled`), the `Booking ID` is blank/duplicated, or the row is below row `2000`.
  - **Fix:** Confirm the travel start year matches `01_Setup_Lists!C12`, and check `02_Booking_Register` `Col J` (status), `Col M` (validity `1`/`0`), and `Col N` (duplicate alert).

- **Q: Why does total Net AR Exposure not equal the sum of AR in the Customer Ranking table?**
  - **Cause:** Net AR/AP Exposure reflects **all open invoices and bills** across the entire register (including prior-year or next-year bookings), whereas the Customer Ranking table evaluates only valid bookings whose travel start year matches `Analysis Year` (`01_Setup_Lists!C12`).
  - **Fix:** This is expected behavior so cash exposure is never hidden across year boundaries.

- **Q: Why isn't a logged customer receipt updating the invoice's collected balance?**
  - **Cause:** The `Invoice ID` in `05_Payment_Register` (`Col D`) does not exactly match `03_Sales_Invoices` (`Col A`), or `Col C` was accidentally set to `Supplier Payment`.
  - **Fix:** Check `05_Payment_Register` `Col I` for document validation warnings, match the exact `Invoice ID`, and verify `Col C` is set to `Customer Receipt`.

- **Q: Why didn't an older invoice update after I changed the FX rate table?**
  - **Cause:** That invoice has a manually locked historical rate in `03_Sales_Invoices` (`Col G`).
  - **Fix:** Only clear `Col G` if you intentionally want that historical transaction to adopt the new current FX rate.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and operator feedback. If you use the browser trial or Excel workbook package, you can ask questions, suggest workflow improvements, report issues, or follow updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement in Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas) or [submit a feature/workflow request](https://github.com/HyVoid/travel-agency-accounting/issues/new?template=toolkit-request.yml)
- **Report a bug or issue:** [Open the bug report form](https://github.com/HyVoid/travel-agency-accounting/issues/new?template=bug-report.yml) *(include your Excel version, affected sheet, and steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy reminder: Share anonymized or synthetic sample data only. Do not publish real client, overseas buyer, local hotel/supplier, employee, traveler (`PAX`), booking, or bank account information in public GitHub Issues or Discussions. For the browser trial demo, avoid entering confidential production data without independently verifying its current privacy and data-handling terms; this README does not claim that browser demo inputs are processed solely on-device or never transmitted.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [B2B Travel Agency Accounting Excel Template on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=product_purchase&utm_content=travel-agency-accounting)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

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

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your tour profitability and cash flow planning clearer, smoother, and more rewarding.
