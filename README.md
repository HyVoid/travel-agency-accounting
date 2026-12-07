# B2B Travel Agency Accounting Excel Template (.xlsx) — Tour Operator & DMC Financial Tracker

**Microsoft 365 & Excel 2021+** · **Zero VBA Macros** · **Multi-Currency FX** · **21 Built-In Audit Checks** · **Free Core Edition (`$0` / PWYW) + Planned Pro Edition**

Running a fully booked tour calendar while your bank balance still feels tight is one of the most common operational bottlenecks in B2B travel. This **B2B Travel Agency Accounting Excel Template (`.xlsx`)** gives **small and medium travel agencies**, **inbound tour operators**, and **growing DMCs** a structured management-accounting workbook in native Microsoft Excel—combining **per-tour job costing**, **profit per passenger (`PAX`)**, **split B2B customer receivables (AR)**, **local hotel & coach payables (AP)**, **multi-currency FX normalization**, and **real bank cash flow** in one offline file.

Instead of relying on fragile ad-hoc spreadsheets or recurring `\$300–\$500/month` travel ERP subscriptions, you log bookings, invoices, supplier bills, and bank movements in a clean **4-layer, 8-worksheet** model and review tour profitability alongside real cash flow in under 10 minutes a week. Pre-loaded with a realistic sample DMC dataset (**Theseusworkshop vacation**) so you can inspect working dashboards immediately, then clear the sample rows and use it for any destination or currency worldwide (`EUR`, `USD`, `GBP`, `AUD`, `CAD`, `BAM`, etc.).

> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/travel-agency-accounting/) — Explore a representative tour costing, partial B2B deposit, and cash-gap scenario in your browser. This browser experience demonstrates the problem-solving process; it does **not** include the full multi-booking ledger, FX locking, audit engine, or reporting capabilities of the Excel workbook.
>
> **Use the Excel workbench:** [Get the Excel Workbook (.xlsx) on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=travel-agency-accounting-excel-template) — Download the **Permanent Free Core Edition** (`$0` / Pay What You Want, Early-Access v1.0) today. When the optional **Pro Edition** launches, both editions will live side by side on this same page.

---

## Browser Demo vs. Free Core vs. Planned Pro Edition at a Glance

Both Excel editions are built on the same **4-layer, 8-worksheet** calculation engine, data model, and executive dashboard. The **Free Core Edition** solves the complete core commercial decision end-to-end and remains free forever; the **Planned Pro Edition** will add optional day-to-day workflow helpers and expanded reporting views on top of the same core without locking away core profitability or cash flow tracking. The **Browser Demo** is a separate, lightweight trial experience to help you preview the underlying logic before opening Excel.

| Capability / Component | Browser Demo *(Trial Walkthrough)* | Free Core (`.xlsx`) *(Live Now — Early Access)* | Planned Pro Edition (`.xlsx`) *(Planned on Same Page)* |
|---|:---:|:---:|:---:|
| **Best For** | Exploring how tour margin and deposit timing interact before downloading | Running complete tour costing, AR/AP, FX, and cash flow on real bookings at `$0` | Busy SMB teams wanting extra workflow shortcuts and expanded reporting convenience |
| **Privacy & Offline Use** | Web-based preview *(avoid entering confidential production data)* | 100% local offline `.xlsx`; zero VBA macros | 100% local offline `.xlsx`; zero VBA macros |
| **Save & Reuse Work** | Session-only demonstration; no persistent multi-booking ledger | Permanent local workbook; up to 2,000 rows per ledger (expandable) | Permanent local workbook; up to 2,000 rows per ledger (expandable) |
| **Core 8-Sheet Architecture & Dynamic Array Engine** | Simplified representative web logic only | Included | Included |
| **Per-Tour Job Costing & Per-PAX Margin** | Basic single-tour simulation | Included across all FIT & Group bookings | Included + planned quote-to-actual margin variance checks |
| **Split B2B AR & Local Supplier AP Tracking** | Representative partial-deposit preview | Included (append-only `05_Payment_Register` + aging alerts) | Included + planned supplier cut-off calendar & streamlined multi-invoice wire handling |
| **Multi-Currency FX & Historical Rate Locking** | — *(not a multi-currency ledger)* | Included (`01_Setup_Lists` FX table + per-document manual lock) | Included |
| **Dual-Timeline Tour P&L vs. Real Bank Cash Flow + SG&A** | Simplified cash-gap illustration | Included (`06_Operating_Expenses` + `08_Financial_Dashboard`) | Included + planned short-term cash-gap alerts & multi-period/seasonal comparisons |
| **21 Built-In Automated Audit & Validation Checks** | — | Included | Included |
| **Onboarding & Daily Convenience Helpers** | Guided browser inputs | Manual sample-row clearing | Planned onboarding helpers, one-step cleanup templates & data-entry shortcuts |
| **Bundled Sample Data** | Pre-populated illustrative scenario | **Theseusworkshop vacation** realistic DMC dataset | **Theseusworkshop vacation** dataset + planned template presets |
| **Commercial Offer & Access** | Free browser trial (zero install) | `$0` / Pay What You Want — Free forever (Gumroad) | Planned `$59` one-time optional upgrade (same Gumroad page) |

### Access & Delivery Channels

- **Primary Excel Download (Free Core Live Now / Planned Pro on Same Page):** [Download the `.xlsx` Workbook on Gumroad](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=travel-agency-accounting-excel-template) — Enter `$0` for permanent access to the Free Core Edition, or pay what you want to support continuous updates.
- **Interactive Browser Trial (Limited Walkthrough):** [Try the Browser Workflow Demo](https://hyvoid.github.io/travel-agency-accounting/) — Test-drive single-tour costing, partial deposit timing, and cash-gap logic before downloading.
- **Alternative Preview Route (Google Sheets Copy Request):** [Request a free Google Sheets copy via GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) — Leave your email and repository name (`travel-agency-accounting-excel-template`) to inspect the 8-tab layout first. *(Delivery/preview route only—not a separate edition. Google Sheets displays `#NAME?` warnings on native Excel Dynamic Array formulas; download the `.xlsx` file and open it in Microsoft Excel for full automated calculations.)*

> **Compatibility & Scope Notice (Please Read Before Downloading):**
> - **Software Required:** Requires **Microsoft 365, Excel 2021+, Excel 2024, or Microsoft Excel for the Web**. Uses native Dynamic Array formulas (`XLOOKUP`, `FILTER`, `LET`, `UNIQUE`, `SORT`, `SUMIFS`) with **zero VBA macros**. *Not compatible with Google Sheets, Apple Numbers, or legacy Excel 2016/2019.*
> - **Management Accounting Scope:** Built for internal tour job costing, AR/AP control, and cash flow management. It complements—rather than replaces—your country's statutory tax filing software or certified CPA general ledger.

---

## What It Helps You Track

Most growing travel agencies and DMCs need dependable answers to three recurring questions: **Did this tour actually make money? Who owes us—and which supplier must be paid before cut-off? Why is bank cash tight when sales look strong?**

The Excel workbook connects your operational records directly to six automated management controls *(all six are included in the Free Core Edition)*:

| User Question / Operational Problem | What the Workbook Handles | Result or Decision Supported |
|---|---|---|
| **"We sold €15,000, but did we actually keep any profit?"** | **Tour Job Costing & Per-PAX Margin (`02`–`04`, `07`)** — Links every hotel, charter coach, guide, meal, and ticket bill to one `Booking ID`. | Exact **Booking Gross Profit**, **Gross Margin (%)**, and **Revenue / Profit per PAX** per trip. |
| **"Did that overseas buyer wire the 30% deposit or the final balance?"** | **B2B Customer Receivables & Aging (`03_Sales_Invoices`, `05_Payment_Register`)** — Logs split wires and partial deposits without overwriting original invoice amounts. | Real-time **Unpaid AR Balances**, collection rates, and automated **Overdue** customer flags. |
| **"Is the local hotel prepayment due before room release cut-off?"** | **Supplier Payables & Cut-Off Register (`04_Supplier_Bills`, `05_Payment_Register`)** — Ties vendor bills and partial prepayments to each booking and due date. | Clear list of remaining **Unpaid AP Balances** and **Due Soon / Overdue** supplier deadlines. |
| **"Our tours are profitable, so why is the bank balance low?"** | **Real Cash Flow vs. Paper Profit Reconciler (`07`, `08_Financial_Dashboard`)** — Separates invoiced travel-month sales from actual monthly bank receipts and disbursements. | Side-by-side **Monthly Accrual P&L** and **Actual Net Cash Flow** to expose working-capital squeezes early. |
| **"Are office costs quietly eating all our tour margins?"** | **Agency Operating Profit & SG&A Separation (`06_Operating_Expenses`, `08`)** — Tracks rent, payroll, trade shows, and bank fees separately with `Paid` / `Unpaid` cash tags. | True monthly **Operating Profit** and clear visibility into your monthly **PAX breakeven** requirement. |
| **"Which destinations, B2B buyers, and sales reps are worth our time?"** | **Commercial Performance Analytics (`08_Financial_Dashboard`)** — Aggregates margin, volume, and overdue AR across partners and routes. | Side-by-side rankings by **actual net margin** and **collection reliability**—not just top-line sales. |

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

The complete workflow runs natively in the Excel workbook (both Free Core and Planned Pro editions):

1. **Configure Currency, FX Rates & Thresholds (`01_Setup_Lists` — ~2 minutes):** Set your base currency (`EUR`, `USD`, `GBP`, `BAM`, or any local currency), enter reference FX rates, and define your target gross margin (%), loss threshold, overdue warning days, and master dropdown lists (clients, suppliers, destinations, reps).
2. **Log Bookings, Invoices, Bills & Bank Movements (`02`–`06`):** Assign each confirmed FIT or Group trip one unique `Booking ID` in `02_Booking_Register`. Record B2B invoices (`03_Sales_Invoices`) and hotel/coach/guide bills (`04_Supplier_Bills`) under that same `Booking ID`. Whenever a partial deposit or supplier wire hits the bank, append one dated row in `05_Payment_Register`—never overwrite original document figures. Log rent, payroll, and other fixed agency overhead in `06_Operating_Expenses` tagged as `Paid` or `Unpaid`.
3. **Review Automated Profitability, Audit Flags & Dashboard (`07`–`08`):** Open `07_Calculation_Engine` and `08_Financial_Dashboard`—no manual formula dragging required. Immediately spot missing invoices, missing supplier bills, below-target margins, overdue B2B balances, and monthly P&L vs. actual net cash flow.
4. **Run a Calm 10-Minute Weekly Review:** Update the `Analysis Date` (`01_Setup_Lists!C11`) each Monday, review overdue AR and upcoming AP cut-offs, and press `Ctrl + P` on `08_Financial_Dashboard` to export a print-ready one-page landscape PDF report. *(Planned Pro Edition will add optional one-step sample cleanup, cut-off calendar views, and quote-to-actual variance checks to speed up this weekly routine.)*

> **Browser Trial vs. Excel Workbook Workflow Boundary:** You can preview **Step 1 & a simplified slice of Step 2–3** (testing a single tour's revenue, supplier costs, partial deposit timing, and cash gap) in the [GitHub Pages browser trial](https://hyvoid.github.io/travel-agency-accounting/). Multi-booking ledgers, append-only AR/AP settlement tracking, historical FX rate locking, SG&A separation, the 21 audit rules, and executive partner rankings require the **Excel workbook (`.xlsx`)**.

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

3. **The "Calendar Distortion" Mistake:**
   - *In practice:* A single summer group tour can generate a January deposit, a May hotel prepayment, an August departure, and a September balance wire.
   - *Why common tracking fails:* Recording revenue and costs purely by bank date makes peak operating months look distorted and masks which travel seasons actually generate margin.
   - *Workbook fix:* **Dual-timeline attribution** anchors Tour P&L to the **Travel Month** (`yyyy-mm`) while tracking Cash Flow on actual bank settlement dates.

4. **The "Partial Payment Overwrite" Chaos:**
   - *In practice:* An agency invoices €10,000, receives a €4,000 deposit, and manually edits the invoice cell down to €6,000.
   - *Why common tracking fails:* Overwriting original invoice or bill values destroys the payment audit trail whenever bank fees, split wires, or client disputes arise.
   - *Workbook fix:* An **append-only `05_Payment_Register`** preserves original document amounts intact and calculates remaining balances, tolerance settlement, and aging dynamically.

5. **The "Silent FX Leakage":**
   - *In practice:* Quoting a US buyer in `USD`, invoicing in `EUR`, and settling local Balkan suppliers in `BAM` using rough mental conversion quietly erodes margin when exchange rates move.
   - *Why common tracking fails:* Updating a single global FX rate cell in a basic spreadsheet retroactively alters closed historical bookings.
   - *Workbook fix:* **Transaction-level FX normalization** with optional **manually locked historical exchange rates** per invoice or bill, plus automated currency-match checks on payments.

6. **The "Overhead Blind Spot & Top-Buyer Mirage":**
   - *In practice:* A high-volume buyer bringing €150,000 in sales at an 8% margin and paying 60 days late consumes far more working capital than a buyer bringing €80,000 at a 24% margin paid upfront—while office rent and payroll silently erode thin tour margins.
   - *Why common tracking fails:* Blending fixed overhead into ad-hoc tour sheets—or ranking B2B partners solely by gross sales—distorts pricing and credit decisions.
   - *Workbook fix:* Dedicated **Operating Expenses (`06_Operating_Expenses`)** separation ($\text{Operating Profit} = \text{Total Booking Gross Profit} - \text{Operating Expenses}$) paired with side-by-side **Revenue, Margin, and Overdue AR** rankings by destination, buyer, and sales rep.

### Why Understanding Tour Profit & Cash Flow Is Easy — But Applying It Manually Breaks Down

Every tour operator understands that $\text{Profit} = \text{Sales} - \text{Costs}$ and that cash should arrive before hotels are paid. On a single trip, you can check that on the back of an envelope. Once 30+ active bookings, partial wires, multi-currency suppliers, and monthly office overhead overlap, maintaining those rules manually breaks down across six interacting factors:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Split deposits & staggered supplier prepayments** | Editing balance cells directly erases payment history, causing disputes over which wire covered which installment. | Append-only `05_Payment_Register` links every partial receipt or payout to an exact `Invoice ID` or `Bill ID` without modifying original documents. |
| **Multi-currency invoices & local vendor bills** | Updating a global FX rate cell silently shifts last quarter's reported profits; mismatched payment currencies slip through unnoticed. | `01_Setup_Lists` reference rates paired with optional per-document historical FX locks and automated `Currency Mismatch` validation in `05_Payment_Register`. |
| **Fragmented supplier bills per booking** | One unlogged coach or hotel bill makes a break-even tour look artificially profitable until the vendor chases payment weeks later. | `Booking ID` foreign-key validation across `03` & `04`, plus strict diagnostic ordering in `07_Calculation_Engine` (`Missing Customer Invoice` / `Missing Supplier Cost` flagged before margin). |
| **Accrual travel dates vs. actual bank dates** | Mixing January deposits with August travel costs produces misleading monthly P&L reports and hides seasonal cash shortfalls. | Dual-timeline calculation engine groups booking P&L strictly by `Travel Month` while grouping bank inflows/outflows strictly by payment date. |
| **Fixed office overhead (`SG&A`) vs. direct tour costs** | Dropping rent or marketing into tour sheets distorts per-PAX pricing; forgetting unpaid overhead overstates available cash. | Dedicated `06_Operating_Expenses` ledger keeps SG&A out of tour gross margin and deducts only `Paid` expenses from monthly net cash flow. |
| **Growing row counts & manual formula dragging** | Copy-pasting formulas down new rows frequently breaks cell locks, skips rows, or leaves orphan calculations outside summary ranges. | Native Dynamic Array spill formulas (`rows 5–2000`) auto-calculate new entries with `#SPILL!` obstruction alerts and 21 built-in audit checks. |

### Everyday DIY Spreadsheets & Bloated ERPs vs. This Workbook

| Real-World Challenge | Common DIY Spreadsheet / Manual Approach | Bloated Travel ERP Software | How This Workbook Handles It |
|---|---|---|---|
| **Per-tour & per-PAX margin calculation** | Separate tab per tour or manual `SUM` ranges that drift out of sync as bills arrive. | Powerful, but buried inside complex menus requiring weeks of onboarding. | Centralized `Booking ID` job costing in `07_Calculation_Engine` automatically computes Booking Gross Profit, Margin (%), and Profit per PAX. |
| **Monday AR/AP & cut-off review** | Scanning email threads, bank statements, and color-coded cells to guess who is overdue. | Automated, at `\$300–\$500/month` recurring per-seat or platform fees. | Update one `Analysis Date` (`C11`) to refresh `Overdue` and `Due Soon` aging tags across all B2B invoices and supplier bills. |
| **Multi-currency reporting consistency** | Ad-hoc FX formulas that overwrite past periods when rates are refreshed. | Full multi-currency accounting with dedicated finance admin overhead. | Static management FX table with optional manual rate lock per document for stable, auditable internal reporting *(realized FX gain/loss journals remain with your CPA)*. |
| **Data integrity & error catching** | Typos in booking IDs, duplicate entries, or missing supplier bills go unnoticed. | Enforced via rigid enterprise workflows. | **21 built-in automated validation & audit checks** flag duplicates, invalid references, currency mismatches, and incomplete bookings—while keeping data entry flexible in Excel. |
| **Ownership, cost & setup speed** | Free, but costly in hours spent fixing broken formulas. | Vendor lock-in and ongoing monthly subscriptions. | 100% offline `.xlsx` (zero macros); **Free Core Edition** at `$0`/PWYW runs in under 10 minutes, with an optional **Planned `$59` one-time Pro Edition** for added convenience. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **Growing Travel Agency Founders & Boutique DMC Owners:** Operators seeking clear control over per-tour margins, B2B credit exposure, and bank cash flow without committing to `\$300–\$500/month` enterprise ERP software. *(Free Core handles the complete commercial workflow; Planned Pro adds convenience views for higher booking volume.)*
- **Tour Planners & Operations Coordinators:** Teams coordinating multi-day group tours, FIT itineraries, and MICE programs across dozens of local hotels, guides, and transport suppliers who need one reliable `Booking ID` cost tracker.
- **Agency Managers & Part-Time Bookkeepers:** Hands-on managers who want dropdown-driven data entry, built-in error guardrails, and a print-ready weekly executive summary without needing advanced accounting software training.

### Supported Real-World Scenarios

- **Catching Peak-Season Cash Crunches Early:** Filtering overdue B2B client deposits 30 days ahead of summer hotel rooming prepayments so you collect cash before releasing supplier wires.
- **Protecting Multi-Currency Group Tour Margins:** Quoting a 10-day multi-country group tour to an overseas wholesaler in `USD` while settling local hotels and coaches in `EUR` and local currency—linking all supplier bills under one `Booking ID` to verify actual margin against target.
- **Auditing Wholesale Buyers Before Next Season's Contracting:** Comparing B2B buyers side by side on revenue, realized gross margin, and overdue AR to renegotiate rates or deposit terms using hard operational evidence.
- **Tracking Monthly PAX Breakeven:** Comparing monthly tour gross profit against fixed agency overhead (`SG&A`) to see how many paying passengers are needed each month to cover operating costs.

### Out-of-Scope & Operational Boundaries

To avoid surprises, verify that your use case fits these intentional boundaries:

- **Not Statutory Tax or CPA General Ledger Software:** Designed for internal management accounting and operational cash control, not double-entry statutory tax filings, VAT/TOMS government returns, or audited balance sheets.
- **No Live FX Feeds or FX Gain/Loss Journals:** Uses static management FX rates (with per-document manual locks) for stable reporting; realized and unrealized FX gains/losses are not separately journaled.
- **Excel Desktop / Web Requirement:** Relies on modern Excel Dynamic Arrays (`Microsoft 365`, `Excel 2021+`, `Excel 2024`, or `Excel for the Web`). Not supported in Google Sheets, Apple Numbers, or Excel 2016/2019.

---

## Technical Details

Expand any section below to inspect the workbook architecture, formula mechanics, all 21 automated audit rules, operational boundaries, daily SOP, and troubleshooting guide.

<details>
<summary><strong>1. Workbook Architecture, Data Flow & Edition Mapping (4-Layer, 8-Worksheet Design)</strong></summary>

Both the **Free Core Edition** and **Planned Pro Edition** share the exact same 4-layer, 8-worksheet architecture (`66` structured input fields feeding `77` automated output fields across `rows 5–2000` per ledger, expandable anytime). The Planned Pro Edition will build optional helper/reporting views alongside this shared core without altering the underlying 8-tab engine. *(The Browser Demo is a standalone lightweight web illustration and does not run this 8-sheet Excel engine.)*

| Layer & Tab Color | Worksheet | Role in Your Workflow |
|---|---|---|
| **1. Configuration** *(Orange)* | `01_Setup_Lists` | Base currency, FX rates, target margin %, aging thresholds, monthly budgets, and dropdown master lists. |
| **2. Transactions** *(Blue — Input)* | `02_Booking_Register` | Confirmed FIT & Group trips; establishes the central unique `Booking ID` and travel month. |
| **2. Transactions** *(Blue — Input)* | `03_Sales_Invoices` | B2B customer invoices, currency conversion, collected cash, and AR aging status. |
| **2. Transactions** *(Blue — Input)* | `04_Supplier_Bills` | Hotel, coach, guide, meal, and ticket bills linked to `Booking ID`, paid totals, and AP cut-off status. |
| **2. Transactions** *(Blue — Input)* | `05_Payment_Register` | Append-only ledger for every split customer receipt and supplier prepayment (with currency-match validation). |
| **2. Transactions** *(Blue — Input)* | `06_Operating_Expenses` | Fixed agency overhead (rent, payroll, marketing, trade shows) tagged as `Paid` or `Unpaid`. |
| **3. Engine** *(Green — Auto)* | `07_Calculation_Engine` | Zero-touch Dynamic Array engine aggregating per-booking profit, PAX metrics, AR/AP, and 21 diagnostic checks. |
| **4. Reporting** *(Green — Auto)* | `08_Financial_Dashboard` | Executive KPIs, monthly P&L vs. actual net cash flow, and Destination / Buyer / Sales Rep rankings. |

```text
                       01_Setup_Lists (Settings, FX & Master Lists)
                                            |
                                            v
                       02_Booking_Register (Unique Booking ID)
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
                       07_Calculation_Engine (Profitability & 21 Audit Checks)
                                            |
                                            v
                       08_Financial_Dashboard (Executive P&L, Cash Flow & Rankings)
```

</details>

<details>
<summary><strong>2. Core Formula Mechanics & Centralized Global Parameters (<code>01_Setup_Lists</code>)</strong></summary>

Most calculation columns use native Excel **Dynamic Array** formulas (`XLOOKUP`, `FILTER`, `SUMIFS`, `UNIQUE`, `SORT`, `SEQUENCE`, `LET`, `IFS`) entered in row `5` that spill automatically down `rows 5–2000`.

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

- **Diagnostic Evaluation Priority:** To prevent incomplete bookings from displaying misleading margins, `07_Calculation_Engine` evaluates checks in strict order: **(1)** Missing sales invoice $\rightarrow$ **(2)** Missing supplier costs $\rightarrow$ **(3)** Loss-making booking $\rightarrow$ **(4)** Below target gross margin $\rightarrow$ **(5)** Healthy status.

#### Centralized Global Parameters (`01_Setup_Lists`)

| Cell | Parameter | Downstream Impact |
|---|---|---|
| `C5` / `C6` | Base Currency Code & Symbol | Effective FX rates, dashboard labels, and monetary formatting. |
| `C7` / `C8` | Target Margin & Loss Threshold | Automated profitability diagnostic alerts in `07_Calculation_Engine`. |
| `C9` / `C11` | Aging Warning Days & Analysis Date | Dynamic overdue and due-soon alerts on invoices and supplier bills. |
| `C10` | Settlement Tolerance | Handles minor bank wire rounding differences; customer risk flags. |
| `C12` | Reporting Year | Automatically regenerates the Jan–Dec timeline in `08_Financial_Dashboard`. |
| `C13` / `C14` | Monthly Revenue Budget & Profit Target | Monthly budget achievement and operating performance status. |
| `C15` | Excluded Booking Status | Filters cancelled/invalid bookings out of profitability calculations. |
| `C16` / `C17` | Receipt & Payment Type Labels | Links `05_Payment_Register` rows to AR, AP, and monthly cash flow. |
| `F5:I10` | Currency & Reference FX Table | Default currency conversion for transactions without locked FX rates. |

</details>

<details>
<summary><strong>3. All 21 Built-In Automated Validation & Audit Rules</strong></summary>

| # | Ledger Field / Control Area | Validation Rule | Automated Diagnostic Behavior |
|---:|---|---|---|
| 1 | `Booking ID` (Master Register) | Must be 100% unique across `02_Booking_Register`. | Triggers immediate `Duplicate ID` alert in Column `N`. |
| 2 | `Booking Status` | Standardized states (`Confirmed`, `Completed`, `Cancelled`). | Enforced via settings-linked dropdown validation; excluded status filtered out. |
| 3 | `Travel Start & End Dates` | Valid chronological calendar dates. | Flags invalid formats or inverted trip durations. |
| 4 | `Passenger Count (PAX)` | Positive integer representing paying travelers. | Blocks negative or non-numeric entries. |
| 5 | `Sales Invoice` $\rightarrow$ `Booking ID` | Foreign key must exist in `02_Booking_Register`. | Flags `Invalid Booking Reference` in Column `H`. |
| 6 | `Supplier Bill` $\rightarrow$ `Booking ID` | Foreign key must exist in `02_Booking_Register`. | Flags `Invalid Booking Reference` in Column `J`. |
| 7 | `Transaction Currency` | Must match a configured ISO currency code (`EUR`, `USD`, `BAM`, etc.). | Controlled via settings-linked dropdown menu. |
| 8 | `FX Rate Override` | Manual locked rate overrides global table when populated. | Unmapped currency codes return `0` to force review. |
| 9 | `Customer Receipt` $\rightarrow$ `Invoice ID` | Must reference a valid issued B2B Sales Invoice. | Flags `Invalid Document Reference` in Column `I`. |
| 10 | `Supplier Payment` $\rightarrow$ `Bill ID` | Must reference a valid logged Supplier Bill. | Flags `Invalid Document Reference` in Column `I`. |
| 11 | `Settlement Currency Match` | Payment currency must match parent Invoice/Bill currency. | Triggers `Currency Mismatch` audit warning in Column `J`. |
| 12 | `Payment Amount` | All cash receipts and disbursements entered as positive values. | Negative entries trigger audit warning. |
| 13 | `Settlement Balance Tolerance` | Minor bank rounding variances within threshold (`C10`) auto-settle. | Dynamically tags `Settled`, `Partial`, or `Overpaid`. |
| 14 | `Invoice & Bill Due Dates` | Evaluated dynamically against `Analysis Date` (`C11`). | Highlights `Overdue` or `Due Soon` aging alerts. |
| 15 | `Direct Cost Completeness` | Active bookings require linked supplier cost bills. | Diagnoses `Missing Supplier Cost` (inflated margin risk). |
| 16 | `Revenue Completeness` | Active bookings require linked B2B customer invoices. | Diagnoses `Missing Customer Invoice` (unbilled tour risk). |
| 17 | `Gross Margin Threshold` | Checked against target margin (`C7`) and loss floor (`C8`). | Flags `Below Target Margin` or `Loss-Making Booking`. |
| 18 | `Operating Overhead Separation` | SG&A expenses recorded strictly in `06_Operating_Expenses`. | Prevents office overhead from distorting tour gross margin. |
| 19 | `Expense Cash Status` | Tagged explicitly as `Paid` or `Unpaid`. | Only `Paid` expenses deduct from Monthly Net Cash Flow. |
| 20 | `Dynamic Array Spill Zones` | Output areas kept clear of manual edits. | Native Excel `#SPILL!` obstruction protection. |
| 21 | `Default Ledger Capacity` | Pre-configured for `rows 5–2000` per transaction sheet (`66` inputs / `77` outputs). | Expandable consistently up to ~10,000+ rows (recommended $< 50{,}000$ for speed). |

</details>

<details>
<summary><strong>4. Operational Boundaries & Accounting Notes</strong></summary>

- **Identifier Uniqueness:** Automated duplicate checking runs explicitly on `Booking ID`. Maintain sequential unique IDs for `Invoice ID`, `Supplier Bill ID`, `Payment ID`, and `Expense ID`.
- **FX Gains/Losses:** Realized/unrealized FX gains and losses are not separately booked; AR/AP balances report at each parent document's effective exchange rate. Static management FX rates are used (no live API feeds) for stable, auditable reporting.
- **Overpayments & Multi-Invoice Wires:** Overpayments are flagged rather than auto-allocated across invoices. If one wire covers multiple invoices, log separate allocation rows using a shared reference suffix (e.g., `PMT-2026-050-A`, `PMT-2026-050-B`).
- **Customer Credit-Risk Indicator:** Uses an operational collection-rate benchmark (default **50% collection threshold**) alongside outstanding balances—it is a quick management alert, not a formal credit bureau score.
- **Expected Bill Completeness:** The diagnostic engine flags bookings with *zero* recorded supplier bills, but cannot independently know if an additional vendor bill has not yet arrived.

</details>

<details>
<summary><strong>5. Recommended 7-Step Daily SOP, Quick-Lookup Map & Safe Maintenance</strong></summary>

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
6. **Run a 60-Second Pre-Review Audit:** Update `C11` (Analysis Reference Date) in `01_Setup_Lists`, press `F9` if manual calculation is enabled, and check validation columns:
   - `02_Booking_Register` (`Col N`): Zero duplicate Booking IDs.
   - `03_Sales_Invoices` (`Col H`) & `04_Supplier_Bills` (`Col J`): Zero invalid Booking ID references.
   - `05_Payment_Register` (`Cols I & J`): Zero invalid document references or currency mismatches.
   - `07_Calculation_Engine` (`Col P`): Review any missing invoice/cost, low-margin, or loss flags.
7. **Review & Export the Dashboard (`08_Financial_Dashboard`):** Check KPIs, monthly P&L vs. net cash flow, and partner rankings. Press `Ctrl + P` to export the pre-formatted one-page landscape report to PDF.

#### Safe Maintenance & Customization Tips

- **Color Convention:** Enter data **only** in light-blue input columns (`rows 5–2000`). Never type over formula-generated columns or drag formulas down manually.
- **Adding Clients, Suppliers, Destinations or Staff:** Add new entries inside the master-data dictionary (`01_Setup_Lists!K5:R100`) so they appear automatically in dropdowns.
- **Changing Base Currency or Year:** Update `C5` (code), `C6` (symbol), and `H5:H10` (FX rates) to switch reporting currency; update `C12` to roll into a new reporting year.

</details>

<details>
<summary><strong>6. Troubleshooting & Frequently Asked Questions</strong></summary>

- **Q: Why does a formula column show `#SPILL!`?**
  - **Cause:** A stray value, number, or blank space was typed inside the Dynamic Array output area below row `5`.
  - **Fix:** Click the `#SPILL!` cell to inspect Excel's dashed spill outline, clear the obstructing cell(s) below row `5`, and let Excel recalculate automatically.

- **Q: Why isn't a logged customer receipt updating the invoice's collected balance?**
  - **Cause:** The `Invoice ID` in `05_Payment_Register` (`Col D`) does not exactly match `03_Sales_Invoices` (`Col A`), or `Col C` was accidentally set to `Supplier Payment`.
  - **Fix:** Check `05_Payment_Register` `Col I` for document validation warnings, match the exact `Invoice ID`, and verify `Col C` is set to `Customer Receipt`.

- **Q: Why didn't an older invoice update after I changed the FX rate table?**
  - **Cause:** That invoice has a manually locked historical rate in `03_Sales_Invoices` (`Col G`).
  - **Fix:** Only clear `Col G` if you intentionally want that historical transaction to adopt the new current FX rate.

- **Q: Why isn't a newly entered booking showing up on the dashboard?**
  - **Cause:** The booking status (`Col J`) is set to the excluded status (e.g., `Cancelled`), the `Booking ID` is blank/duplicated, or the row is below row `2000`.
  - **Fix:** Check `02_Booking_Register` `Col J` (status), `Col M` (validity `1`/`0`), and `Col N` (duplicate alert).

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and operator feedback across both the **Free Core Edition** and the **Planned Pro Edition**. If you use the workbook, you can ask questions, suggest workflow improvements, report issues, or follow updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement in Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas) or [submit a feature/workflow request](https://github.com/HyVoid/travel-agency-accounting-excel-template/issues/new?template=toolkit-request.yml)
- **Report a bug or issue:** [Open the bug report form](https://github.com/HyVoid/travel-agency-accounting-excel-template/issues/new?template=bug-report.yml) *(include your Excel version, affected sheet, and steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy reminder: Share anonymized or synthetic sample data only. Do not publish real client, overseas buyer, local hotel/supplier, employee, traveler (`PAX`), booking, or bank account information in public GitHub Issues or Discussions. For the browser trial demo, avoid entering confidential production data without independently verifying its current privacy and data-handling terms; this README does not claim that browser demo inputs are processed solely on-device or never transmitted.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [B2B Travel Agency Accounting Excel Template on Theseus Workshop](https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=travel-agency-accounting-excel-template)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

Related workbooks that support adjacent financial decisions for travel agency founders, DMCs, and cross-border service operators:

- [**rolling-cashflow-forecast**](https://github.com/HyVoid/rolling-cashflow-forecast) — Map out upcoming multi-week cash inflows and supplier payment commitments under changing seasonal assumptions before working-capital crunches hit.
- [**Multi-Currency-Trade-Financial-Analyzer**](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer) — Measure true multi-currency profitability across cross-border operations after foreign-exchange rate shifts.
- [**Personal-Business-Dual-Track-Budget-Manager**](https://github.com/HyVoid/Personal-Business-Dual-Track-Budget-Manager) — Cleanly separate founder personal drawings from company operating cash for disciplined small-agency cash management.
- [**freight-forwarder-job-costing-excel**](https://github.com/HyVoid/freight-forwarder-job-costing-excel) — Apply booking-level multi-currency job costing to ancillary freight, charter, or cross-border logistics operations.
- [**3-statement-financial-model-excel**](https://github.com/HyVoid/3-statement-financial-model-excel) — Project integrated income statement, balance sheet, and cash flow statements when planning annual agency growth or financing.

---

## License

The **Free Core Edition** and contents of this repository are licensed under the [**Apache License 2.0**](https://www.apache.org/licenses/LICENSE-2.0) — free for commercial use inside your travel agency or DMC. See the `LICENSE` file in this repository for full terms.

*Scope note: Any future optional paid Pro Edition distributed via Gumroad will be governed by its own commercial workbook license terms rather than this repository's Apache License 2.0.*

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your tour profitability and cash flow planning clearer, smoother, and more rewarding.
