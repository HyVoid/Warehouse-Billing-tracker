# Warehouse Billing Excel Template & 3PL Invoicing System (Storage, Handling & Freight Statement Workbook)

<img width="1402" height="790" alt="Warehouse Billing & 3PL Invoicing Dashboard" src="https://github.com/user-attachments/assets/b73edba8-2477-4a96-8b3b-579af1c883c1" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-lightgrey.svg)](LICENSE)
[![Excel](https://img.shields.io/badge/Microsoft%20Excel-365%20%7C%202024-217346)](https://github.com/HyVoid/3PL-logistics-invoicing-tracker#technical-details)
[![No VBA](https://img.shields.io/badge/VBA-None-2251FF)](https://github.com/HyVoid/3PL-logistics-invoicing-tracker#technical-details)

A focused **Warehouse Billing Excel Template and 3PL Invoicing Workbook (`.xlsx`)** built for 3PL providers, fulfillment centers, warehouse operations managers, logistics finance teams, and independent storage facility owners. It turns daily operational receiving, storage, pick-and-pack labor, and transport logs into automated **biweekly (or monthly) customer billing summaries** and **printable single-page customer statements**—using centralized rate cards, tiered pallet space rules, minimum billable hour thresholds, and two-stage Data Health and Invoice Health diagnostics, with no VBA macros or heavyweight WMS software.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/3PL-logistics-invoicing-tracker/) — Explore a representative warehouse billing and 3PL rate-card workflow in your browser to see how storage tiers, handling minimums, and billing cycles interact. This browser trial demonstrates the problem-solving process; it does not include the full offline Excel workbook, multi-cycle operational ledger capacity, or printable PDF statement workflow.

**Use the Excel workbench:** [Get the Warehouse Billing & 3PL Invoicing Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/liwdi?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=warehouse-billing-control) — Run recurring daily operations logging and biweekly customer billing locally on your own client rate cards and shipment records while keeping commercial data offline.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience that demonstrates how daily warehouse records translate into tiered storage, handling, and transport charges before you adopt the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline operational billing tool connecting centralized settings, the daily operations engine, biweekly customer-period summaries, and print-ready single-page billing statements.

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring 3PL rate-card logic and tiered storage/handling billing on sample records | Running ongoing daily warehouse logging, biweekly reconciliation, and customer invoicing locally |
| **Access & Format** | Free browser walkthrough (no installation or account required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://www.theseusworkshop.com/l/liwdi?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=warehouse-billing-control)) |
| **Privacy & Offline Use** | Runs in a web browser; use synthetic test figures only | Runs fully offline on your local computer; client accounts, rate cards, and shipment logs stay in your own files |
| **Save & Multi-Cycle Archiving** | Session-based trial only | Maintain ongoing operational logs locally (recommended up to ~100,000 rows per workbook) and archive annually |
| **Centralized 3PL Rate Cards & Cycle Rules** | Representative parameter view | Dedicated `System Settings & Assumptions` sheet governing cycle anchors, daily storage rates, labor minimums, pallet tiers, and transport fees |
| **Daily Warehouse Operations & Charge Engine** | Sample operational preview | Dynamic-array `Warehouse Operations & Billing Engine` calculating prorated storage days, billed pallet blocks, handling, and transport charges |
| **Two-Stage Data & Invoice Health Diagnostics** | Basic status view | Explicit **Data Health** (input-level gaps) and **Invoice Health** (billing-output verification) checks |
| **Biweekly Customer-Period Aggregation** | Simplified summary view | Automated `Biweekly Billing Summary` grouping storage, handling, and freight totals by customer and billing period |
| **Printable Customer Billing Statements** | — | Selector-driven `Single-Page Billing Statement` formatted for direct Print or PDF export |
| **Formula Transparency & Macro-Free Design** | Fixed web interface | Inspectable native modern Excel formulas (`MAP`, `LAMBDA`, `UNIQUE`, `FILTER`); zero VBA macros |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://www.theseusworkshop.com/l/liwdi?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=warehouse-billing-control).*

---

## What It Helps You Track

3PL billing breaks down when daily warehouse logs, client storage tiers, and finance invoices live in separate spreadsheets. This workbook connects physical warehouse activity directly to auditable customer charges across five recurring bottlenecks:

| User Question / Logistics Billing Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **How do we convert physical pallet counts into contracted storage billing tiers?** | Applies centralized pallet-tier rounding rules (e.g., 10-pallet block thresholds where 12 physical pallets bill as 20 pallet spaces) alongside receiving and dispatch dates. | Captures contracted **warehouse storage fee** revenue accurately without manual tier lookups. |
| **How do we track pick-and-pack labor hours and minimum billable thresholds?** | Evaluates logged handling labor hours against configured minimum billable hour floors and hourly rates inside `Warehouse Operations & Billing Engine`. | Reduces unbilled labor leakage and links direct handling effort cleanly to each client account. |
| **How do we group daily receiving, handling, and freight logs into biweekly cycles?** | Maps daily operational dates to fixed biweekly (or monthly) periods from a configurable cycle anchor date and aggregates totals in `Biweekly Billing Summary`. | Speeds up period-end reconciliation and keeps customer-period totals aligned across operations and finance. |
| **How do we know whether a blank or unusual invoice is missing data or zero activity?** | Separates source-level **Data Health** checks (missing dispatch dates, SKU anomalies, undefined transport markers) from output-level **Invoice Health** checks. | Prevents premature client billing and eliminates blind formula troubleshooting at cycle close. |
| **How do we turn raw operational rows into a clean customer-ready invoice?** | Filters validated operational line items by selected customer and billing period into a formatted `Single-Page Billing Statement`. | Generates a consistent, traceable statement ready for internal review and Print / PDF export. |

---

## Quick Start Workflow

Once configured, the workbook follows a low-maintenance recurring routine: **set the rules once, record daily work, review health diagnostics, and bill the customer**.

### Step 1: Configure Rate Cards & Billing-Cycle Rules (`System Settings & Assumptions`)
Open `System Settings & Assumptions` to centralize your commercial billing terms:
- Set your **billing-cycle anchor date** (e.g., biweekly or monthly cadence).
- Define **daily pallet storage rates**, **pallet space billing tiers** (e.g., 10-pallet block minimums), **pick-and-pack hourly labor rates**, **minimum billable work hours**, and **freight transport activation fees**.

### Step 2: Log Daily Warehouse Activity (`Warehouse Operations & Billing Engine`)
Enter everyday fulfillment activity in the designated operational input columns—inbound receiving dates, dispatch dates, customer account, physical pallet counts, actual handling labor hours, and transport status markers. Dynamic-array formulas calculate storage duration, billed pallet tiers, handling totals, and transport charges automatically while flagging missing inputs in the **Data Health** column.

### Step 3: Reconcile Biweekly Customer Summaries (`Biweekly Billing Summary`)

<img width="1920" height="790" alt="Biweekly Billing Summary View" src="https://github.com/user-attachments/assets/3bb40b05-5f3c-4e7d-8dd6-7be3fbee401c" />

Before closing a billing cycle, switch to `Biweekly Billing Summary` to review aggregated storage, material handling, and freight transport charges grouped by customer and billing period. Clear any **Data Health** warnings (such as missing dispatch dates or undefined transport markers) before issuing statements.

### Step 4: Verify Invoice Health & Export Customer Statements (`Single-Page Billing Statement`)
Select a customer account and billing period on `Single-Page Billing Statement`, confirm that **Invoice Health** displays a valid billing state, review the itemized charges, and print or export directly to PDF.

> **Browser Demo vs. Full Excel Scope:** You can test how rate-card parameters and operational inputs calculate storage, handling, and transport charges in the [Interactive Browser Trial Experience](https://hyvoid.github.io/3PL-logistics-invoicing-tracker/). Maintaining persistent daily logs (up to ~100,000 rows), auditing multi-client biweekly summaries, and exporting PDF customer statements require the [Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/liwdi?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=warehouse-billing-control).

---

## The Business Logic & Methodology

### The Industry Logic Behind 3PL Warehouse Billing (and 4 Costly Blind Spots)

> **Core Principle:** Accurate 3PL billing requires **decoupling physical warehouse operations from commercial pricing rules**—staff should record objective operational facts (dates, pallets, labor hours, transport flags), while a centralized billing engine translates those facts into contracted financial units and verifies data health before any invoice leaves the building.

Fulfillment centers and independent storage operators repeatedly lose margin or face client invoice disputes because of four recurring blind spots:

#### 1. The "Flat Unit Counting" Blind Spot (Missing Contracted Space Tiers)
- **What happens in practice:** A facility bills storage strictly on a 1:1 physical pallet count—charging a client for 12 pallets even when the warehouse SLA specifies 10-pallet block increments.
- **Why the common approach fails:** Ad-hoc spreadsheets calculate $\text{Pallets} \times \text{Days} \times \text{Rate}$ directly without applying contractual rounding tiers or minimum space commitments.
- **The consequence:** The warehouse absorbs wasted rack capacity and leaves contracted storage revenue unbilled cycle after cycle.
- **How this workbook addresses it:** `System Settings & Assumptions` centralizes pallet-tier logic so physical counts convert automatically into billable space tiers (e.g., 12 physical pallets $\rightarrow$ 20 billed spaces) across all records.

#### 2. The "Unbilled Micro-Labor" Blind Spot (Ignoring Activity-Based Minimums)
- **What happens in practice:** Warehouse staff spend 15–20 minutes on small pick-and-pack tasks, cross-docking, or special repalletizing, and those fractional hours either go unrecorded or bill at tiny amounts that fail to cover setup overhead.
- **Why the common approach fails:** Flat monthly retainers or unfloored hourly logs fail to apply Activity-Based Costing (ABC) with minimum billable labor thresholds.
- **The consequence:** High-touch, low-volume accounts quietly erode warehouse labor margins.
- **How this workbook addresses it:** The billing engine evaluates actual handling hours against centralized minimum billable hour thresholds and hourly rates, tying direct labor recovery cleanly to each client activity row.

#### 3. The "Mixed Operations & Finance Sheet" Blind Spot
- **What happens in practice:** Warehouse floor leads and finance staff edit the same manual billing workbook—copying rate formulas down every two weeks and typing ad-hoc overrides directly into summary tabs.
- **Why the common approach fails:** Mixing raw activity entry with hard-coded rates causes rate updates to miss older rows and makes invoice totals impossible to trace back to specific receiving or dispatch dates.
- **The consequence:** End-of-month reconciliation turns into hours of manual checking, and clients question invoice line items that cannot be audited cleanly.
- **How this workbook addresses it:** The workbook enforces a **Single Source of Truth** with centralized parameters: operations record facts once in the input area, while calculation, summary, and statement views pull dynamically from that source.

#### 4. The "Blank Invoice Mystery" Blind Spot (No Separation Between Input Gaps and Output Errors)
- **What happens in practice:** Finance selects a customer and billing period to generate a statement, and either a charge appears as $\$0$ or an expected shipment is missing.
- **Why the common approach fails:** Standard spreadsheets do not distinguish between a genuinely inactive period, a broken lookup formula, and an incomplete operational row (such as a missing dispatch date or undefined transport marker).
- **The consequence:** Teams either delay billing while hunting through formulas or send incomplete invoices that trigger credit memos and slow down collections (DSO).
- **How this workbook addresses it:** Two-stage diagnostics separate **"Can I trust the operational record?"** (**Data Health**) from **"Is this customer statement complete and valid?"** (**Invoice Health**) before PDF export.

---

### Why Understanding 3PL Billing Rules Is Easy — But Applying Them Yourself Breaks Down

Individually, multiplying storage days by a daily rate or summing hourly labor is simple. Running a multi-client 3PL billing sheet reliably across biweekly cycles breaks down because six operational variables constantly interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Biweekly Cycle Anchor Alignment** | Manually assigning receiving and dispatch dates into 14-day periods causes off-by-one cycle errors and double-billed or skipped days at period boundaries. | Maps operational dates systematically from a centralized cycle anchor date in `System Settings & Assumptions`. |
| **Pallet Space Tier Rounding** | Hard-coded `ROUNDUP` or nested `IF` formulas copied across thousands of rows break or drift out of sync whenever a tier threshold changes. | Evaluates physical pallet counts dynamically against centralized billing-tier rules using `MAP()` and `LAMBDA()`. |
| **Handling Minimums & Freight Triggers** | Applying minimum billable hours and conditional transport activation fees manually leads to inconsistent line calculations across operators. | Standardizes handling floors and freight activation logic inside the dynamic-array billing engine. |
| **Growing Daily Operational Logs** | Dragging formulas down every morning or week introduces skipped rows, partial ranges in summary `SUMIFS`, and broken print areas. | Uses modern Excel dynamic arrays (`MAP`, `LAMBDA`, `UNIQUE`, `FILTER`) so calculated charges and period lists expand automatically as rows are added. |
| **Missing Dates & Incomplete Floor Entries** | An empty dispatch date or undefined transport marker silently produces negative storage days, `#VALUE!` errors, or understated revenue. | Surfaces incomplete or inconsistent rows immediately through the **Data Health** validation layer. |
| **Multi-Client Statement Extraction** | Filtering raw logs manually and copying rows into separate Word or Excel invoice templates risks exposing one client's lines on another client's bill. | Uses dynamic `FILTER()` extraction on `Single-Page Billing Statement` paired with an explicit **Invoice Health** status check. |

---

### Everyday DIY Spreadsheets vs. This Workbook

An experienced logistics analyst can build a custom billing spreadsheet from scratch given enough setup time. The practical difference is how consistently the workflow separates operations from pricing and catches errors before statements go out:

| Real-World Challenge | Common DIY / Manual Spreadsheet Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Updating Rate Cards & Thresholds** | Searching multiple tabs and manually copying revised storage, labor, or freight formulas down operational rows. | Centralizes commercial assumptions in `System Settings & Assumptions` so updates flow automatically across calculations. |
| **Contracted Pallet Tier Billing** | Counting pallets 1:1 or manually adjusting invoice totals at period close to match block-tier SLAs. | Converts physical pallets into billable space tiers automatically according to configured tier parameters. |
| **End-of-Period Reconciliation** | Manually scanning hundreds of rows to figure out why a customer total looks low or blank. | Provides explicit two-stage **Data Health** and **Invoice Health** diagnostics alongside `Biweekly Billing Summary`. |
| **Customer Statement Generation** | Manually filtering tables, copying lines into a separate invoice file, and reformatting print layouts each cycle. | Generates a selector-driven `Single-Page Billing Statement` ready for Print / PDF export—while keeping contract review, credit approval, and payment collection firmly under your team's control. |

---

## Who Uses It & Supported Scenarios

### Intended Users
- **3PL & Fulfillment Center Operators:** Track multi-client inbound receiving, pick-and-pack labor, cross-docking, and pallet storage on strict biweekly or monthly billing schedules without adopting enterprise WMS billing modules.
- **Warehouse Operations Managers:** Standardize daily floor logging so actual handling labor hours and pallet footprints translate transparently into verifiable client charges.
- **Logistics Finance & Billing Teams:** Reconcile biweekly operational activity cleanly before invoicing, separating missing operational records from billing-output issues.
- **Independent Storage Facility Owners:** Bill clients accurately based on storage duration, physical pallet footprint, and minimum space block tiers.

### Supported Scenarios
- **Biweekly or Monthly 3PL Client Invoicing:** Grouping daily storage, handling, and freight events into standardized customer-period summaries and printable PDF statements.
- **Tiered Pallet Space & Minimum Labor Recovery:** Applying contracted block-space rounding and minimum billable labor hour floors consistently across client logs.
- **Pre-Invoice Data Hygiene Audits:** Catching missing dispatch dates, SKU anomalies, and unflagged transport entries before statements are sent to customers.

### Scope Boundaries & Limitations
This workbook is a **focused operational billing-control and statement-generation tool** in Microsoft Excel. Out of the box, it is **not** intended to replace:
- A full Warehouse Management System (WMS) with barcode scanning, bin-location management, or pick-path routing.
- Real-time inventory management software or multi-warehouse order allocation engines.
- Statutory accounting software, accounts-receivable aging ledgers, CRM platforms, payment collection gateways, or general ERPs.
- Contract validation (the workbook calculates charges strictly according to the commercial rules you configure; verifying contract alignment remains your team's responsibility).
- **Excel Compatibility & Volume Limits:** Relies on modern Excel dynamic-array and lambda functions (`MAP`, `LAMBDA`, `UNIQUE`, `FILTER`). Requires **Microsoft 365**, **Excel 2024**, or **Excel for the Web** (Excel 2013, Excel 2016, Excel 2019, and perpetual Excel 2021 without `MAP`/`LAMBDA` support are not compatible). For responsive performance, keep operational logs below approximately **100,000 rows per workbook** and archive older periods annually.

---

## Technical Details

<details>
<summary><strong>For technical reviewers, Excel practitioners, and logistics analysts — expand to inspect the core workflow, design principles, operating cycle, maintenance rules, and compatibility details.</strong></summary>

### Core Workflow & Module Flow

```text
SYSTEM SETTINGS & ASSUMPTIONS
      │
      ▼
Warehouse Operations & Billing Engine
      │
      ▼
Data Health Check (Input-Level Validation)
      │
      ▼
Automatic Charge Calculation (Storage + Handling + Freight)
      │
      ▼
Biweekly Billing Period Grouping
      │
      ▼
Biweekly Billing Summary (Customer + Period Totals)
      │
      ▼
Invoice Health Check (Output-Level Validation)
      │
      ▼
Single-Page Billing Statement
      │
      ▼
Print / Export to PDF
```

### Architecture & Design Principles

1. **Single Source of Truth:** Operational facts (dates, customer IDs, pallets, labor hours, transport flags) are recorded once in the operational log. Summary dashboards and customer statements derive dynamically from that source for complete traceability.
2. **Centralized Commercial Parameters:** Storage rates, pallet tier increments, hourly handling rates, minimum billable hours, transport fees, and billing-cycle anchors live in `System Settings & Assumptions` rather than being scattered across formulas.
3. **Two-Stage Calculation + Diagnosis:** Separates **"What is the charge?"** from **"Can I trust the input and output?"**—using **Data Health** for source-level completeness and **Invoice Health** for statement-level billing readiness.
4. **Macro-Free Dynamic Arrays:** Built entirely on native modern Excel functions (`MAP`, `LAMBDA`, `UNIQUE`, `FILTER`) with zero VBA macros or external add-ins.

### Typical Operating Cycle

#### Initial Setup
1. Open the workbook and review `System Settings & Assumptions`.
2. Enter your applicable daily storage rates, pallet space billing tiers, pick-and-pack hourly rates, minimum billable hours, transport activation fees, and billing-cycle anchor date.

#### Daily Operations
1. Append new warehouse activity rows to the operational log in `Warehouse Operations & Billing Engine`.
2. Record receiving and dispatch dates, physical pallet counts, handling labor hours, and transport markers.
3. Review **Data Health** flags to resolve missing dates or incomplete fields immediately.

#### Biweekly (or Monthly) Billing Close
1. Open `Biweekly Billing Summary` and review customer-period totals.
2. Switch to `Single-Page Billing Statement` and select the target customer and billing period.
3. Confirm **Invoice Health** reports a valid billing state.
4. Review the extracted line items and Print or export directly to PDF.

### Maintenance Rules & Dynamic-Array Hygiene
- Update only the designated operational input columns and centralized settings; never overwrite formula-generated calculation columns manually.
- Keep the dynamic-array spill area in the operational sheet unobstructed so formulas automatically expand into newly appended rows (blocking cells trigger `#SPILL!` errors).
- Keep dispatch dates current and resolve Data Health warnings prior to billing close.
- Archive closed historical data into separate annual workbooks if operational logs approach ~100,000 rows.

### Software Compatibility
- **Required:** **Microsoft 365**, **Excel 2024**, or **Excel for the Web** supporting dynamic-array and lambda functions (`MAP`, `LAMBDA`, `UNIQUE`, `FILTER`).
- **Not supported:** Excel 2013, Excel 2016, Excel 2019, perpetual Excel 2021 (which does not natively support `MAP` or `LAMBDA`), or third-party spreadsheet software lacking equivalent dynamic-array and lambda support.
- **VBA / Macros:** None required (`.xlsx` format).

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the 3PL Warehouse Billing bug report form](https://github.com/HyVoid/3PL-logistics-invoicing-tracker/issues/new?template=bug-report.yml) *(include your workbook version, Excel version, affected worksheet or workflow step, expected vs. actual result, and reproducible steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish raw workbooks, client account names, contracted 3PL rate cards, customer shipment logs, warehouse addresses, invoices, or confidential operational datasets in public GitHub issues or discussions. Use fictional customer IDs, pallet counts, and rates. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—test with synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Warehouse Billing & 3PL Invoicing Excel Workbook](https://www.theseusworkshop.com/l/liwdi?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=warehouse-billing-control)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

If your warehouse billing workflow connects to ERP inventory profitability, multi-warehouse fulfillment allocation, landed-cost reconciliation, or shop-floor material planning, these adjacent tools cover related logistics and operations decisions:

- **[cin7-excel-reporting-template](https://github.com/HyVoid/cin7-excel-reporting-template)** — Converts Cin7 Core and Omni CSV exports into SKU gross margins, multi-warehouse ATP availability, ABC inventory health, and PO cost variance reports.
- **[inventory-allocation-fulfillment-excel](https://github.com/HyVoid/inventory-allocation-fulfillment-excel)** — Reconciles physical stock, order reservations, in-transit containers, and open POs across multiple warehouse locations to evaluate OTIF feasibility and net procurement needs.
- **[landed-cost-calculator-excel](https://github.com/HyVoid/landed-cost-calculator-excel)** — Reconciles ERP SKU-level landed costs against freight forwarder bills and allocation methodologies to trace margin erosion.
- **[shop-floor-mrp-kanban-excel-system](https://github.com/HyVoid/shop-floor-mrp-kanban-excel-system)** — Calculates BOM-driven material requirements and Kanban replenishment signals from shift-level production schedules.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

See the [LICENSE](LICENSE) file for the complete license text. You are free to use, modify, and distribute repository materials covered by this license in accordance with its terms. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your warehouse billing and logistics operations clearer, smoother, and more rewarding.
