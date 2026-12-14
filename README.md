# B2B Distribution Pricing & Profitability Engine: Landed Cost, Cost-to-Serve & Wholesale Margin Excel Model

<img width="1920" height="790" alt="image" src="https://github.com/user-attachments/assets/b608987f-c43c-4b99-b5f0-807f5ef96257" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Format: Excel Workbook + Browser Trial](https://img.shields.io/badge/Format-Excel%20Workbook%20%2B%20Browser%20Trial-2563EB)
![Tool Type: Pricing & Financial Model](https://img.shields.io/badge/Tool-Pricing%20%26%20Financial%20Model-0F766E)

A **Cross-Border B2B Wholesale Pricing Calculator, SKU Landed Cost Model, and Multi-Country Profitability Excel Workbook (`.xlsx`)** built for international distributors, importers, regional wholesalers, commercial finance teams, and Fractional CFOs. It transforms supplier FOB quotes into **SKU-level landed costs**, **order-level Cost-to-Serve (CTS)**, **contribution-margin price waterfalls**, **minimum acceptable floor prices**, **multi-echelon fulfillment comparisons**, **inventory replenishment targets**, and **multi-currency country P&Ls with working-capital financing checks** inside one structured offline workbook.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/b2b-pricing-landed-cost-excel-model/) — Explore a representative cross-border landed-cost and wholesale margin workflow in your browser to see how freight, duties, concessions, and margins interact. This browser trial demonstrates the problem-solving process; it does not include the full 16-worksheet Excel architecture, multi-country financial model, logistics crossover simulation, or clean customer-facing price list generator.

**Use the Excel workbench:** [Get the B2B Distribution Pricing & Profitability Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/mzjxa?utm_source=github&utm_medium=GitHub%20README) — Run the full offline pricing and financial model on your own SKU catalog, tariff schedules, credit terms, and regional markets while keeping sensitive commercial margins private in your own files.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience designed to walk through how FOB costs, import charges, and margin guardrails shape B2B pricing before you adopt the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline decision system spanning **16 interconnected business worksheets** across six functional modules (`01_Control Panel` through `16_Customer Price Lists`).

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring the core landed-cost and B2B margin waterfall logic on illustrative inputs | Running ongoing multi-country B2B pricing governance, deal reviews, and working-capital modeling locally |
| **Access & Format** | Free browser walkthrough (no installation or signup required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://theseusworkshop.com/l/mzjxa?utm_source=github&utm_medium=GitHub%20README)) |
| **Privacy & Offline Use** | Runs in a web browser; use synthetic test figures only | Runs fully offline on your local drive; supplier FOB quotes, tariffs, and margins stay in your own files |
| **Save & Quarterly Price Book Archiving** | Session-based trial only | Save unlimited local copies for quarterly price books, deal scenarios, and board reviews |
| **Master Data & Multi-Country FX / Tax Rules** | Representative sample settings | Dedicated `01_Control Panel`, `02_Product Master`, `03_Country Master` (4 markets), and `04_Cost Inputs` tables |
| **SKU Landed Cost & Tax Separation** | Representative build-up preview | Full `06_Landed Cost Engine` computing CIF, non-recoverable duties, port/drayage, and separate recoverable VAT references |
| **Order-Level Cost-to-Serve & Deal Matrix** | Simplified margin view | Dedicated `07_Cost-to-Serve Engine`, `08_Pricing Engine`, `09_Pricing Matrix`, and `10_MOQ & Order Policy` with approval alerts |
| **Logistics Crossover & Safety Stock / ROP** | — | Dedicated `11_Logistics Scenarios` (RDC vs. Local Warehouse vs. Direct) and `12_Inventory & Purchasing` |
| **Multi-Country P&L, NWC & Sensitivity** | — | Dedicated `13_Financial Model` (country & consolidated P&L, NWC, financing gaps) and `14_Sensitivity` shocks |
| **Executive Dashboard & Customer Price Lists** | Basic visual output | Dedicated `15_Decision Dashboard` plus `16_Customer Price Lists` exposing client quotes without internal cost/margin data |
| **Formula Transparency & Macro-Free Design** | Fixed web interface | Inspectable native modern Excel formulas (`LET`, `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `SWITCH`, `HSTACK`); zero VBA macros |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://theseusworkshop.com/l/mzjxa?utm_source=github&utm_medium=GitHub%20README).*

---

## What It Helps You Track

Cross-border wholesale deals routinely look profitable on top-line markup while losing money after freight, non-recoverable duties, extended credit terms, and last-mile delivery. This workbook connects procurement, logistics, pricing, and finance to solve six recurring commercial blind spots:

| User Question / Distribution Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **What does each SKU actually cost once imported into each country?** | Builds up `06_Landed Cost Engine` from FOB price, container freight allocation, marine insurance, non-recoverable import duties, and port/drayage while tracking recoverable VAT separately. | Replaces naive FOB markups with a verified **Unit Landed Cost** in both USD and local currency per market. |
| **How do small orders, Net 90 terms, and free delivery erode real deal margin?** | Quantifies storage, handling, last-mile delivery, AR/working-capital financing, and bad-debt allowances inside `07_Cost-to-Serve Engine`. | Establishes **Total Delivered Cost** and true transaction-level **Pocket Contribution Margin**. |
| **Where should we set list prices, target prices, and walk-away floor prices?** | Translates delivered cost, required target/floor margins, and country risk uplifts into commercial price tiers (`08_Pricing Engine`) and evaluates combined concessions (`09_Pricing Matrix`). | Enforces hard **Floor Price (MAP)** boundaries, maximum discount limits, and automated approval escalation flags. |
| **What minimum order quantities and free-delivery thresholds protect margin?** | Links fixed drop/order fees, unit margin contribution, and carton pack multiples inside `10_MOQ & Order Policy`. | Sets defensible **Customer Economic MOQs**, minimum order values, and free-delivery thresholds. |
| **Should we serve a market from a Regional Hub, local warehouse, or direct shipment?** | Evaluates fixed warehouse costs vs. variable transport/fulfillment savings (`11_Logistics Scenarios`) alongside safety stock and ROP (`12_Inventory & Purchasing`). | Identifies volume **logistics crossover points** and aligns replenishment targets with supplier MOQs and shelf life. |
| **Does profitable regional growth create a cash financing gap or FX exposure?** | Consolidates country P&Ls, Net Working Capital ($\text{AR} + \text{Inventory} - \text{AP}$), and downside shocks (demand, freight/discount, FX) across `13_Financial Model` and `14_Sensitivity`. | Exposes liquidity shortfalls and margin sensitivity before committing to multi-country expansion or credit extensions. |

---

## Quick Start Workflow

The workbook runs on a repeatable commercial governance loop—**Master Assumptions -> Landed Cost & CTS -> Pricing Guardrails -> Logistics, Inventory & Financial Review**—in four structured steps:

### Step 1: Configure Commercial Guardrails & Master Data (`01`–`04`)
Open `01_Control Panel` to set your active demand scenario (`Base`, `High`, or `Low`), reporting currency, WACC, target and floor contribution margins, discount approval limits, and service-level settings. Populate `02_Product Master` (SKU specs, carton volume/weight, FOB price, supplier MOQ, shelf life), `03_Country Master` (FX rates, duty rates, VAT recoverability, local financing rates, country margin uplifts), and `04_Cost Inputs` (freight, insurance, storage, handling, delivery, commission, and bad-debt drivers).

### Step 2: Model Demand, Landed Cost & Cost-to-Serve (`05`–`07`)
Enter country-SKU weekly demand, scenario adjustments, typical order sizes, and customer payment terms in `05_Demand & Orders`. Review the automatically generated CIF values, import duties, landed costs, and separate VAT references in `06_Landed Cost Engine`, followed by order-level storage, delivery, financing, and total delivered costs in `07_Cost-to-Serve Engine`.

### Step 3: Set Price Boundaries, Test Concessions & Enforce MOQ Policies (`08`–`10`)
Inspect calculated **Floor Price**, **Target Price**, **List Price**, and **Maximum Allowable Discount** in `08_Pricing Engine`. Test proposed customer packages—combining volume discounts, payment terms (`0`, `30`, `60`, or `90` days), and delivery terms (`Delivered` vs. `ExWorks`)—inside `09_Pricing Matrix` to check approval status (`Within policy`, `Approval required`, or `Below minimum margin`), and review carton-rounded order floors in `10_MOQ & Order Policy`.

### Step 4: Evaluate Fulfillment, Country P&L, Sensitivity & Export Client Quotes (`11`–`16`)
Compare fulfillment structures in `11_Logistics Scenarios`, review safety stock and reorder points in `12_Inventory & Purchasing`, and audit country/consolidated P&Ls, Net Working Capital, and freight/FX/demand downside shocks in `13_Financial Model` and `14_Sensitivity`. Present management alerts via `15_Decision Dashboard` and generate sanitized customer-facing price lists from `16_Customer Price Lists` without exposing internal FOB costs or margins.

> **Browser Demo vs. Full Excel Scope:** You can test a simplified version of the landed-cost and margin waterfall logic in the [Interactive Browser Trial Experience](https://hyvoid.github.io/b2b-pricing-landed-cost-excel-model/). Full 16-worksheet multi-country modeling, concession approval matrices, logistics crossover simulations, working-capital P&Ls, sensitivity tables, and sanitized customer price lists require the [Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/mzjxa?utm_source=github&utm_medium=GitHub%20README).

---

## The Business Logic & Methodology

### The Industry Logic Behind Cross-Border B2B Distribution Pricing (and 4 Costly Blind Spots)

> **Core Principle:** Cross-border distribution is a connected commercial system, not a simple FOB markup exercise. True deal economics can only be judged when **import landed cost**, **order-specific Cost-to-Serve**, **combined customer concessions**, and **working-capital financing requirements** are evaluated together before quotes are approved.

International wholesalers and importers repeatedly leak margin or face cash crunches because of four structural blind spots:

#### 1. The "Positive FOB Markup" Blind Spot
- **What happens in practice:** *Illustrative example:* A commercial team buys an item at $\$10.00$ FOB and approves a $\$16.00$ selling price because a $\$6.00$ spread looks healthy on paper.
- **Why the common approach fails:** FOB is a factory-gate procurement price, not a delivered cost. Once $\$3.00$ in ocean freight, marine insurance, non-recoverable import duty, and port/drayage (raising landed cost to $\$13.00$) plus $\$2.00$ in storage, delivery, and credit financing are included, total delivered cost reaches $\$15.00$—leaving just $\$1.00$ in contribution before unmodeled overhead.
- **The consequence:** Sales teams celebrate high top-line gross markups while fulfilling orders at razor-thin or negative realized pocket margins.
- **How this workbook addresses it:** `06_Landed Cost Engine` and `07_Cost-to-Serve Engine` build up full delivered cost per SKU and market before `08_Pricing Engine` computes selling-price-based floor and target prices:
  $$P_{\text{floor}} = \frac{\text{Unit Delivered Cost}}{1 - \text{Required Floor Margin}}, \qquad P_{\text{target}} = \frac{\text{Unit Delivered Cost}}{1 - \text{Required Target Margin}}$$

#### 2. The "Isolated Concession Stacking" Blind Spot
- **What happens in practice:** A sales rep grants a customer a volume discount, extends payment from Net 30 to Net 90, and keeps free delivered shipping—justifying each concession separately.
- **Why the common approach fails:** Commercial concessions compound across revenue, logistics cost, and working-capital financing. Even when the discounted invoice price sits above the standard-term floor price, extended DSO financing and LTL delivery fees can push realized net margin below the company's floor.
- **The consequence:** Margin leaks silently through unpriced credit and delivery terms that never trigger standard discount warnings.
- **How this workbook addresses it:** `09_Pricing Matrix` evaluates effective net invoice price, payment-term financing exposure, and delivery terms together against `01_Control Panel` margin floors and discount escalation limits.

#### 3. The "Profitable P&L, Empty Bank Account" Blind Spot (Liquidity vs. Operating Profit)
- **What happens in practice:** Management expands rapidly across regional markets because projected country P&Ls show strong positive operating EBIT.
- **Why the common approach fails:** Operating profit does not measure cash timing. Scaling cross-border distribution ties up cash in long-lead safety stock and 60-to-90-day customer receivables well before collections arrive.
- **The consequence:** Growing businesses hit severe working-capital financing gaps even while reporting accounting profits.
- **How this workbook addresses it:** `13_Financial Model` evaluates country and consolidated P&Ls alongside Net Working Capital ($\text{NWC} = \text{Accounts Receivable} + \text{Inventory} - \text{Accounts Payable}$) and funding capacity, while `14_Sensitivity` stress-tests demand drops, freight/discount shocks, and FX depreciation.

#### 4. The "Gut-Feel Logistics & Tax Mixing" Blind Spot
- **What happens in practice:** Teams decide between a Regional Distribution Center (RDC), local country warehouses, or direct shipment by intuition—or lump recoverable VAT into unit cost alongside non-recoverable import duties.
- **Why the common approach fails:** Fixed local warehousing only beats centralized or direct shipping above a concrete volume crossover point ($Q^* = \Delta F / S$), and treating recoverable VAT as permanent COGS distorts cross-country price competitiveness.
- **The consequence:** Distributors either overpay for underutilized local warehouses or overprice products in high-VAT markets.
- **How this workbook addresses it:** `06_Landed Cost Engine` separates non-recoverable import duties from recoverable VAT references, while `11_Logistics Scenarios` models fixed-vs.-variable crossover volumes directly.

### Why Understanding Full-Cost B2B Pricing Is Easy — But Applying It Yourself Breaks Down

Individually, calculating CIF value, target margin, or net working capital is straightforward arithmetic. Maintaining them accurately across multiple countries, SKUs, and concession combinations in a homemade spreadsheet breaks down because six operational layers constantly interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Multi-Country FX, Duties & Tax Rules** | Hard-coding exchange rates, duty rates, and VAT logic per tab causes inconsistent currency conversions and misclassified VAT across borders. | Centralizes country codes (`GT`, `SV`, `HN`, `NI`), FX rates (local currency per USD), duty rates, VAT recoverability flags, and local borrowing rates in `03_Country Master` using `XLOOKUP`. |
| **Container Utilization & Freight Allocation** | Dividing a container freight quote by arbitrary flat percentages hides how bulky vs. compact SKUs consume FEU volume (`Unit_CBM`). | Calculates estimated container capacity (`INT(FEU_CBM / Unit_CBM)`) in `02_Product Master` and allocates FEU ocean freight dynamically in `06_Landed Cost Engine`. |
| **Combined Discount, Credit & Delivery Concessions** | Reviewing invoice discounts separately from Net 60/90 financing and drop-delivery fees lets below-floor deals slip through unflagged. | Evaluates effective net price, delivery method, and payment-term financing together in `09_Pricing Matrix` with automated `IFS()` approval status flags. |
| **Carton-Rounded Economic MOQs** | Setting arbitrary order minimums ignores fixed delivery drop fees and master carton pack sizes, creating unprofitable small orders. | Computes break-even units from fixed drop fees and unit margin contribution in `10_MOQ & Order Policy`, rounding up via `CEILING()` to full carton multiples. |
| **Synchronizing Demand Scenarios Across 16 Sheets** | Testing a $-20\%$ downside demand shock across landed cost, logistics crossover, safety stock, and country P&L manually requires editing dozens of linked tabs. | Uses a central `SWITCH()` scenario selector (`Base` / `High` / `Low`) in `01_Control Panel` and `05_Demand & Orders` cascading through `13_Financial Model` and `14_Sensitivity`. |
| **Exposing Internal Costs in Client Quotes** | Sending a working pricing sheet—or copying cells manually into a quote—risks leaking factory FOB costs, import duties, or internal margin targets to customers. | Isolates external communication inside `16_Customer Price Lists`, exposing only product specs, order quantities, price tiers, and commercial notes. |

### Traditional Cost-Plus Markup Spreadsheets vs. This Workbook

Experienced commercial finance analysts can build custom pricing models from scratch given enough setup time. The practical difference is how consistently cost build-ups, concession guardrails, fulfillment economics, and liquidity checks stay linked:

| Real-World Challenge | Common DIY / Static Markup Spreadsheet | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Delivered Unit Cost Accuracy** | Applies a flat markup over supplier FOB price while freight quotes, tariffs, and warehouse storage sit in separate files. | Builds granular per-country Landed Cost (`06`) and Cost-to-Serve (`07`) before setting commercial prices (`08`). |
| **Discount & Concession Governance** | Sales reps stack discounts, extended net terms, and free delivery without real-time floor visibility. | Enforces target/floor prices, maximum discount allowances, and explicit approval flags inside `09_Pricing Matrix`. |
| **Multi-Country P&L & Cash Reality** | Evaluates regional sales on headline gross margin while overlooking local WACC financing, FX swings, and working-capital tie-up. | Connects SKU pricing directly to country/consolidated P&L, NWC, financing gaps (`13_Financial Model`), and multi-factor stress tests (`14_Sensitivity`). |
| **Operational & Customer Handoff** | Separate ad-hoc spreadsheets for purchasing ROPs, warehouse routing, and customer price sheets that quickly drift out of sync. | Integrates logistics crossovers (`11`), safety stock/ROP (`12`), executive alerts (`15`), and sanitized client quotes (`16`) in one workbook—while leaving statutory customs compliance, live ERP execution, and final commercial sign-off under your team's control. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **B2B Pricing Managers & Commercial Directors:** Establish defensible list, target, and walk-away floor prices across multi-country sales teams with explicit concession approval rules.
- **Importers, Regional Wholesalers & Trading Company Owners:** Price container and pallet shipments across borders accurately while accounting for ocean freight, marine insurance, import duties, and FX volatility.
- **Commercial Finance, FP&A Analysts & Controllers:** Audit how order sizes, Net 30/60/90 credit terms, and delivery concessions affect realized pocket margin, country EBIT, and Net Working Capital.
- **Supply Chain Planners & Logistics Managers:** Evaluate regional hub vs. local warehouse vs. direct shipping crossover volumes alongside statistical safety stock and reorder points.
- **Fractional CFOs & Pricing Consultants:** Deploy a repeatable, auditable B2B distribution pricing and financial model for wholesale SME clients without enterprise CPQ software overhead.

### Supported Sectors & Scenarios

Modeled natively around a 4-market Central American regional corridor (`GT`, `SV`, `HN`, `NI`) and adaptable to any multi-country distribution footprint across:
- **Industrial Supplies, MRO, Hardware & Building Materials Distributors**
- **Cross-Border FMCG, Food & Beverage Importers**
- **Chemical, Agricultural Input & Specialty Raw Material Wholesalers**
- **Medical Device, Pharmaceutical & Commercial Equipment Regional Distributors**
- **Automotive Aftermarket Parts & Heavy-Duty Component Networks**

### Scope Boundaries & Limitations

This workbook is a **pre-transaction strategic pricing, landed-cost, fulfillment, and working-capital simulation workbook** in Microsoft Excel. Out of the box, it is **not** intended as:
- A transaction-processing ERP (SAP, NetSuite, Microsoft Dynamics), Warehouse Management System (WMS), or automated EDI invoicing platform.
- A statutory tax-filing engine, legal customs-brokerage HS/HTS tariff classifier, or substitute for local tax advice (VAT recoverability, customs valuation bases, and duty exemptions must be verified against current country regulations).
- A complete 3D container loading optimizer or live FX rate feed (container capacity estimates are volume-based without weight/pallet geometry limits, and FX rates are user-maintained reference inputs).
- **Excel Compatibility:** Uses modern Excel dynamic-array and array-shaping functions (`LET`, `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `SWITCH`, `HSTACK`). Requires **Microsoft 365**, **Excel 2024**, or **Excel for the Web**; Excel 2016, Excel 2019, and perpetual Excel 2021 (which does not natively support `HSTACK`) are not compatible.

---

## Technical Details

<details>
<summary><strong>For technical reviewers, financial modelers, Excel practitioners, and collaborators</strong></summary>

### Workbook Architecture (16 Business Worksheets Across 6 Modules)

The workbook organizes master assumptions, cost engines, pricing guardrails, fulfillment simulation, financial modeling, and executive/customer outputs into six functional modules using structured Excel Tables (`tbl_` naming convention):

| Module | Worksheets | Primary Responsibility |
| :--- | :--- | :--- |
| **1. Master Foundation** | `01_Control Panel`, `02_Product Master`, `03_Country Master`, `04_Cost Inputs` | Centralize global policies, SKU specs, country FX/tax/financing rules, and standard operating cost drivers |
| **2. Demand & Dynamic Cost Engine** | `05_Demand & Orders`, `06_Landed Cost Engine`, `07_Cost-to-Serve Engine` | Translate active demand scenarios into SKU landed cost and order-level fulfillment/financing economics |
| **3. Pricing & Commercial Policy** | `08_Pricing Engine`, `09_Pricing Matrix`, `10_MOQ & Order Policy` | Establish floor/target/list prices, evaluate combined concessions and approval flags, and set carton-rounded MOQs |
| **4. Supply Chain & Fulfillment** | `11_Logistics Scenarios`, `12_Inventory & Purchasing` | Model logistics crossover volumes across fulfillment routes and derive safety stock, ROP, and suggested POs |
| **5. Financial Modeling & Sensitivity** | `13_Financial Model`, `14_Sensitivity` | Consolidate country/group P&L, Net Working Capital, financing gaps, and demand/freight/discount/FX shocks |
| **6. Executive & Customer Outputs** | `15_Decision Dashboard`, `16_Customer Price Lists` | Surface management alerts and generate clean customer price lists excluding internal cost and margin data |

#### End-to-End Analytical Flow

```text
Product Master ─────────┐
Country Master ─────────┼──> Landed Cost Engine
Cost Inputs ────────────┘             │
                                      ▼
Demand & Orders ─────────────> Cost-to-Serve Engine
                                      │
                                      ▼
                               Pricing Engine
                                      │
                       ┌──────────────┼──────────────┐
                       ▼              ▼              ▼
                 Pricing Matrix   Order Policy   Logistics Scenarios
                       │              │              │
                       └──────────────┴──────┬───────┘
                                             ▼
                                   Inventory & Purchasing
                                             │
                                             ▼
                                       Financial Model
                                             │
                                             ▼
                                        Sensitivity
                                             │
                                             ▼
                                Decision Dashboard
                                             │
                                             ▼
                                   Customer Price Lists
```

*(Specific formulas reference upstream structured tables directly as needed; the diagram illustrates the logical dependency flow.)*

#### Detailed Worksheet Responsibilities

| Worksheet | Main Inputs | Main Outputs |
| :--- | :--- | :--- |
| `01_Control Panel` | Active scenario, reporting currency, WACC, margin targets/floors, discount limits, service-level settings | Global parameters and master-data health checks |
| `02_Product Master` | SKU, description, category, carton qty, unit CBM, weight, FOB price, supplier MOQ, shelf life | Carton volume/weight, estimated container capacity |
| `03_Country Master` | Country code, currency, FX rate, duty & VAT assumptions, local borrowing rate, country margin uplift | Country-level financial and commercial parameters |
| `04_Cost Inputs` | Freight, insurance, warehousing, handling, linehaul, last-mile delivery, commission, bad-debt rates | Standard operating cost drivers |
| `05_Demand & Orders` | Country, SKU, weekly demand, scenario multipliers, order batch size, payment terms | Active demand and annualized order-run estimates |
| `06_Landed Cost Engine` | Country/SKU keys and master references | CIF, duty, freight allocation, port/drayage, landed cost (USD & local), separate VAT reference |
| `07_Cost-to-Serve Engine` | Country/SKU keys and fulfillment assumptions | Storage, handling, delivery, financing, bad-debt allowance, total delivered cost |
| `08_Pricing Engine` | Delivered cost, target margin, floor margin, country risk uplift | Floor price, target price, list price, maximum discount allowance |
| `09_Pricing Matrix` | Proposed order qty, payment terms, delivery method, commercial concessions | Effective invoice price, realized margin, approval status |
| `10_MOQ & Order Policy` | Fixed drop fee, target margin, carton and supplier constraints | Customer economic MOQ, minimum order value, free-delivery threshold |
| `11_Logistics Scenarios` | Demand, fixed warehouse costs, variable transport/fulfillment assumptions | Logistics crossover volume and route recommendation |
| `12_Inventory & Purchasing` | Weekly demand, lead time, service-level settings, stock & supplier constraints | Safety stock, reorder point, suggested purchase quantity |
| `13_Financial Model` | Demand, pricing, cost, operating & working-capital assumptions | Country P&L, consolidated EBIT, NWC, financing-gap indicators |
| `14_Sensitivity` | Base assumptions and downside/upside shocks (demand, freight/discount, FX) | Scenario comparisons and profit/cash impact |
| `15_Decision Dashboard` | Selected country or consolidated filter, upstream outputs | Profitability KPIs, exception lists, approval alerts |
| `16_Customer Price Lists` | Selected country and quotation currency | Sanitized customer prices, MOQs, and commercial notes (no internal cost/margin fields) |

### Reference Country & Currency Model

The reference `03_Country Master` models four Central American markets using the convention **local currency units per USD** *(illustrative specification placeholders—replace with live approved rates and statutory tax figures prior to production use)*:

| Code | Country | Local Currency | Illustrative FX Rate (Local / USD) |
| :--- | :--- | :--- | ---: |
| `GT` | Guatemala | `GTQ` | `7.8000` |
| `SV` | El Salvador | `USD` | `1.0000` |
| `HN` | Honduras | `HNL` | `24.6000` |
| `NI` | Nicaragua | `NIO` | `36.8000` |

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/b2b-pricing-landed-cost-excel-model/`) provides a client-side interactive walkthrough of the core landed-cost and B2B margin logic. It does not replicate the 16-worksheet Excel architecture, `tbl_` structured multi-country tables, `09_Pricing Matrix` approval governance, `11_Logistics Scenarios` crossover analysis, `13_Financial Model` NWC/financing-gap checks, `14_Sensitivity` stress matrices, or sanitized `16_Customer Price Lists`.

### Illustrative Worked Example

*Hypothetical single-SKU example demonstrating the price-boundary workflow (not a live country or product forecast):*

| Component | Illustrative Value |
| :--- | ---: |
| Supplier FOB purchase price | $\$10.00$ |
| Allocated international freight & insurance | $\$1.00$ |
| **CIF value** | **$\$11.00$** |
| Import duty (assumed $10\%$) | $\$1.10$ |
| Allocated port & customs drayage | $\$0.40$ |
| **Unit Landed Cost** | **$\$12.50$** |
| Fulfillment & credit financing (Cost-to-Serve) | $\$1.50$ |
| **Total Delivered Cost** | **$\$14.00$** |
| Required Target / Floor Contribution Margin | $25\%$ / $12\%$ |

Under selling-price-based margins:

$$
P_{\text{target}} = \frac{14.00}{1 - 0.25} = \$18.67, \qquad P_{\text{floor}} = \frac{14.00}{1 - 0.12} = \$15.91
$$

A proposed selling price of $\$17.00$ yields $\$3.00$ unit contribution ($17.65\%$ margin)—above the $\$15.91$ floor yet below the $\$18.67$ target, routing the quote for structured commercial review rather than blindly approving it off the $\$10.00$ FOB spread.

### Formula Reference Patterns

The expressions below summarize the principal calculation patterns in the implementation specification (reconcile against exact table/cell references if customizing):

#### 1. Master Data & Scenario Demand
```excel
' Estimated Container Capacity (volume-based; excludes weight/pallet geometry limits)
=LET(feu_cbm, Control_Panel!$C$12, sku_cbm, [@[Unit_CBM]], IF(sku_cbm>0, INT(feu_cbm/sku_cbm), 0))

' Active Demand by Scenario
=LET(
    scenario, Control_Panel!$C$4,
    base_qty, [@[Base_Demand_Qty]],
    high_rate, [@[High_Scenario_Uplift_%]],
    low_rate, [@[Low_Scenario_Downside_%]],
    SWITCH(scenario, "Base", base_qty, "High", ROUND(base_qty*(1+high_rate), 0), "Low", ROUND(base_qty*(1+low_rate), 0), base_qty)
)

' Annualized Order Runs
=LET(batch, [@[Order_Batch_Units]], demand, [@[Active_Demand_Qty]], IF(batch>0, (demand*52)/batch, 0))
```

#### 2. Landed Cost, Separate VAT & Cost-to-Serve
```excel
' Allocated FEU Freight per Unit
=LET(feu_freight, XLOOKUP([@[Country_Code]], tbl_CostInputs[Country_Code], tbl_CostInputs[Ocean_Freight_FEU], 0), cap_units, [@[Container_Cap_Units]], IF(cap_units>0, feu_freight/cap_units, 0))

' Marine Insurance & CIF
=LET(ins_rate, XLOOKUP([@[Country_Code]], tbl_CostInputs[Country_Code], tbl_CostInputs[Marine_Insurance_Rate], 0), ([@[FOB_Price_USD]] + [@[Unit_Freight_USD]]) * ins_rate)
=[@[FOB_Price_USD]] + [@[Unit_Freight_USD]] + [@[Unit_Insurance_USD]]

' Import Duty, Landed Cost & Separate Recoverable VAT Reference
=[@[Unit_CIF_USD]] * [@[Import_Duty_Rate]]
=[@[Unit_CIF_USD]] + [@[Unit_Duty_DAI_USD]] + [@[Unit_Port_Drayage_USD]]
=LET(vat_rate, XLOOKUP([@[Country_Code]], tbl_CountryMaster[Country_Code], tbl_CountryMaster[VAT_Rate], 0), ([@[Unit_CIF_USD]] + [@[Unit_Duty_DAI_USD]]) * vat_rate)

' Total Cost-to-Serve & Delivered Cost
=SUM([@[Unit_Storage_Cost_USD]]:[@[Unit_BadDebt_Cost_USD]])
=[@[Unit_Landed_Cost_USD]] + [@[Total_Cost_to_Serve_USD]]
```

#### 3. Pricing Boundaries, Economic MOQ & Approval Governance
```excel
' Target Price, Floor Price & Maximum Allowable Discount
=LET(cost, [@[Unit_Delivered_Cost_USD]], target_margin, [@[Required_Target_Margin]], IF(target_margin<1, cost/(1-target_margin), 0))
=LET(cost, [@[Unit_Delivered_Cost_USD]], floor_margin, [@[Required_Floor_Margin]], IF(floor_margin<1, cost/(1-floor_margin), 0))
=LET(list_p, [@[List_Price_USD]], floor_p, [@[Floor_Price_USD]], IF(list_p>0, (list_p-floor_p)/list_p, 0))

' Carton-Rounded Customer Economic MOQ & Minimum Order Value
=LET(
    fixed_fee, [@[Fixed_Drop_Order_Fee]],
    margin_unit, [@[Unit_Margin_Contribution]],
    pack_carton, XLOOKUP([@[SKU_Code]], tbl_ProductMaster[SKU_Code], tbl_ProductMaster[Units_Per_Carton], 1),
    break_even_units, IF(margin_unit>0, CEILING(fixed_fee/margin_unit, 1), 1),
    CEILING(break_even_units, pack_carton)
)
=[@[Customer_Economic_MOQ]] * [@[Target_Price_USD]]

' Free-Delivery Threshold & Approval Status
=LET(drop_fee, [@[Fixed_Drop_Order_Fee]], target_margin, Control_Panel!$C$7, IF(target_margin>0, ROUNDUP(drop_fee/target_margin, -1), 0))
=LET(
    margin, [@[Actual_Net_Margin_%]], min_floor, Control_Panel!$C$8,
    list_p, [@[Base_List_Price_USD]], net_p, [@[Net_Effective_Price_USD]],
    discount_rate, IF(list_p>0, (list_p-net_p)/list_p, 0), max_disc_limit, Control_Panel!$C$10,
    IFS(margin<min_floor, "Below minimum margin", discount_rate>max_disc_limit, "Approval required", TRUE, "Within policy")
)
```
*(Note: If the delivered workbook uses localized status text in downstream formulas, preserve exact matching strings or update dependent formulas together.)*

#### 4. Logistics Crossover, Statistical Safety Stock & Financial Waterfall
- **Logistics Crossover Volume ($S > 0$):**
  $$Q^* = \frac{\Delta F}{S}$$
  where $\Delta F$ is additional annual fixed warehouse cost and $S$ is per-unit variable transport/fulfillment savings.
- **Safety Stock & Reorder Point:**
  $$SS = z \times \sigma_d \times \sqrt{L}, \qquad ROP = \bar{d}L + SS$$
- **Profit Waterfall (`13_Financial Model`):** `Net Revenue - COGS = Gross Profit - Fulfillment OpEx = Contribution Margin - Sales Commission & Bad-Debt Allowance = Operating EBIT` (ensure zero double-counting between landed cost and operating expenses).
- **Net Working Capital:** `=[@[Accounts_Receivable_USD]] + [@[Inventory_Capital_USD]] - [@[Accounts_Payable_USD]]`

### Validation Rules & Model Integrity Controls

| Field or Control | Validation Rule | Expected Error Behavior |
| :--- | :--- | :--- |
| `SKU_Code` & `Country_Code` | Unique SKU codes; valid country codes (`GT`, `SV`, `HN`, `NI`) | Flag duplicates or unmatched keys before lookups |
| `Units_Per_Carton` & `Unit_CBM` | Positive integer carton pack; `Unit_CBM > 0` for volume allocation | Reject/flag zero or negative values; prevent zero-capacity division |
| `Supplier_FOB_USD` & `FX_Rate_to_USD` | Non-negative FOB; positive FX rate (`Local / USD`) | Flag missing, zero, or negative values |
| `Import_Duty_Rate`, `VAT_Rate`, `VAT_Recoverable` | Valid percentages; explicit Boolean VAT recoverability flag | Flag invalid or unverified tax settings |
| Target & Floor Margins | Strictly $< 100\%$ for selling-price formulas | Block invalid denominators ($\le 0$) |
| `Order_Units`, `Terms_Days`, `Delivery_Method` | Positive order qty; supported payment terms (`0`, `30`, `60`, `90`); valid delivery term (`Delivered` / `ExWorks`) | Flag unsupported values rather than defaulting silently |
| Discount Approval & Price Floor | Evaluate realized margin and effective discount against `01_Control Panel` limits | Flag transactions below floor or requiring approval |
| Table Expansion & Spill Ranges | Keep calculated columns as Table formulas; keep spill ranges unobstructed | Resolve `#SPILL!` or overwritten formulas before relying on outputs |
| `16_Customer Price Lists` Privacy | Exclude internal FOB costs, duties, operating rates, and margin fields | Audit external quotation exports prior to sending to clients |

*Model integrity baseline:* The specification maps 29 assumed input fields to 24 key output fields across the 16 worksheets. Always verify country/SKU composite keys, recalculate after material parameter edits, and confirm dashboard alerts agree with `09_Pricing Matrix` and `13_Financial Model`.

### Software Compatibility Note

Because the workbook relies on modern Excel dynamic-array and array-shaping functions (`LET`, `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `SWITCH`, `HSTACK`), **Microsoft 365**, **Excel 2024**, or **Excel for the Web** is required for full compatibility. Legacy perpetual versions (Excel 2016, Excel 2019, and perpetual Excel 2021 without `HSTACK`) are not compatible. No VBA macros or external add-ins are required.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask about SKU landed-cost build-up, import duties and logistics allocation, price waterfalls, floor prices, customer cost-to-serve, MOQ, payment-term financing, fulfillment models, FX sensitivity, or country P&Ls](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest additional landed-cost components, concession types, pricing guardrails, or profitability views](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or technical issue:** [Open the b2b-pricing-landed-cost-excel-model issue form](https://github.com/HyVoid/b2b-pricing-landed-cost-excel-model/issues/new?template=bug-report.yml) *(include the smallest reproducible example, Excel version, affected worksheet and input field, expected vs. actual result, and specify whether the issue occurred in the browser demo or Excel workbook)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish raw workbooks, supplier quotations, customer price lists, customer identities, customs declarations, commercial contracts, bank data, tax identifiers, or proprietary country-level margins in public GitHub issues or discussions. Use fictional SKUs, countries, rates, and deal figures. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—use synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [B2B Distribution Pricing & Profitability Excel Workbook](https://theseusworkshop.com/l/mzjxa?utm_source=github&utm_medium=GitHub%20README)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

If your cross-border distribution workflow connects to retail deduction audits, multi-currency trade profitability, pricing guardrails, or short-term cash liquidity, these adjacent tools cover related commercial decisions:

- **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — Reconciles PO-estimated landed costs against actual freight, duty, FX, and drayage charges while auditing retailer remittance deductions to expose SKU-level net margin.
- **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Measures cross-border trade profitability across mixed-currency transactions after FX conversion effects.
- **[Revenue-Management-Decision-Engine](https://github.com/HyVoid/Revenue-Management-Decision-Engine)** — Governs pricing adjustments through configurable analytical guardrails that prevent unnecessary margin volatility.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecasts short- and medium-term cash liquidity under changing inventory purchasing, receivables, and operating assumptions.
- **[multi-entity-expense-allocation](https://github.com/HyVoid/multi-entity-expense-allocation)** — Allocates shared corporate or logistics invoices across multiple legal entities and operating assets using configurable methodologies.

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

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your cross-border pricing and profitability planning clearer, smoother, and more rewarding.
