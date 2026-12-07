
# CRM to Shopify Marketing Attribution Excel Template: Track B2B Multi-Channel ROAS, Offline Sales Pipeline & Real Revenue

<img width="1115" height="790" alt="CRM to Shopify Marketing Attribution Excel Dashboard Preview" src="https://github.com/user-attachments/assets/3d86efd1-7561-4232-b975-fa981c380293" />

![License: Apache 2.0 (Repository)](https://img.shields.io/badge/Repo%20License-Apache%202.0-blue.svg)
![Format: Excel (.xlsx) + Browser Trial](https://img.shields.io/badge/Format-Excel%20(.xlsx)%20%2B%20Browser%20Trial-green.svg)
![Tool Type: B2B Attribution & ROAS Model](https://img.shields.io/badge/Tool-B2B%20Attribution%20%26%20ROAS%20Model-orange.svg)

A lightweight **CRM-to-Shopify marketing attribution Excel template** designed to connect paid and organic lead generation, offline CRM sales pipelines (HubSpot, Salesforce, Pipedrive, Zoho, or custom quote trackers), and paid Shopify checkout revenue inside a single closed-loop reporting workbook.

Built for small businesses, solo operators, and B2B or high-ticket ecommerce teams, this **offline-to-online revenue attribution spreadsheet** uses deterministic email matching via native Excel formulas (`XLOOKUP` and `SUMIFS`)—requiring zero SQL, zero VBA macros, zero API engineering, and no recurring SaaS subscription. Paste your standard CSV exports to reconcile 90+ day sales cycles, filter out refunded orders, and evaluate ad channels by actual Shopify net revenue rather than front-end lead volume.

> **Try the workflow:** [Open the interactive browser trial experience](https://hyvoid.github.io/crm-shopify-marketing-attribution-excel/) — Explore a representative CRM-to-Shopify attribution workflow in your browser using sample or de-identified CSV data (no signup required). This trial demonstrates the core problem-solving process; it does not include the full analysis, validation, and reusable reporting capabilities of the Excel workbook. *(Review the [Privacy & Data Handling Notice](#privacy--data-handling-notice) before using any non-sample data.)*
>
> **Use the full Excel workbook:** [Get the CRM-to-Shopify Marketing Attribution Excel Template (.xlsx)](https://www.theseusworkshop.com/l/dsgleu?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=crm-shopify-attribution) — Download the unlocked, actively maintained `.xlsx` workbook for repeatable monthly ROAS, CAC, and pipeline reconciliation offline (backed by a 30-day money-back guarantee).
>
> **Preview the workbook layout:** [View Read-Only Spreadsheet Preview in Google Sheets](https://docs.google.com/spreadsheets/d/1G-kV7i5hgy70sn1WgR6nDHlCChZSf8sv/edit?usp=sharing&ouid=108770714531989318327&rtpof=true&sd=true) — *(Preview channel only; Google Sheets may show `#NAME?` warnings on modern Excel functions that work normally in desktop Microsoft Excel.)*

---

## Browser Trial Experience vs. Full Excel Workbook at a Glance

The interactive GitHub Pages demo and the downloadable Excel workbook solve the same attribution problem at two different depths. The **Browser Trial Experience** lets you walk through a representative email-matching flow in your browser so you can inspect how the logic works before downloading. The **Full Excel Workbook (`.xlsx`)** is the complete, offline analytical tool built for recurring monthly reconciliation, multi-month cohort tracking, data validation, and finance-ready reporting.

| Capability / Component | Browser Trial Experience (GitHub Pages) | Full Excel Workbook (`.xlsx`) |
| :--- | :--- | :--- |
| **Best For** | Understanding the email-key matching logic and testing a quick representative scenario | Running complete, repeatable monthly ROAS, CAC, and pipeline attribution on real business exports |
| **Role in Product System** | Interactive product walkthrough & trial experience (not a full web edition) | Complete 6-tab relational Excel workbook for recurring operational use |
| **Privacy & Offline Use** | Browser-based trial; this README does not establish whether uploaded data stays client-side or is retained (use synthetic data only) | 100% local offline `.xlsx` file on your computer—zero macros, zero cloud uploads, zero APIs |
| **Save & Reuse Work** | Single-session browser testing only; does not store multi-month history | Permanent local workbook; append monthly rows to preserve 90+ day and repeat-buyer attribution |
| **Relational Data Architecture** | Simplified representative matching flow | Complete 4-layer architecture across 6 interconnected structured tables |
| **Order Status & Refund Controls** | Basic demonstration | Automated exclusion of `Refunded`, `Voided`, and `Pending` Shopify orders from net ROAS |
| **First-Touch vs. Last-Touch & Cycle Metrics** | Representative channel summary view | Full order-level First-Touch vs. Last-Touch revenue allocation plus sales cycle duration |
| **CRM Sales Stage Diagnostics** | Limited preview | Latest CRM deal stage lookup (`XLOOKUP`) to separate ad quality from quoting bottlenecks |
| **Built-In Data Hygiene Guardrails** | — | Email format flags, duplicate ID alerts (`Lead_ID`, `Opportunity_ID`, `Order_ID`), channel dictionary warnings, and `#DIV/0!` protection |
| **Customization & Access Terms** | Free browser access (no signup); read-only demo scope | Unlocked `.xlsx` one-time purchase via Theseus Workshop with ongoing maintenance updates & 30-day refund guarantee |

*Note on preview channels:* The [Google Sheets preview](https://docs.google.com/spreadsheets/d/1G-kV7i5hgy70sn1WgR6nDHlCChZSf8sv/edit?usp=sharing&ouid=108770714531989318327&rtpof=true&sd=true) is a read-only layout inspection channel, not a separate edition. Full formula functionality requires desktop Microsoft Excel (Microsoft 365 or Excel 2021+).

---

## What It Helps You Track

When marketing leads, offline CRM quotes, and Shopify orders live in disconnected tools, ad platforms and default web analytics systematically misreport which campaigns produce real cash. The full Excel workbook connects those three exports to answer the core commercial questions below:

| User Question / Attribution Pain Point | Why Native Tools Fail (GA4 / Ad Pixels / Shopify) | What the Excel Workbook Handles | Core Output or Decision Supported |
| :--- | :--- | :--- | :--- |
| **Which ad channels bring paying buyers vs. cheap non-buying leads?** | Ad platforms optimize for front-end Cost Per Lead (CPL) without seeing offline closes. | Matches lead capture logs directly to paid Shopify orders and compares net revenue against channel ad spend. | **Realized ROAS** vs. **Customer Acquisition Cost (CAC)** for budget reallocation |
| **How do we keep attribution intact during offline quoting?** | UTM tags disappear when buyers leave the website to negotiate via email, phone, PDF quote, or draft invoice link. | Uses the customer email address as a permanent relational key from initial lead capture through CRM stages to checkout. | **Lead-to-Order Conversion Rate** & **Closed-Loop Quote-to-Cash Reconciliation** |
| **Are top-of-funnel search/social ads getting robbed of credit?** | Last-click analytics (GA4) credit `Direct` or branded search when buyers return weeks later to pay an invoice. | Calculates side-by-side revenue credit across both initial discovery and final conversion touchpoints. | **First-Touch Revenue** vs. **Last-Touch Revenue** comparison |
| **How do we track 30–180+ day B2B sales cycles after cookies expire?** | Browser cookies typically expire in 7–30 days (ITP/ad blockers), wiping historical campaign credit before big orders close. | Stores historical acquisition timestamps permanently inside structured Excel tables, independent of browser cookies. | **Long-Cycle Sales Duration**, **Cohort ROI** & **Repeat Wholesale Attribution** |
| **Is low ROI caused by bad ad traffic or slow sales follow-up?** | Matching ad spend straight to checkout hides what happened during quoting and negotiation. | Pulls the latest CRM deal stage into each customer record alongside acquisition source and order status. | **Funnel Bottleneck Diagnosis** (Marketing traffic issue vs. CRM quoting stall) |

---

## Quick Start Workflow

Follow this repeatable monthly routine in the **Full Excel Workbook (`.xlsx`)** to turn raw exports into a verified multi-channel ROI dashboard—no VBA, Python, or API setup required:

1. **Export Your Lead Acquisition CSV (Marketing Data):** Download your lead log (`Customer Email`, `Created Date`, `First-Touch UTM Source / Campaign`) from Google Ads, Meta Lead Forms, LinkedIn, Typeform, or your website form builder, and paste values into `Lead_Source_Log`.
2. **Export Your CRM Deal Pipeline CSV (Offline Sales Progression):** Export active and historical deals (`Email`, `Opportunity_ID`, `Sales_Stage`, `Quoted Value`) from HubSpot, Salesforce, Pipedrive, Zoho CRM, or your quoting sheet, and paste values into `CRM_Sales_Pipeline`.
3. **Export Your Shopify Orders CSV (Actual Checkout Revenue):** Download transactional order history (`Billing Email`, `Shopify_Order_ID`, `Net Revenue`, `Order_Status`) from Shopify or Shopify Plus, and paste values into `Shopify_Orders_Raw`.
4. **Check Automated Hygiene Guardrails:** Review any highlighted alerts for malformed emails, duplicate IDs, or unmapped UTM source names so messy exports do not silently skew your totals.
5. **Inspect `Channel_ROI_Dashboard` & Decide:** Review verified net Shopify revenue, Realized ROAS, CAC, First-Touch vs. Last-Touch credit, and CRM stage drop-offs—knowing every attributed dollar ties back to an actual paid Shopify Order ID.

> **Trying the workflow first in GitHub Pages:** You can experience a simplified version of **Steps 1–3 and the core email-matching output** right now in the [Interactive Browser Trial](https://hyvoid.github.io/crm-shopify-marketing-attribution-excel/) using sample or synthetic CSVs. Full refund filtering, multi-month cohort retention, CRM stage lookups, data validation guardrails, and reusable custom channel dictionaries require the [Full Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/dsgleu?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=crm-shopify-attribution).

---

## The Business Logic & Methodology

### The Industry Logic Behind B2B & High-Ticket E-Commerce Attribution (and 3 Costly Blind Spots)

> **Core Operational Principle:** In any business where buyers request quotes, evaluate samples, or negotiate offline before paying online, **session-based browser cookies measure website clicks—not commercial revenue.** Accurate attribution requires anchoring acquisition history to a durable customer identifier (email) rather than a temporary browser session.

When small businesses and growing teams rely solely on ad platform dashboards, GA4, and default Shopify reports, three recurring blind spots distort budget decisions:

#### Blind Spot 1 — The "Cheap Lead" Mirage (Optimizing for CPL Instead of Realized Revenue)

* **What happens in practice (Illustrative Example):** Suppose a company spends **\$5,000 on Facebook Ads** and **\$5,000 on Google Search Ads** in January. Facebook generates 100 leads at **\$50 CPL**—mostly brochure downloads that yield **\$2,000** in small accessory orders. Google Ads generates only 10 leads at **\$500 CPL**, but one serious B2B buyer requests a custom quote, evaluates a sample in February, and pays **\$60,000** via a Shopify invoice in April.
* **Why the common approach fails:** Front-end ad platforms optimize for form submissions without visibility into offline closing rates or invoice size.
* **The consequence:** Judging purely on CPL, the operator panics over Google's \$500 lead cost, cuts Google Ads, and shifts budget into Facebook—shutting down the channel responsible for the \$60,000 order.
* **How this workbook addresses it:** `Revenue_Attribution_Calc` and `Channel_ROI_Dashboard` evaluate every channel by reconciled paid Shopify net revenue (`Realized ROAS` and `True CAC`), preventing cheap, non-converting lead volume from hijacking ad spend.

#### Blind Spot 2 — The "Direct Traffic" Illusion (Cookie Decay & Emailed Invoice Links)

* **What happens in practice:** A high-ticket buyer clicks a search ad in January, submits a quote request, negotiates over email for 90 days, and completes checkout via a Shopify draft order link sent by a sales rep.
* **Why the common approach fails:** Most browser cookies expire within 7 to 30 days (or are cleared by Safari ITP and ad blockers), and opening an invoice link from an email client starts a new session without original UTM parameters.
* **The consequence:** Shopify and GA4 attribute the delayed order to `Direct / None` while reporting **\$0** for the original acquisition campaign.
* **How this workbook addresses it:** The workbook applies the **"Email Receipt" Method**. Think of it like stapling three paper receipts together: `Lead_Source_Log` permanently stamps the originating channel onto `buyer@company.com`, `CRM_Sales_Pipeline` tracks the offline quoting stages, and `Shopify_Orders_Raw` matches the eventual payment back to the original email key via `Customer_Master`—restoring full revenue credit regardless of how many months passed.

#### Blind Spot 3 — The Marketing-vs.-Sales Blame Blind Spot (Auditing Ads Without CRM Visibility)

* **What happens in practice:** A campaign's closed revenue drops over a quarter, and leadership immediately assumes lead quality has deteriorated and pauses the ad channel.
* **Why the common approach fails:** Connecting ad spend directly to Shopify checkout ignores everything that happens in the middle of the funnel (discovery calls, technical scoping, custom pricing, and proposal follow-up).
* **The consequence:** Teams cut healthy discovery campaigns when the real leak is operational—such as quotes stalling unanswered in `Proposal Sent` or pricing friction during negotiation.
* **How this workbook addresses it:** By pulling each customer's latest `Sales_Stage` from `CRM_Sales_Pipeline` into the attribution view, operators can distinguish upstream lead quality problems (failing at qualification) from downstream quoting bottlenecks.

---

### Why Understanding Email-Key Attribution Is Easy — But Applying It Yourself Breaks Down

Once you see the "Email Receipt" logic, it is natural to think: *"I can just open Excel and write a quick `VLOOKUP` myself."*

Attribution looks like a single lookup problem until multiple real-world variables collide inside live business exports. Even when operators understand the methodology clearly, manual DIY spreadsheets frequently break or output misleading numbers across these six interacting factors:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Refunds, Cancellations & Pending Orders** | A quick `SUMIF` on raw Shopify exports accidentally counts refunded, voided, or unpaid draft orders as attributed ad revenue, inflating ROAS. | Enumerated `Order_Status` rules (`Paid` / `Refunded` / `Pending`) automatically exclude unpaid and refunded orders from net attributed revenue. |
| **Repeat Buyers & Multiple Quote Requests** | Real B2B accounts submit multiple quote forms or place repeat orders across months; naive `VLOOKUP` formulas pull the wrong timestamp or double-count lead volume. | `Customer_Master` separates unique customer identity deduplication from transactional order rows, preserving clean First-Touch and Last-Touch stitching. |
| **Dirty Emails & Inconsistent UTM Naming** | Trailing spaces, inconsistent casing (`Buyer@Company.com`), malformed addresses, or messy UTM tags (`google`, `Google_Ads`, `cpc`) trigger silent `#N/A` dropouts back into `Unattributed`. | Built-in validation rules flag invalid email strings and unmapped UTM channel names against a standardized channel dictionary before they skew totals. |
| **First-Touch vs. Last-Touch Double Counting** | Crediting both the discovery ad and a later email click in the same column inflates total attributed revenue above actual Shopify sales. | Separate `FT_Attributed_Rev` and `LT_Attributed_Rev` calculation columns keep both perspectives side-by-side without inflating overall revenue totals. |
| **Duplicate Export Rows Across Months** | Appending overlapping monthly CSV exports accidentally duplicates `Shopify_Order_ID` or `Lead_ID` rows, silently doubling reported performance. | Conditional formatting duplicate warnings on `Lead_ID`, `Opportunity_ID`, and `Shopify_Order_ID` highlight repeated records immediately. |
| **Formula Fragility When Pasting New Data** | In single-tab DIY sheets, pasting new rows shifts cell references, overwrites formulas, or throws `#DIV/0!` errors on zero-spend rows. | A 4-layer relational table design isolates raw paste inputs from calculation and output tabs, with positive-spend guards preventing `#DIV/0!` breaks. |

---

### Legacy Analytics & Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Legacy Analytics & Common DIY Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Allocating Next Month's Paid Media Budget** | Relying on ad platform CPL or platform-claimed ROAS screenshots that rarely reconcile with actual bank deposits. | Ties every attributed dollar directly to a paid `Shopify_Order_ID` in `Channel_ROI_Dashboard` alongside actual channel ad spend. |
| **Reconciling Offline Quotes & Draft Invoices** | Manually cross-checking CRM spreadsheets against Shopify exports each month, leaving high-ticket draft orders tagged as `Direct / None`. | Standardizes a repeatable 3-CSV paste workflow where `Customer_Master` reconnects first-touch acquisition sources to final Shopify payments automatically. |
| **Tracking 30–180+ Day Sales Cycles** | Losing attribution visibility after 7–30 day cookie windows expire, or maintaining brittle, one-off lookup tabs that break when new months are added. | Uses structured Excel tables designed for appending monthly exports so multi-month and repeat-order histories remain intact under your control. |
| **Diagnosing Conversion Drops Across Teams** | Separate marketing CSVs and sales reports fuel debates over whether leads are low quality or sales follow-up is slow. | Brings acquisition source, latest CRM `Sales_Stage`, and paid Shopify status onto one auditable view so both teams inspect the same numbers. |
| **Auditing & Catching Export Errors** | Dirty emails, refunded orders, and duplicate IDs go unnoticed in manual `SUMIF`/`VLOOKUP` sheets until a leadership review exposes the mismatch. | Surfaces data issues through built-in validation rules and conditional formatting flags—leaving final cleanup and channel mapping decisions transparent and under user control. |

---

## Who Uses This Workbook & Supported Scenarios

This workbook is engineered for operators managing **hybrid online-to-offline sales motions**—where prospects discover you online, talk to your team or receive quotes offline, and complete payment via Shopify:

* **Small Business Owners, Solo Founders & Wholesale Operators:** Managing ad spend directly and needing a practical *Shopify B2B revenue tracking spreadsheet* or *offline quote-to-checkout attribution template* to see which ads produce real paying accounts.
* **Generalist Marketers & Paid Media Managers (Google / Meta / LinkedIn Ads):** Needing an *offline conversion ROAS calculator in Excel* to verify whether higher-CPL search campaigns (e.g., building materials, industrial supplies, medical equipment, or custom manufacturing) deliver the strongest net return.
* **High-Ticket Custom D2C Brands (Furniture, Jewelry, Custom Apparel, Home Improvement):** Tracking consultation-to-order journeys where buyers book design calls or order swatches weeks before checking out on Shopify.
* **RevOps Leads, Sales Operations & Small Agencies:** Running *HubSpot-to-Shopify* or *Salesforce-to-Shopify* reconciliation during Monthly Business Reviews (MBRs) using plain CSV exports rather than expensive enterprise attribution software.

### Scope Boundaries (When This Tool Is Not the Right Fit)

* **Low-ticket impulse B2C stores:** If 95%+ of your customers buy immediately on their first website visit without quoting or offline follow-up, native Shopify and GA4 reporting is typically sufficient.
* **Enterprise real-time streaming / impression modeling:** This deterministic spreadsheet model is **not** designed for real-time API streaming, view-through ad impression modeling, or algorithmic multi-touch attribution requiring a dedicated Customer Data Platform (CDP).
* **Platform compatibility:** Full formula automation requires desktop **Microsoft Excel (Microsoft 365 or Excel 2021+)**. Older Excel versions (2016/2019) or Google Sheets do not consistently support all modern dynamic `XLOOKUP` behaviors used in the `.xlsx` workbook.

---

## Technical Details

<details>
<summary><strong>Click to expand: Relational Workbook Architecture, Key Formulas, Worked Example & Validation Rules</strong></summary>

### 1. Relational Workbook Architecture (`.xlsx` Full Workbook)

The Excel workbook separates raw inputs, identity resolution, attribution calculation, and executive reporting across four relational layers using structured Excel Tables:

```text
INPUT LAYER (Raw CSV Paste)
│
├── Lead_Source_Log          (First-touch UTM & acquisition capture)
├── CRM_Sales_Pipeline       (HubSpot / Salesforce / Pipedrive / Zoho deal stages)
└── Shopify_Orders_Raw       (Transactional net revenue & payment status)
            │
            ▼
MAPPING LAYER (Identity Resolution)
│
└── Customer_Master          (Unique email deduplication & first/last touch stitching)
            │
            ▼
CALCULATION LAYER (Attribution Engine)
│
└── Revenue_Attribution_Calc (Order-level revenue allocation & sales cycle duration)
            │
            ▼
OUTPUT LAYER (Executive Reporting)
│
└── Channel_ROI_Dashboard    (Multi-channel ROAS, CAC, CPL & pipeline conversion KPIs)
```

| Worksheet Tab Name | Operational & Analytical Purpose |
| :--- | :--- |
| **`Lead_Source_Log`** | Captures initial customer acquisition touchpoints (Google Ads, Organic SEO, Paid Social, Trade Shows) |
| **`CRM_Sales_Pipeline`** | Tracks commercial deal stages, quoted opportunity values, and offline sales progression |
| **`Shopify_Orders_Raw`** | Stores exported Shopify checkout transactions, net revenue, and payment status (`Paid` / `Refunded` / `Pending`) |
| **`Customer_Master`** | Resolves unified customer identity via deterministic email key mapping |
| **`Revenue_Attribution_Calc`** | Executes First-Touch and Last-Touch attribution formulas and calculates sales cycle duration |
| **`Channel_ROI_Dashboard`** | Outputs executive ROAS, CAC, CPL-to-Order ratios, and budget allocation summaries |

*Note on the GitHub Pages Browser Trial:* The browser experience implements a simplified, single-session demonstration of email-key matching to illustrate the core reconciliation concept. It does not reproduce the workbook's full 6-tab relational table model, persistent monthly cohort storage, or Excel data validation rules.

### 2. Data Reconciliation Flow

```text
Raw CSV Exports (Marketing + CRM + Shopify)
     ↓
Email Format & Hygiene Validation
     ↓
Deterministic Customer Identity Resolution (Customer_Master)
     ↓
Paid Order Revenue Matching (Excludes Refunded / Voided / Pending)
     ↓
First-Touch vs. Last-Touch Attribution Calculation
     ↓
Channel Ad Spend Comparison (ROAS & Realized CAC)
     ↓
Executive Management ROI Dashboard
```

### 3. Representative Native Excel Formulas

**Channel-Level First-Touch Revenue Aggregation (`SUMIFS`):**

```excel
=SUMIFS(
  Revenue_Attribution_Calc[FT_Attributed_Rev],
  Revenue_Attribution_Calc[First_Touch_Source],
  [@Channel]
)
```

**Marketing ROI Calculation:**

```text
Marketing ROI (%) = (Attributed Shopify Revenue - Channel Ad Spend) / Channel Ad Spend
```

**Cookie-Independent First-Touch Channel Lookup (`XLOOKUP`):**

```excel
=XLOOKUP(
  [@Email],
  Customer_Master[Email],
  Customer_Master[First_Touch_Source],
  "Direct / Unattributed"
)
```

**Latest CRM Deal Stage Lookup (`XLOOKUP` Reverse Search):**

```excel
=XLOOKUP(
  [@Email],
  CRM_Sales_Pipeline[Email],
  CRM_Sales_Pipeline[Sales_Stage],
  "Direct Checkout (Non-CRM)",
  0,
  -1
)
```

### 4. Worked B2B Attribution Example (Illustrative Case)

**Input Parameters:**

| Input Variable | Recorded Value |
| :--- | :--- |
| Customer Identifier | `buyer@example-client.com` |
| First-Touch Channel | Google Ads (High-Intent Search) |
| Total Campaign Ad Spend | \$15,000 |
| CRM Quoted Opportunity | \$62,000 |
| B2B Sales Cycle Length | 117 Days |
| Final Paid Shopify Order | \$48,500 |

**End-to-End Customer Journey:**

```text
Google Ads Click → Website RFQ Form → HubSpot Deal Created → Technical Consultation → PDF Quotation → PO Approved → Shopify Invoice Paid
```

**Reconciled Dashboard Outputs:**

| Output Metric | Calculated Value |
| :--- | :--- |
| First-Touch Attributed Revenue | \$48,500 |
| Last-Touch Attributed Revenue | \$48,500 |
| Total Channel Marketing Cost | \$15,000 |
| Net Marketing ROI | 223.3% (3.23x ROAS) |
| Realized Customer Acquisition Cost (CAC) | \$15,000 |

### 5. Built-In Spreadsheet Data Validation Rules

| Column Field | Validation Rule Applied | Error Handling Behavior |
| :--- | :--- | :--- |
| `Email` | Must contain `@` and valid domain string | Record flagged & excluded from master key |
| `Lead_ID` | Unique string identifier | Conditional formatting duplicate warning |
| `Opportunity_ID` | Unique CRM deal key | Conditional formatting duplicate warning |
| `Shopify_Order_ID` | Unique transactional key | Prevents double-counting revenue |
| `Sales_Stage` | Restricted drop-down list (enumerated stages) | Data validation input alert |
| `Revenue` | Numeric value `>= 0` | Blocks negative entries or text strings |
| `Marketing_Cost` | Positive numeric value `> 0` | Prevents `#DIV/0!` errors in ROAS & ROI columns |
| `Order_Status` | Enumerated (`Paid` / `Refunded` / `Pending`) | Excludes unpaid/refunded orders from net ROAS |
| `Attribution_Source` | Must match standardized channel dictionary | Generates unmapped channel warning |

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

* **Questions & workflow fit:** [Ask about CRM imports, Shopify order matching, UTM attribution, or ROAS / CAC interpretation](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
* **Ideas & improvements:** [Suggest another attribution workflow, matching rule, channel view, or reporting output](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
* **Report a bug or issue:** [Open the CRM-to-Shopify attribution issue form](https://github.com/HyVoid/crm-shopify-marketing-attribution-excel/issues/new?template=bug-report.yml)
* **Product updates & changelog:** [Follow product updates and maintenance notes](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy reminder: Share synthetic or anonymized data only. Never post customer email addresses, customer names, order records, raw CRM or Shopify exports, ad account credentials, or unredacted commercial campaign data in public GitHub Issues or Discussions.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

* **Get this tool:** [CRM-to-Shopify Marketing Attribution Excel Template Product Page](https://www.theseusworkshop.com/l/dsgleu?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=crm-shopify-attribution)
* **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

Explore related marketing and commercial analytics workbooks that support adjacent budget, audit, and retention decisions:

* [**Marketing-Audit-Decision-Console**](https://github.com/HyVoid/Marketing-Audit-Decision-Console) — Audit overall marketing channel performance by reconciling ad spend with revenue attribution to decide what to fix first.
* [**Marketing-Budget-Allocation-Simulator**](https://github.com/HyVoid/Marketing-Budget-Allocation-Simulator) — Model where the next dollar of marketing spend should go across channels using portfolio logic and return simulation.
* [**Paid-Media-Data-Hub**](https://github.com/HyVoid/Paid-Media-Data-Hub) — Standardize raw paid media exports into clean, decision-ready channel performance reports.
* [**tiktok-marketing-roi-calculator**](https://github.com/HyVoid/tiktok-marketing-roi-calculator) — Benchmark TikTok campaign results and standardize monthly agency performance reporting against strategic targets.
* [**Membership-Engagement-Analytics-Workspace**](https://github.com/HyVoid/Membership-Engagement-Analytics-Workspace) — Identify member churn risk and engagement trends across lifetime participation history to guide retention actions.
* [**igaming-affiliate-ftd-analyzer-excel**](https://github.com/HyVoid/igaming-affiliate-ftd-analyzer-excel) — Evaluate affiliate and media-buying cohorts against cost-per-first-time-depositor thresholds to guide scale, hold, or cut decisions.

---

## Privacy & Data Handling Notice

The free browser trial accepts CSV uploads or pasted data. **This README does not establish whether that data is processed only in your browser, transmitted to a server, or retained.** Do not use real production exports until you have reviewed the web tool's current privacy and data-handling information and confirmed that its use is approved by your organization.

For testing and public support requests:

* Use synthetic data wherever possible. If you use de-identified samples, remove direct and indirect identifiers, including customer names, email addresses, phone numbers, postal addresses, order IDs, CRM record IDs, and any fields that could be combined to identify a person or account.
* Do not submit raw CRM or Shopify exports, customer-level transaction details, login credentials, or confidential campaign and commercial data to public GitHub Issues or Discussions.
* To reproduce a problem, share the column names, a few fabricated example rows, approximate row counts, the error message, and the expected versus actual result. Make sure examples cannot be linked back to real customers or accounts.

---

## License

The documentation, sample assets, and repository source files hosted in this GitHub repository are licensed under the **Apache License 2.0**. See the [`LICENSE`](LICENSE) file in this repository for full legal details.

The full downloadable commercial Excel workbook (`.xlsx`) distributed through [Theseus Workshop](https://www.theseusworkshop.com/l/dsgleu?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=crm-shopify-attribution) is governed by its applicable product purchase and usage terms.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your marketing attribution and budget decisions clearer, smoother, and more rewarding.
