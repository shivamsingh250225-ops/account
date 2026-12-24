# Interior Design & Showroom Accounting + BI Analytics Suite

Two production-grade, Excel-verified accounting & MIS workbooks bridging **commercial accounting** (Tally Prime, Busy, GST/TDS compliance under Income-tax Act 2025 Sec 393) with **BI & Data Analytics readiness** (Star Schema blueprints, SQL CTE/Window Function queries, Power BI DAX measures, and Python SciPy/scikit-learn starter pipelines).

Built by **Shivam Singh** — Online MBA (Analytics & Data Science + IT & FinTech), Manipal University Jaipur.

> **Disclaimer:** All company GSTINs, PANs, bank accounts, clients, vendors, invoices, and monetary values in these workbooks are **synthetic sample data** created purely for portfolio demonstration and operational template reuse.

---

## Repository Contents

```text
interior-showroom-accounting-bi-suite/
├── workbooks/
│   ├── Interior_Tomorrow_Accounting_Suite.xlsx   # 15 sheets (14 visible + hidden _Search_Engine)
│   └── Semblance_Showroom_Accounting_Suite.xlsx  # 16 sheets (15 visible + hidden _Search_Engine)
├── scripts/
│   ├── excel_utils.py                            # Styling, Indian ₹ format, charts & non-array Search Engine
│   ├── portfolio_guide_sheets.py                 # Future Role Roadmap & Build/Learning Guide generator
│   ├── portfolio_content.py                      # Role-specific blueprints, SQL/DAX/Python & formula dictionary
│   ├── build_interior_tomorrow.py                # Reproducible builder for Interior Tomorrow workbook
│   ├── build_semblance.py                        # Reproducible builder for Semblance workbook
│   └── verify_and_export.py                      # Real Excel COM rebuild, 0-error audit & PDF export QA
├── docs/                                         # High-res Excel-rendered PDF previews of dashboards & guides
├── README.md
└── LICENSE                                       # MIT License
```

---

## Workbook 1: Interior Tomorrow *(Interior Design & Project Operations)*
*15 sheets · 116 live search-indexed records · Warm Slate & Terracotta Bronze theme*

- **`Dashboard`** — 8 live KPI cards (Indian Lakh/Crore `₹` formatting), clickable navigation pills, 7 automated Action Alerts, Receivable Aging summary, and 5 aligned charts.
- **`Search_Filter`** — Universal zero-macro search bar (keyword + Module / Status / Project filters + dynamic `Asc`/`Desc` sort across Date, Amount, Balance, Party, Status, Module).
- **`Cash_Bank`** — HDFC Current, ICICI Project & Studio Petty Cash ledger with automated **Bank Reconciliation Statement (BRS)** (`Diff = ₹0`, tracks unpresented cheques).
- **`Sales_RA_Bills`** — B2B/B2C design consultancy milestones (*Concept, 3D, Working Drawings*) & turnkey **RA Bills**, auto **CGST/SGST vs IGST** split, retention/advance adj., aging buckets & E-Invoice/GSTR-1 tracking.
- **`Purchases`** — Vendor material bills with automated **3-Way Match Gate** (`PO + Challan + E-Way Bill ≥ ₹50,000`), GSTR-2B status, and overdue tracking.
- **`Inventory`** — Stock register linked live to `Purchases` via `SUMIFS` with valuation and `LOW STOCK` / `REORDER` alerts.
- **`Expense_PettyCash`** — Site & studio petty cash vouchers linked to project cost centers, ITC flags, and category chart.
- **`SubContractors`** — Carpentry, civil, electrical, false ceiling & plumbing RA bills with **5% security retention**, live **PAN lookup**, and **auto TDS (Sec 194C 1%/2%, 194J 2%/10%, or 20% when PAN missing — Sec 397(2))**.
- **`Vendors`** — Auto-aggregated payable ledgers, retention held, TDS deducted, GSTR-2B mismatches, and **MSME Sec 43B(h)** alerts.
- **`BOQ_Projects`** — Project-wise BOQ Budget vs live Actual Material + Sub-Con + Site Expense, `OVER BUDGET`/`WATCH`/`ON TRACK` flags, `DataBar` utilization, and margin %.
- **`GST_TDS_Compliance`** — Monthly **GSTR-1 / GSTR-2B ITC / GSTR-3B** liability calculator, SAC summary (`998391`, `9954`), TDS summary, and quarterly **Form 26Q** tracker.
- **`Future_Role_Roadmap`** — Career bridge (*Accountant → Project FP&A & BI Lead*), 5 planned portfolio projects, Star Schema/SQL/DAX/Python starter code, and 12-skill gap matrix + chart.
- **`Build_Learning_Guide`** — 8-step build walkthrough, 16-row live **Formula Dictionary** (*Excel ↔ SQL ↔ DAX ↔ Python*), `_Search_Engine` deep dive, 10 hands-on labs, and 4 STAR interview bullets.
- **`Settings_Lists`** — Centralized editable tax master (FY 2026–27 IT Act 2025 Sec 393), As-Of Date, Home State, retention %, dropdown lists & role SOP checklist.

---

## Workbook 2: Semblance Showroom *(Sleek Kitchens by Asian Paints & Fenesta Windows)*
*16 sheets · 128 live search-indexed records · Showroom Navy & Sleek Teal theme*

- **`Dashboard`** — 8 live KPI cards, **Sleek Kitchen vs Fenesta Windows vs Hardware** brand split, **B2B vs B2C** split, 6 Action Alerts, and 5 aligned charts.
- **`Search_Filter`** — Universal zero-macro search, filter (**Module / Status / Brand**), and dynamic sort console across 128 indexed records.
- **`Cash_Bank`** — Axis Showroom, POS/UPI Settlement & Petty Cash ledger with live **BRS reconciliation** (`Diff = ₹0`, tracks T+1 UPI settlements).
- **`Orders_Dispatch`** — Order-to-cash tracker with trade/promo discounts, **automated 90% Pre-Dispatch Payment Gate** (`CLEARED FOR DISPATCH` vs `HOLD - PAYMENT PENDING`), E-Way Bills & installation handover status.
- **`Sales_Billing`** — B2B/B2C tax invoices tracking *List Quote → Trade/Promo Discounts → Taxable → Auto CGST/SGST vs IGST → Factory Cost → Gross Margin ₹ & %*.
- **`Purchases`** — Inter-state IGST factory bills (*Asian Paints – Sleek*, *DCM Shriram – Fenesta*) + local hardware procurement linked to `Inventory` & `Principals_Rebate`.
- **`Inventory`**, **`Expense_PettyCash`**, **`Vendors`**, **`GST_TDS_Compliance`** *(HSN `9403`, `3920`, `3925`, `7610`, `8302`, `9954` + Form 26Q for 194H)*, **`Settings_Lists`**.
- **`Principals_Rebate`** — **Asian Paints (Sleek)** & **DCM Shriram (Fenesta)** ledger reconciliation covering credit notes, warranty claims, turnover incentives, scheme rebates, and SOA variance aging.
- **`Architect_Comm`** — Realization-gated architect/designer referral payouts with **auto TDS Sec 194H (2%)** or **20% when PAN is missing**.
- **`Future_Role_Roadmap`** — Career bridge (*Accountant → Retail/Pricing BI Analyst*), 5 portfolio projects (Pocket-Margin Waterfall, Pre-Dispatch ML Risk, Principal What-If Rebate Simulator, Architect LTV Funnel, ABC Stock Velocity), Star Schema/SQL/DAX/Python code & skill-gap chart.
- **`Build_Learning_Guide`** — Full 8-step guide, 16-row Formula Dictionary (*Excel ↔ SQL ↔ DAX ↔ Python*), `_Search_Engine` deep dive, 10 hands-on labs & 4 STAR bullets.

---

## Key Technical Highlights
- **Zero-Macro Universal Search & Sort Engine (`_Search_Engine`)**: Stacks all operational tabs (SQL `UNION ALL` pattern), builds a unified uppercase haystack, applies boolean `PassFilter`, ranks via non-array `COUNTIFS` with deterministic `RowID` tie-breaking, and pulls records with `INDEX/MATCH` — compatible with Excel 2016–365, LibreOffice, Google Sheets & Excel Mobile with **no `_xlfn.FILTER`/`SORT` `#NAME?` errors and no VBA prompts**.
- **Automated Excel COM Quality Audit**: Every sheet in both workbooks is programmatically rebuilt and audited via Microsoft Excel 16.0 (`win32com`) confirming **`0` formula errors** (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`), **`₹0` BRS variance**, **non-negative inventory**, and PDF visual verification.
- **Reproducible Build**:
  ```bash
  pip install openpyxl pywin32
  python scripts/build_interior_tomorrow.py
  python scripts/build_semblance.py
  python scripts/verify_and_export.py   # Windows + Microsoft Excel required for COM audit
  ```

---

## Author
**Shivam Singh** — Lucknow, Uttar Pradesh, India
- GitHub: [github.com/shivamsingh250225-ops](https://github.com/shivamsingh250225-ops)
- LinkedIn: [linkedin.com/in/shivam-singh-193973319](https://www.linkedin.com/in/shivam-singh-193973319)
- Email: `shivamsingh250225@gmail.com`

---
*Licensed under the MIT License.*
