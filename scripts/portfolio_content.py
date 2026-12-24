"""
Company-specific content configs for Future_Role_Roadmap & Build_Learning_Guide
tailored to Shivam Singh's Data Analytics + FinTech MBA resume.
"""
from excel_utils import FMT_INR_CUR, FMT_INR_NUM, FMT_PCT, FMT_INT

IT_FUTURE_CFG = {
    'company': 'INTERIOR TOMORROW',
    'subtitle': 'From Accountant (Interior Design & Project Ops) → Project FP&A, Commercial BI & FinTech Analytics Lead • Aligned to Online MBA + GitHub DAP Profile',
    'career_path': 'Now: Accountant (Interior Design & BOQ Ops, Tally/Busy)  →  6 Mo: Data Analytics Intern / Junior BI Analyst (SQL + Power BI + Python)  →  12–18 Mo: Commercial / Project FP&A Analytics Lead (AEC & Interior FinTech)',
    'live_kpis': [
        ('Live Active Projects', '=COUNTA(BOQ_Projects!A11:A16)', FMT_INT, '="BOQ Budget: ₹"&TEXT(SUM(BOQ_Projects!M11:M16),"#,##0")'),
        ('Live Overdue AR Rate', '=IFERROR(SUMIFS(Sales_RA_Bills!V11:V32,Sales_RA_Bills!Z11:Z32,"Overdue")/SUM(Sales_RA_Bills!T11:T32),0)', FMT_PCT, '=COUNTIF(BOQ_Projects!T11:T16,"OVER BUDGET")&" Projects Over BOQ"'),
    ],
    'future_responsibilities': [
        ('Project Cost & BOQ Control',
         'Track BOQ vs actual site expenses manually in Excel ledgers & Tally cost centers.',
         'Build automated Power Query → SQL Star Schema pipelines computing real-time Burn Rate %, EAC/ETC overrun forecasts & automated variance alerts.',
         'Power Query M • SQL Server • DAX', 'Cut BOQ Overruns ≥ 10%'),
        ('Billing & Working Capital',
         'Generate B2B/B2C design & RA invoices; follow up overdue receivables weekly.',
         'Deploy DSO tracking & Python Logistic Regression scoring overdue-invoice risk >30 days (mirroring your Lending Club DAP default model!).',
         'Python (scikit-learn) • Power BI', 'ROC-AUC > 0.72 | DSO ↓'),
        ('Vendor & Sub-Con Controls',
         'Verify PO/Challan/E-Way bills, advance adjustments, retention holds & TDS 194C/J.',
         'Create automated 3-Way Match ETL audit logs (10+ cleaning/validation rules) + MSME 43B(h) cash-flow risk dashboards & Vendor Reliability Scores.',
         'SQL ETL Audit • Views • DAX', '0 Unverified Payouts'),
        ('GST & Tax Intelligence',
         'Reconcile GSTR-2A/2B vs Purchase Register; prepare monthly 1/3B & Form 26Q.',
         'Automate fuzzy invoice-matching (pandas/SQL) predicting blocked ITC leakage & supplier filing compliance tiers for proactive vendor holds.',
         'Python (pandas) • SQL CTEs', '100% Eligible ITC Claim'),
        ('Executive Decision Support',
         'Share static monthly Tally summaries & Excel tables with architects/directors.',
         'Own 3-page interactive Power BI Executive Reports (ROI %, Margin Bridge, Cash Forecast, Rolling 3M Trends) + AI-assisted narrative summaries.',
         'Power BI • TMDL • AI Analytics', 'Live MIS (<5 min refresh)'),
    ],
    'projects': [
        {
            'id': 'FP-IT-01',
            'title': 'BOQ Cost-Overrun & Profitability Star Schema',
            'source': 'BOQ_Projects + Purchases + SubContractors + Expenses → dw.fact_project_costs + 4 dims',
            'stack': 'Excel PQ, SQL Server 2022, Power BI',
            'method': 'Star Schema + 15 DAX Measures (EAC, Burn %, Margin Bridge, 3M Rolling Cost)',
            'impact': 'Live project-level profitability drilldown for architects & founders; GitHub case study #4.',
            'priority': 'P1 - Flagship',
            'timeline': 'Jan – Feb 2027 (Wks 1–5)',
            'bridge': 'Mirrors DAP Star Schema',
            'status': 'In Progress',
            'pct': 0.25,
        },
        {
            'id': 'FP-IT-02',
            'title': 'Client Overdue Invoice & AR Risk Predictor',
            'source': 'Sales_RA_Bills (B2B/B2C stage, aging, project value, past delay)',
            'stack': 'Python (pandas, SciPy, scikit-learn)',
            'method': 'Chi-Square (Overdue vs Stage/Seg) + Logistic Regression (ROC-AUC > 0.70)',
            'impact': 'Early warning score flagging RA bills likely to slip past 30 days; reduces working capital lock.',
            'priority': 'P1 - Flagship',
            'timeline': 'Feb – Mar 2027 (Wks 6–9)',
            'bridge': 'Mirrors DAP LogReg',
            'status': 'Idea',
            'pct': 0.10,
        },
        {
            'id': 'FP-IT-03',
            'title': 'Automated 3-Way Match & GSTR-2B ITC Auditor',
            'source': 'Purchases + Vendors + GST_TDS_Compliance (PO/Challan/E-Way/2B)',
            'stack': 'MySQL, SQL Views, Power Query M',
            'method': 'ETL Audit Table (10 validation rules), fuzzy supplier match, ITC-at-risk tracker',
            'impact': 'Prevents ₹30k–₹2L/mo blocked ITC & catches MSME 45-day Sec 43B(h) exposures before FY close.',
            'priority': 'P2 - Core',
            'timeline': 'Mar – Apr 2027 (Wks 10–13)',
            'bridge': 'Tax + SQL ETL Audit',
            'status': 'Idea',
            'pct': 0.05,
        },
        {
            'id': 'FP-IT-04',
            'title': 'Sub-Contractor Trade & Retention Cash Forecast',
            'source': 'SubContractors + Cash_Bank (194C/194J, retention release dates)',
            'stack': 'MySQL CTEs, Window Fn, Power BI',
            'method': 'LAG() MoM burn, RANK() top contractors, cumulative retention-liability forecast',
            'impact': '12-month cash outflow projection including retention releases & quarterly TDS Form 26Q spikes.',
            'priority': 'P2 - Core',
            'timeline': 'Apr – May 2027 (Wks 14–16)',
            'bridge': 'Mirrors Sales Pipeline',
            'status': 'Idea',
            'pct': 0.0,
        },
        {
            'id': 'FP-IT-05',
            'title': 'Site Material ABC & Reorder Velocity Analysis',
            'source': 'Inventory + Purchases (16+ SKUs, Godown vs Direct-to-Site)',
            'stack': 'Excel Pivot, Tableau, Power BI',
            'method': 'ABC Pareto (80/20 stock value), Days-of-Cover, reorder anomaly dashboard',
            'impact': 'Cuts idle godown cash & eliminates urgent site-delay stockouts (Mirrors Blinkit 8,523 SKU study).',
            'priority': 'P3 - Stretch',
            'timeline': 'May – Jun 2027 (Wks 17–20)',
            'bridge': 'Mirrors Blinkit Project',
            'status': 'Idea',
            'pct': 0.0,
        },
    ],
    'code_star': (
        "Schema: dw_interior_tomorrow  (Power BI 1:* Single-Dir)\n"
        "• fact_project_txn (txn_key, date_key, project_key,\n"
        "    vendor_key, cost_head_key, txn_type, taxable_amt,\n"
        "    gst_amt, retention_amt, tds_amt, paid_amt, status)\n"
        "• dim_project (project_key, project_id, client, type,\n"
        "    location, lead_architect, boq_budget, contract_val)\n"
        "• dim_vendor  (vendor_key, name, trade, pan_avail, msme)\n"
        "• dim_date    (date_key, month, quarter, fy_label)\n"
        "• dim_cost_head (head_key, module, category, hsn_sac)"
    ),
    'code_sql': (
        "WITH monthly_proj AS (\n"
        "  SELECT p.project_id, d.month_lbl,\n"
        "         SUM(f.taxable_amt) AS actual_cost,\n"
        "         p.boq_budget\n"
        "  FROM dw.fact_project_txn f\n"
        "  JOIN dw.dim_project p ON f.project_key = p.project_key\n"
        "  JOIN dw.dim_date d    ON f.date_key = d.date_key\n"
        "  WHERE f.txn_type IN ('PURCHASE','SUBCON','EXPENSE')\n"
        "  GROUP BY p.project_id, d.month_lbl, p.boq_budget\n"
        ")\n"
        "SELECT *, SUM(actual_cost) OVER(\n"
        "  PARTITION BY project_id ORDER BY month_lbl) AS cum_cost,\n"
        "  RANK() OVER(ORDER BY actual_cost DESC) AS spend_rank\n"
        "FROM monthly_proj;"
    ),
    'code_dax': (
        "Total BOQ := SUM(dim_project[boq_budget])\n"
        "Actual Cost := CALCULATE(SUM(fact_project_txn[taxable_amt]),\n"
        "  fact_project_txn[txn_type] IN {\"PURCHASE\",\"SUBCON\",\"EXPENSE\"})\n"
        "BOQ Burn % := DIVIDE([Actual Cost], [Total BOQ], 0)\n"
        "Gross Margin % := DIVIDE([Billed ExGST]-[Actual Cost],[Billed ExGST])\n"
        "Cost 3M Avg := AVERAGEX(\n"
        "  DATESINPERIOD(dim_date[date], MAX(dim_date[date]), -3, MONTH),\n"
        "  [Actual Cost])\n"
        "Overdue AR % := DIVIDE([Overdue AR], [Net Receivable], 0)"
    ),
    'code_python': (
        "import pandas as pd\n"
        "from scipy.stats import chi2_contingency\n"
        "from sklearn.linear_model import LogisticRegression\n"
        "from sklearn.metrics import roc_auc_score\n"
        "\n"
        "df = pd.read_excel('Interior_Tomorrow_Accounting_Suite.xlsx',\n"
        "                   sheet_name='Sales_RA_Bills', skiprows=9)\n"
        "df['is_overdue'] = (df['Status'] == 'Overdue').astype(int)\n"
        "ct = pd.crosstab(df['Milestone / Stage'], df['is_overdue'])\n"
        "chi2, p, _, _ = chi2_contingency(ct)  # Test delay vs stage\n"
        "# Fit LogReg on [Taxable Amt, Seg_B2B, Stage] -> ROC-AUC!"
    ),
}

SM_FUTURE_CFG = {
    'company': 'SEMBLANCE SHOWROOM',
    'subtitle': 'From Accountant (Sleek Kitchen & Fenesta Sales/Ops) → Retail/Channel Sales Analytics, Pricing & Margin BI Analyst • MBA + DAP Profile',
    'career_path': 'Now: Accountant (Sleek & Fenesta Showroom Ops, Tally/E-Way)  →  6 Mo: Data Analytics Intern / Retail BI Analyst (SQL + Power BI + Python)  →  12–18 Mo: Commercial Pricing, Margin & Channel Analytics Lead',
    'live_kpis': [
        ('Live Gross Margin %', '=IFERROR(SUM(Sales_Billing!W11:W30)/SUM(Sales_Billing!O11:O30),0)', FMT_PCT, '="Gross Margin: ₹"&TEXT(SUM(Sales_Billing!W11:W30),"#,##0")'),
        ('Dispatch Holds Active', '=COUNTIF(Orders_Dispatch!Q11:Q28,"HOLD*")', FMT_INT, '=COUNTIF(Principals_Rebate!L12:L23,"<>RECONCILED")&" Unreconciled Principal Claims"'),
    ],
    'future_responsibilities': [
        ('Pricing, Discount & Margin BI',
         'Track quotation trade discounts, promo schemes & factory vs client billing in Excel.',
         'Build discount-elasticity & pocket-margin waterfall models (List Price → Trade Disc → Promo → Rebate → Arch Comm → Net Margin!).',
         'SQL Views • DAX • Python', 'Protect Margin +2–4%'),
        ('Order-to-Cash Risk Control',
         'Check 90% pre-dispatch payment gate & track installation handovers manually.',
         'Deploy automated Dispatch-Hold alerts + Python ML predicting delayed installations & post-install balance defaults (ROC-AUC > 0.72).',
         'Python (sklearn) • Power BI', 'Zero Unpaid Dispatches'),
        ('Principal Rebate Optimization',
         'Reconcile Asian Paints (Sleek) & DCM Shriram (Fenesta) credit notes & incentives.',
         'Create What-If slab simulators in Power BI showing exact incremental order volume needed to unlock next quarterly turnover incentive tier!',
         'Power BI What-If • DAX', 'Max Turnover Bonus ₹'),
        ('Inventory & SKU Velocity',
         'Track showroom displays, hardware (Hafele/Ebco) & warehouse stock manually.',
         'Apply ABC/XYZ segmentation, sell-through rates & safety-stock formulas directly mirroring your Blinkit 8,523 SKU Retail Analytics project.',
         'Tableau • Power BI • SQL', 'Cut Dead Stock ≥ 15%'),
        ('Architect Channel Attribution',
         'Calculate referral payouts manually post realization; apply TDS Sec 194H (2%).',
         'Model Architect LTV, brand mix, conversion rate & CAC-to-Margin ROI rankings via SQL CTEs/Window Functions (RANK, LAG MoM growth).',
         'MySQL CTEs • Power BI', 'Top-10 Partner Focus'),
    ],
    'projects': [
        {
            'id': 'FP-SM-01',
            'title': 'Sleek vs Fenesta Pocket-Margin & Discount Analytics',
            'source': 'Sales_Billing + Orders_Dispatch + Principals_Rebate + Architect_Comm',
            'stack': 'MySQL, Power BI (DAX), Excel PQ',
            'method': 'Waterfall Margin Model: Quote → Disc → Promo → Factory → Rebate → Comm',
            'impact': 'Exposes margin leakage on B2B builder deals vs B2C retail homeowners; GitHub flagship #4.',
            'priority': 'P1 - Flagship',
            'timeline': 'Jan – Feb 2027 (Wks 1–5)',
            'bridge': 'Mirrors Sales Pipeline',
            'status': 'In Progress',
            'pct': 0.25,
        },
        {
            'id': 'FP-SM-02',
            'title': 'Pre-Dispatch Default & Payment-Delay Predictor',
            'source': 'Orders_Dispatch (B2B/B2C, Brand, Adv %, Discount %, Architect)',
            'stack': 'Python (pandas, SciPy, scikit-learn)',
            'method': 'Welch t-test (Discount % B2B vs B2C) + Logistic Regression for BALANCE DUE risk',
            'impact': 'Automated payment-risk score at booking time; ties directly to zero revenue leakage.',
            'priority': 'P1 - Flagship',
            'timeline': 'Feb – Mar 2027 (Wks 6–9)',
            'bridge': 'Mirrors DAP LogReg',
            'status': 'Idea',
            'pct': 0.10,
        },
        {
            'id': 'FP-SM-03',
            'title': 'Principal Turnover-Incentive What-If Simulator',
            'source': 'Purchases + Principals_Rebate (Asian Paints-Sleek & DCM Shriram-Fenesta)',
            'stack': 'Power BI (What-If Params, DAX), SQL',
            'method': 'Dynamic slab thresholds, accrued vs SOA variance, expected cash credit timing',
            'impact': 'Guides sales team on month-end push orders to unlock higher 3%–5% principal rebates.',
            'priority': 'P2 - Core',
            'timeline': 'Mar – Apr 2027 (Wks 10–13)',
            'bridge': 'FinTech Deal Modeling',
            'status': 'Idea',
            'pct': 0.05,
        },
        {
            'id': 'FP-SM-04',
            'title': 'Architect Referral Funnel & LTV Ranking Pipeline',
            'source': 'Architect_Comm + Orders_Dispatch (14+ referrals, Brand split, TDS 194H)',
            'stack': 'MySQL CTEs, Window Fn, Power BI',
            'method': 'RANK() partners by Net Margin, LAG() MoM order growth, 194H PAN-audit alerts',
            'impact': 'Ranks highest-ROI architect partners & tracks unpaid-client commission holds.',
            'priority': 'P2 - Core',
            'timeline': 'Apr – May 2027 (Wks 14–16)',
            'bridge': 'Mirrors Sales Pipeline',
            'status': 'Idea',
            'pct': 0.0,
        },
        {
            'id': 'FP-SM-05',
            'title': 'Hardware & Display Stock Velocity (ABC / Tableau)',
            'source': 'Inventory + Purchases (Sleek lots, Fenesta units, Hafele/Ebco hardware)',
            'stack': 'Excel Pivot, Tableau, Power BI',
            'method': 'ABC Pareto, turnover ratio, reorder-point simulation by warehouse rack',
            'impact': 'Prevents stockouts on fast-moving tandem boxes/gaskets (Blinkit-style retail dashboard).',
            'priority': 'P3 - Stretch',
            'timeline': 'May – Jun 2027 (Wks 17–20)',
            'bridge': 'Mirrors Blinkit Project',
            'status': 'Idea',
            'pct': 0.0,
        },
    ],
    'code_star': (
        "Schema: dw_semblance_showroom  (Power BI 1:*)\n"
        "• fact_orders (order_key, date_key, brand_key,\n"
        "    cust_key, arch_key, quote_val, trade_disc_pct,\n"
        "    promo_disc, net_sales, factory_cost, gst_amt,\n"
        "    adv_recd, disp_recd, arch_comm, rebate_alloc)\n"
        "• dim_brand     (brand_key, brand, principal, hsn)\n"
        "• dim_customer  (cust_key, name, seg_b2b_b2c, state)\n"
        "• dim_architect (arch_key, name, firm, pan_avail)\n"
        "• dim_date      (date_key, month, qtr, fy_label)"
    ),
    'code_sql': (
        "WITH brand_monthly AS (\n"
        "  SELECT b.brand, d.month_lbl,\n"
        "         SUM(f.net_sales) AS sales,\n"
        "         SUM(f.net_sales - f.factory_cost) AS margin\n"
        "  FROM dw.fact_orders f\n"
        "  JOIN dw.dim_brand b ON f.brand_key = b.brand_key\n"
        "  JOIN dw.dim_date d  ON f.date_key = d.date_key\n"
        "  GROUP BY b.brand, d.month_lbl\n"
        ")\n"
        "SELECT *, LAG(sales) OVER(\n"
        "  PARTITION BY brand ORDER BY month_lbl) AS prev_sales,\n"
        "  ROUND((sales-LAG(sales) OVER(PARTITION BY brand\n"
        "    ORDER BY month_lbl))/NULLIF(LAG(sales) OVER(\n"
        "    PARTITION BY brand ORDER BY month_lbl),0)*100,1) AS mom_pct\n"
        "FROM brand_monthly;"
    ),
    'code_dax': (
        "Net Sales := SUM(fact_orders[net_sales])\n"
        "Factory Cost := SUM(fact_orders[factory_cost])\n"
        "Pocket Margin := [Net Sales] - [Factory Cost]\n"
        "  + SUM(fact_rebates[book_claim]) - SUM(fact_comm[gross_comm])\n"
        "Pocket Margin % := DIVIDE([Pocket Margin], [Net Sales], 0)\n"
        "Avg Trade Disc % := AVERAGE(fact_orders[trade_disc_pct])\n"
        "Dispatch Hold Count := CALCULATE(COUNTROWS(fact_orders),\n"
        "  fact_orders[dispatch_gate] = \"HOLD - PAYMENT PENDING\")"
    ),
    'code_python': (
        "import pandas as pd\n"
        "from scipy.stats import ttest_ind\n"
        "from sklearn.linear_model import LogisticRegression\n"
        "\n"
        "df = pd.read_excel('Semblance_Showroom_Accounting_Suite.xlsx',\n"
        "                   sheet_name='Sales_Billing', skiprows=9)\n"
        "b2b = df.loc[df['Seg']=='B2B', 'Trade %']\n"
        "b2c = df.loc[df['Seg']=='B2C', 'Trade %']\n"
        "t, p = ttest_ind(b2b, b2c, equal_var=False)  # Welch t-test!\n"
        "print(f'B2B vs B2C Discount gap: t={t:.2f}, p={p:.4f}')"
    ),
}

# Shared formula dictionary builders (exact live formulas referencing EACH workbook's real cells!)
def make_it_guide_cfg():
    return {
        'company': 'INTERIOR TOMORROW',
        'step5_desc': 'Built 3-Way Match Gate (PO + Challan + E-Way ≥ ₹50k), auto CGST/SGST vs IGST split, auto Missing-PAN 20% TDS, Retention Hold %, Aging Buckets, BRS Diff = ₹0 & BOQ OVER BUDGET alerts.',
        'step5_ref': 'Purchases • SubContractors • Cash_Bank',
        'formula_dict': [
            (1, 'SUMIFS (Multi-Filter Sum)', '=SUMIFS(Sales!L:L, Sales!D:D, "IT-P01")', 'BOQ, Vendors, GST', 'Adds numbers matching 1 or more conditions (like SQL WHERE + GROUP BY).', 'SELECT SUM(amt) FROM t WHERE proj=\'IT-P01\'', 'CALCULATE(SUM(t[amt]), t[proj]="IT-P01")', 'df.loc[df.proj=="IT-P01","amt"].sum()', '=SUMIFS(Sales_RA_Bills!$L$11:$L$32,Sales_RA_Bills!$D$11:$D$32,"IT-P01")', FMT_INR_CUR, 'Core'),
            (2, 'COUNTIFS (Multi-Filter Count)', '=COUNTIFS(Purchases!E:E, V, Purchases!X:X, "Mismatch")', 'Vendors, Search', 'Counts rows satisfying multiple rules; powers overdue & 2B mismatch alerts.', 'SELECT COUNT(*) FROM t WHERE x=1 AND y=2', 'CALCULATE(COUNTROWS(t), t[x]=1)', '((df.x==1)&(df.y==2)).sum()', '=COUNTIFS(Purchases!$X$11:$X$34,"Mismatch")', FMT_INT, 'Core'),
            (3, 'SUBTOTAL(109 / 103)', '=SUBTOTAL(109, R11:R32)', 'KPI Bars', 'Sums (109) or counts (103) ONLY visible filtered rows—ignores hidden rows!', 'Dynamic WHERE filter in BI slicer', 'SUM() inside slicer context', 'df[mask].amt.sum()', '=SUBTOTAL(109,Sales_RA_Bills!R11:R32)', FMT_INR_CUR, 'Core'),
            (4, '3-Way Match Gate', '=IF(AND(PO<>"",CH<>"",OR(Bill<50000,EWB<>"")),"VERIFIED","HOLD")', 'Purchases!W', 'Combines IF+AND+OR to enforce PO+Challan (+E-Way if bill ≥ ₹50k) before payout.', 'CASE WHEN po IS NOT NULL ... END', 'IF(AND(...),"VERIFIED","HOLD")', 'np.where(cond,"VERIFIED","HOLD")', '=COUNTIF(Purchases!W11:W34,"HOLD*")&" Holds"', '@', 'Intermediate'),
            (5, 'Auto CGST/SGST vs IGST', '=IF(POS=HomeState, ROUND(Tax*Rate/2,0), 0)', 'Sales / Pur.', 'Checks Place of Supply vs Settings!$C$7 (UP 09) to split intra vs inter-state GST.', 'CASE WHEN pos=home THEN amt*r/2 ELSE 0', 'IF([POS]=[Home],[Amt]*[R]/2,0)', 'np.where(df.pos==home, amt*r/2, 0)', '=SUM(Sales_RA_Bills!P11:P32)', FMT_INR_CUR, 'Core'),
            (6, 'VLOOKUP + 20% PAN Rule', '=IF(PAN="No", 0.20, VLOOKUP(Sec, TaxMaster, 3, FALSE))', 'SubContractors!O', 'Looks up TDS rate from Settings; auto-overrides to 20% (Sec 397(2)) if PAN missing!', 'LEFT JOIN tds_master USING(sec)', 'LOOKUPVALUE(tds[rate],tds[sec],[sec])', 'df.merge(tds, on="sec", how="left")', '=COUNTIF(SubContractors!N11:N26,"No")&" No-PAN"', '@', 'Intermediate'),
            (7, 'INDEX + MATCH Lookup', '=IFERROR(INDEX(Col, MATCH(Rank, RankCol, 0)), "")', 'Search_Filter', 'Superior to VLOOKUP: looks LEFT or RIGHT, never breaks if columns move!', 'JOIN / WHERE rank = k', 'LOOKUPVALUE() / RELATED()', 'df.set_index("rank").loc[k, col]', '=INDEX(BOQ_Projects!B11:B16,MATCH("IT-P02",BOQ_Projects!A11:A16,0))', '@', 'Intermediate'),
            (8, 'SEARCH + ISNUMBER', '=IF(ISNUMBER(SEARCH(kw, text)), 1, 0)', 'Search Bars', 'Case-insensitive substring finder; returns position number if found, else error.', 'WHERE UPPER(col) LIKE \'%KW%\'', 'CONTAINSSTRING(col, kw)', 'df.col.str.contains(kw, case=False)', '=SUMPRODUCT(--ISNUMBER(SEARCH("Avadh",Purchases!E11:E34)))&" Avadh"', '@', 'Intermediate'),
            (9, 'Non-Array Dynamic Rank', '=COUNTIFS(P,1,K,"<"&K2)+COUNTIFS(P,1,K,K2,ID,"<"&ID2)+1', '_Search_Engine', 'Ranks matching rows Asc/Desc with deterministic tie-breaker. ZERO #NAME? risk!', 'ROW_NUMBER() OVER (ORDER BY k, id)', 'RANKX(FILTER(...), [k])', 'df.sort_values([k,id]).reset_index()', '=MAX(_Search_Engine!V2:V117)&" Ranked"', '@', 'Advanced'),
            (10, 'Running Balance', '=OpenBal + SUM($K$13:K13) - SUM($L$13:L13)', 'Cash_Bank!M', 'Anchored start ($K$13) + sliding end (K13) creates cumulative balance per row.', 'SUM(in-out) OVER (ORDER BY dt)', 'CALCULATE([Net], dt<=MAX(dt))', '(df.inf-df.outf).cumsum()+op', '=Cash_Bank!M42', FMT_INR_CUR, 'Intermediate'),
            (11, 'Automated BRS Check', '=ROUND(Book + UnreconNet - BankStmt, 0)', 'Cash_Bank!P6:P9', 'Verifies Book + Uncleared Outflows − Uncleared Inflows = Bank Statement balance.', 'Reconciliation View / CTE', 'Book + Uncleared - BankStmt', 'round(book+unrec-bank, 0)', '=Cash_Bank!P9', FMT_INR_CUR, 'Core'),
            (12, 'TEXT Month Bucketing', '=TEXT(B11, "mmm-yy")', 'Col C (all tabs)', 'Standardizes any date into "Apr-26" text key for monthly SUMIFS & charts.', 'FORMAT(dt, \'MMM-yy\')', 'FORMAT([Date], "mmm-yy")', 'df.dt.dt.strftime("%b-%y")', '=TEXT(Settings_Lists!C6,"mmm-yy")', '@', 'Core'),
            (13, 'Aging Days & Buckets', '=IF(Bal<=0,0,MAX(0,AsOf-DueDate))', 'Sales_RA_Bills', 'Compares Due Date against editable Settings!$C$6 to bucket Current/1-30/31-60/90+.', 'DATEDIFF(day, due_dt, @asof)', 'DATEDIFF(due_dt, asof, DAY)', '(asof - df.due_dt).dt.days', '=MAX(Sales_RA_Bills!X11:X32)&" max d"', '@', 'Core'),
            (14, 'BOQ Variance & Alert', '=IF(Actual>BOQ,"OVER BUDGET",IF(Used>=0.85,"WATCH","ON TRACK"))', 'BOQ_Projects!T', 'Nested IF traffic light catching cost overruns (>100%) & watch projects (≥85%).', 'CASE WHEN act>boq THEN \'OVER\'... END', 'SWITCH(TRUE(), act>boq,"OVER",...)', 'np.select([act>boq, used>=.85],...)', '=COUNTIF(BOQ_Projects!T11:T16,"OVER BUDGET")&" Over"', '@', 'Core'),
            (15, 'IFERROR Defensive Wrap', '=IFERROR(Margin / Billed, 0)', 'Margin %, Search', 'Catches #DIV/0! or #N/A cleanly and returns 0 or "" instead of ugly errors.', 'NULLIF(denom, 0) / COALESCE', 'DIVIDE(num, denom, 0)', 'np.where(d!=0, n/d, 0)', '=IFERROR(SUM(BOQ_Projects!W11:W16)/SUM(BOQ_Projects!U11:U16),0)', FMT_PCT, 'Core'),
            (16, 'SUMPRODUCT Search Sum', '=SUMPRODUCT(--ISNUMBER(SEARCH(kw,rng)), Amt)', 'Inline Search Bar', 'Converts TRUE/FALSE flags to 1/0 (via --) and sums matching amounts dynamically!', 'SUM(CASE WHEN LIKE... THEN amt END)', 'CALCULATE(SUM(), CONTAINSSTRING)', 'df.loc[mask, "amt"].sum()', '=SUM(Sales_RA_Bills!L11:L32)', FMT_INR_CUR, 'Advanced'),
        ],
        'labs': [
            ('LAB-01', 'Beginner', 'Change Settings_Lists!C6 (As-Of Date) to 2027-01-31 and check Dashboard.', 'Aging buckets shift forward; Dec invoices move to Overdue automatically.', 'Parameters', 'Pending'),
            ('LAB-02', 'Beginner', 'Go to Purchases → type "Avadh" in the amber QUICK SEARCH box.', 'All 4 Avadh Timbers rows light up gold; Matches = 4; clear to reset.', 'CF + Search', 'Pending'),
            ('LAB-03', 'Beginner', 'Filter Sales_RA_Bills Segment ▼ to "B2B" only.', 'Top KPI cards (SUBTOTAL) immediately switch to B2B totals only!', 'Tables', 'Pending'),
            ('LAB-04', 'Intermediate', 'On Vendors, flip any active contractor PAN? to "No" & check SubContractors.', 'Their TDS Rate jumps to 20.0% automatically via VLOOKUP + IF rule.', 'VLOOKUP', 'Pending'),
            ('LAB-05', 'Intermediate', 'On Purchases, erase E-Way Bill on a bill ≥ ₹50,000.', '3-Way Match flips red to "HOLD - Missing Doc" & Dashboard alert rises +1.', 'Internal Ctrl', 'Pending'),
            ('LAB-06', 'Intermediate', 'On Search_Filter, pick Module="Purchases", Status="Overdue", Sort="Balance" Desc.', 'Ranks exact overdue vendor bills from highest balance to lowest live.', 'INDEX/MATCH', 'Pending'),
            ('LAB-07', 'Intermediate', 'Unhide _Search_Engine tab (right-click any tab → Unhide) & trace row 2.', 'Trace Col O (haystack) → P (1/0) → Q/R (sort key) → T/U/V (rank). Re-hide!', 'Architecture', 'Pending'),
            ('LAB-08', 'Advanced', 'Change Place of Supply on Sales_RA_Bills row 11 to "Delhi (07)".', 'CGST/SGST auto-zero out and full 18% moves to IGST; GST Hub updates!', 'Tax Logic', 'Pending'),
            ('LAB-09', 'Advanced', 'Connect this .xlsx in Excel Power Query / Power BI Desktop → unpivot into Star Schema.', 'Builds your dim_project + fact_project_txn ready for 15+ DAX measures.', 'Power BI', 'Pending'),
            ('LAB-10', 'Advanced', 'Load Sales_RA_Bills into Python (pandas) and run Chi-Square + Logistic Regression.', 'Recreate your Lending Club DAP workflow on real Lucknow interior data!', 'Python ML', 'Pending'),
        ],
        'star_points': [
            ('STAR 1 • BOQ Analytics', 'Built structured Excel cost-center ledgers & Tally links tracking ₹1.57 Cr active BOQ vs actual Material/Sub-Con/Site costs with automated OVER BUDGET (>100%) and WATCH (≥85%) gates, giving architects real-time margin visibility.'),
            ('STAR 2 • Tax & 3-Way Ctrl', 'Automated PO + Challan + E-Way (≥₹50k) 3-Way Match verification, intra/inter-state CGST/SGST/IGST splits, Missing-PAN 20% TDS overrides (Sec 397(2)/194C/194J), and GSTR-2B ITC mismatch flags to eliminate compliance leakage.'),
            ('STAR 3 • Zero-Macro Search', 'Engineered a universal 116-record Search, Filter & Sort console using pure classic Excel formulas (SEARCH, typed COUNTIFS tie-breaker rank, INDEX/MATCH) compatible across Excel 2016–365, Google Sheets & mobile with zero VBA risk.'),
            ('STAR 4 • Accounting → BI', 'Bridges commercial domain knowledge directly into SQL Server Star Schemas, Power BI DAX measures, and Python SciPy/scikit-learn risk modeling—combining MBA (Analytics + IT & FinTech) rigor with real business data.'),
        ],
    }


def make_sm_guide_cfg():
    return {
        'company': 'SEMBLANCE SHOWROOM',
        'step5_desc': 'Built 90% Pre-Dispatch Payment Gate (prevents unpaid factory dispatch!), auto CGST/SGST vs IGST split, auto TDS Sec 194H (2% / 20% no-PAN), Principal SOA Variance check & BRS Diff = ₹0.',
        'step5_ref': 'Orders_Dispatch • Principals_Rebate • Arch_Comm',
        'formula_dict': [
            (1, 'SUMIFS (Brand Rollup)', '=SUMIFS(Sales!O:O, Sales!I:I, "Sleek Kitchen")', 'Dashboard, Vendors', 'Adds sales/costs matching Brand/Principal criteria (like SQL WHERE + GROUP BY).', 'SELECT SUM(sales) FROM t WHERE brand=\'Sleek\'', 'CALCULATE(SUM(t[sales]), t[brand]="Sleek")', 'df.loc[df.brand=="Sleek","sales"].sum()', '=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$I$11:$I$30,"Sleek Kitchen")', FMT_INR_CUR, 'Core'),
            (2, 'COUNTIFS (Alerts/Ranks)', '=COUNTIFS(Orders!Q:Q, "HOLD*")', 'Dashboard, Vendors', 'Counts pattern matches (* wildcard) to detect Dispatch Holds & 2B mismatches.', 'SELECT COUNT(*) FROM t WHERE g LIKE \'HOLD%\'', 'CALCULATE(COUNTROWS(t), ...)', 'df.gate.str.startswith("HOLD").sum()', '=COUNTIFS(Orders_Dispatch!Q11:Q28,"HOLD*")', FMT_INT, 'Core'),
            (3, 'SUBTOTAL(109 / 103)', '=SUBTOTAL(109, O11:O30)', 'KPI Bars', 'Sums (109) or counts (103) ONLY visible filtered rows—reacts to ▼ slicers!', 'Dynamic BI slicer filter', 'SUM() inside slicer context', 'df[mask].net_sales.sum()', '=SUBTOTAL(109,Sales_Billing!O11:O30)', FMT_INR_CUR, 'Core'),
            (4, '90% Pre-Dispatch Gate', '=IF((Adv+DispRecd)>=Req90,"CLEARED FOR DISPATCH","HOLD - PAYMENT PENDING")', 'Orders_Dispatch!Q', 'Blocks factory dispatch until customer pays ≥90% (editable in Settings!$C$10)!', 'CASE WHEN paid>=req THEN \'CLEARED\' END', 'IF([Paid]>=[Req90],"CLEARED","HOLD")', 'np.where(paid>=req,"CLEARED","HOLD")', '=COUNTIF(Orders_Dispatch!Q11:Q28,"HOLD*")&" Held"', '@', 'Intermediate'),
            (5, 'Discounted Net & Margin', '=ROUND(Quote*(1-Trade%)-Promo,0)  |  Net-Factory', 'Sales_Billing!O,W', 'Computes net taxable price after trade & promo discounts vs factory cost margin.', 'ROUND(q*(1-td)-p, 0) - cost', 'SUMX(t, q*(1-td)-p - cost)', '(df.q*(1-df.td)-df.p).round()', '=SUM(Sales_Billing!W11:W30)', FMT_INR_CUR, 'Core'),
            (6, 'Auto CGST/SGST vs IGST', '=IF(POS=HomeState, ROUND(Tax*Rate/2,0), 0)', 'Sales / Pur.', 'Inter-state factory bills (MH 27 / RJ 08) auto-post to IGST; UP 09 splits 9%+9%.', 'CASE WHEN pos=home THEN amt*r/2 ELSE 0', 'IF([POS]=[Home],[Amt]*[R]/2,0)', 'np.where(df.pos==home, amt*r/2, 0)', '=SUM(Purchases!P11:P28)', FMT_INR_CUR, 'Core'),
            (7, 'TDS 194H + 20% PAN Rule', '=ROUND(Comm*IF(PAN="No",0.20,VLOOKUP(Sec,Tbl,3,0)),0)', 'Architect_Comm!N', 'Looks up Sec 194H (2%) from Settings; auto-applies 20% if PAN missing!', 'LEFT JOIN tds_master USING(sec)', 'LOOKUPVALUE(tds[rate],tds[sec],[sec])', 'df.merge(tds, on="sec")', '=SUM(Architect_Comm!N11:N24)', FMT_INR_CUR, 'Intermediate'),
            (8, 'Commission Realize Gate', '=IF(UTR<>"","PAID",IF(Real="No","HOLD - CLIENT UNPAID","DUE FOR PAYOUT"))', 'Architect_Comm!P', 'Protects cash: never pays architect commission before client money clears!', 'CASE WHEN utr IS NOT NULL ... END', 'SWITCH(TRUE(), ...)', 'np.select([utr!="", real=="No"], ...)', '=COUNTIF(Architect_Comm!P11:P24,"HOLD*")&" Held"', '@', 'Intermediate'),
            (9, 'Principal Variance Recon', '=BookClaim - PrincipalSOA', 'Principals_Rebate!I', 'Spots gap between dealer books & Asian Paints / DCM Shriram SOA immediately.', 'book_claim - soa_claim AS var', '[Book Claims] - [SOA Claims]', 'df.book_claim - df.soa_claim', '=SUM(Principals_Rebate!I12:I23)', FMT_INR_CUR, 'Core'),
            (10, 'INDEX + MATCH Lookup', '=IFERROR(INDEX(Col, MATCH(Rank, RankCol, 0)), "")', 'Search_Filter', 'Pulls any column by dynamic rank—immune to column re-ordering!', 'JOIN / WHERE rank = k', 'LOOKUPVALUE() / RELATED()', 'df.set_index("rank").loc[k, col]', '=INDEX(Sales_Billing!E11:E30,MATCH("ORD-109",Sales_Billing!D11:D30,0))', '@', 'Intermediate'),
            (11, 'SEARCH + ISNUMBER', '=IF(ISNUMBER(SEARCH(kw, text)), 1, 0)', 'Search Bars', 'Case-insensitive substring match across ID, Brand, Customer, Status & Ref.', 'WHERE UPPER(col) LIKE \'%KW%\'', 'CONTAINSSTRING(col, kw)', 'df.col.str.contains(kw, case=False)', '=SUMPRODUCT(--ISNUMBER(SEARCH("Fenesta",Orders_Dispatch!E11:E28)))&" Fenesta"', '@', 'Intermediate'),
            (12, 'Non-Array Dynamic Rank', '=COUNTIFS(P,1,K,"<"&K2)+COUNTIFS(P,1,K,K2,ID,"<"&ID2)+1', '_Search_Engine', 'Zero-CSE deterministic sorting for text, dates & numbers in every Excel version.', 'ROW_NUMBER() OVER (ORDER BY k, id)', 'RANKX(FILTER(...), [k])', 'df.sort_values([k,id]).reset_index()', '=MAX(_Search_Engine!V2:V129)&" Ranked"', '@', 'Advanced'),
            (13, 'Running Balance', '=OpenBal + SUM($J$13:J13) - SUM($K$13:K13)', 'Cash_Bank!L', 'Anchored start + sliding end computes live cash/bank running balance.', 'SUM(in-out) OVER (ORDER BY dt)', 'CALCULATE([Net], dt<=MAX(dt))', '(df.inf-df.outf).cumsum()+op', '=Cash_Bank!L38', FMT_INR_CUR, 'Intermediate'),
            (14, 'Automated BRS Check', '=ROUND(Book + UnreconNet - BankStmt, 0)', 'Cash_Bank!O6:O9', 'Catches T+1 POS/UPI settlements (STX-25 ₹4.35L) so BRS Diff stays ₹0.', 'Reconciliation View / CTE', 'Book + Uncleared - BankStmt', 'round(book+unrec-bank, 0)', '=Cash_Bank!O9', FMT_INR_CUR, 'Core'),
            (15, 'Inventory Stock Link', '=Opening + SUMIFS(Purchases!Qty,SKU,A11) - Sold', 'Inventory!I', 'Live stock balance auto-updated whenever factory/hardware purchases are added.', 'op + SUM(pur_qty) - SUM(sold)', '[Opening]+[Pur Qty]-[Sold Qty]', 'op + pur.groupby("sku").sum() - sold', '=SUM(Inventory!K11:K22)', FMT_INR_CUR, 'Core'),
            (16, 'IFERROR Defensive Wrap', '=IFERROR(GrossMargin / NetSales, 0)', 'Dashboard, Sales', 'Prevents #DIV/0! or #N/A from polluting KPIs, charts, or executive PDFs.', 'NULLIF(denom, 0)', 'DIVIDE(num, denom, 0)', 'np.where(d!=0, n/d, 0)', '=IFERROR(SUM(Sales_Billing!W11:W30)/SUM(Sales_Billing!O11:O30),0)', FMT_PCT, 'Core'),
        ],
        'labs': [
            ('LAB-01', 'Beginner', 'Change Settings_Lists!C10 (Pre-Dispatch Gate %) from 90% to 75%.', 'Watch Orders_Dispatch holds drop as 75%-paid orders flip green to CLEARED!', 'Parameters', 'Pending'),
            ('LAB-02', 'Beginner', 'Type "Sleek" in Orders_Dispatch amber QUICK SEARCH box.', 'All Sleek Kitchen orders glow gold; Match Amt shows total Sleek value.', 'CF + Search', 'Pending'),
            ('LAB-03', 'Beginner', 'Filter Sales_Billing Brand ▼ to "Fenesta Windows" only.', 'Top Margin % KPI (SUBTOTAL) instantly recalculates Fenesta-only margin!', 'Tables', 'Pending'),
            ('LAB-04', 'Intermediate', 'On Architect_Comm, change Ar. Kabir Verma PAN? to "Yes".', 'Watch his TDS drop immediately from 20% to 2% (Sec 194H)!', 'IF+VLOOKUP', 'Pending'),
            ('LAB-05', 'Intermediate', 'On Principals_Rebate, set PR-008 Principal SOA = 31000.', 'Status flips from PENDING CLAIM to green RECONCILED & Variance drops ₹31k!', 'Recon Logic', 'Pending'),
            ('LAB-06', 'Intermediate', 'On Search_Filter, filter Module="Orders & Dispatch", Brand="Fenesta Windows".', 'Live KPI bar shows Fenesta-only order total, GST, collected & balance!', 'INDEX/MATCH', 'Pending'),
            ('LAB-07', 'Intermediate', 'Unhide _Search_Engine & inspect how Orders/Sales/Purchases/Claims stack.', 'Understand SQL UNION ALL implemented natively in Excel cells!', 'Architecture', 'Pending'),
            ('LAB-08', 'Advanced', 'Change Place of Supply on SM/26-27/019 to "Uttar Pradesh (09)".', 'IGST zeroes out and splits 9% CGST + 9% SGST in GST_TDS_Compliance!', 'Tax Logic', 'Pending'),
            ('LAB-09', 'Advanced', 'Load Sales_Billing + Orders_Dispatch into Power BI & build Pocket-Margin DAX.', 'Adds factory rebates + architect commissions to true net brand margin!', 'Power BI', 'Pending'),
            ('LAB-10', 'Advanced', 'Run the Python Welch t-test snippet from Future_Role_Roadmap on B2B vs B2C Trade %.', 'Statistically proves whether builder discounts differ significantly from retail!', 'SciPy Stats', 'Pending'),
        ],
        'star_points': [
            ('STAR 1 • Revenue Leakage', 'Eliminated unpaid factory dispatches across ₹1.19 Cr showroom order book (Sleek Kitchens & Fenesta Windows) by embedding an automated 90% Pre-Dispatch Payment Gate + installation reconciliation tracker.'),
            ('STAR 2 • Principal & Comm', 'Reconciled Asian Paints (Sleek) & DCM Shriram (Fenesta) ledgers for credit notes, warranty claims & turnover incentives alongside realization-gated Architect Referral commissions (auto TDS Sec 194H 2% / 20% no-PAN).'),
            ('STAR 3 • Margin Visibility', 'Replaced manual quotation tracking with dynamic Trade/Promo Discount → Factory Cost → Gross Margin control tables (29.2% avg) across B2B builder and B2C retail segments, plus auto IGST/CGST/SGST & HSN summaries.'),
            ('STAR 4 • Accounting → BI', 'Designed the Excel workbook explicitly as a clean Star Schema staging layer (Orders, Brand, Customer, Architect, Date) ready for MySQL window functions, Power BI What-If rebate simulators, and Python pricing analytics.'),
        ],
    }
