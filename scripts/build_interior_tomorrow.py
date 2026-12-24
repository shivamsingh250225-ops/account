"""
Builds Workbook 1: Interior_Tomorrow_Accounting_Suite.xlsx
Tailored to Shivam Singh's role:
  Accountant - Interior Design & Project Operations | INTERIOR TOMORROW, Lucknow
FY 2026-27 (Sample data Apr-Dec 2026, As-Of Date 24-Dec-2026)
"""
import datetime as dt
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule

from excel_utils import (
    PALETTE_IT as P, SEMANTIC, FMT_INR_CUR, FMT_INR_NUM, FMT_PCT, FMT_PCT_0, FMT_INT, FMT_DATE,
    make_border, make_fill, make_font, style_range, setup_sheet, add_banner,
    add_section_header, add_kpi_card, add_inline_search_bar, add_excel_table,
    add_status_cf, add_dropdown, style_bar_chart, style_line_chart,
    style_doughnut_chart, build_universal_search_tab, thin_side, med_side, double_side
)
from portfolio_guide_sheets import (
    add_dashboard_new_tab_links, build_future_role_sheet, build_learning_guide_sheet
)
from portfolio_content import IT_FUTURE_CFG, make_it_guide_cfg

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'workbooks')
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, "Interior_Tomorrow_Accounting_Suite.xlsx")

D = dt.date
MONTHS = ['Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26']


def build():
    wb = Workbook()
    # Create all sheets in exact display order
    sheet_names = [
        'Dashboard', 'Search_Filter', 'Cash_Bank', 'Sales_RA_Bills', 'Purchases',
        'Inventory', 'Expense_PettyCash', 'SubContractors', 'Vendors', 'BOQ_Projects',
        'GST_TDS_Compliance', 'Future_Role_Roadmap', 'Build_Learning_Guide',
        'Settings_Lists', '_Search_Engine'
    ]
    ws_dash = wb.active
    ws_dash.title = sheet_names[0]
    for name in sheet_names[1:]:
        wb.create_sheet(title=name)

    # =========================================================================
    # 1. SETTINGS & LISTS (Master Parameters, Tax Rates, Dropdowns, Checklist)
    # =========================================================================
    ws = wb['Settings_Lists']
    setup_sheet(ws, P, tab_color='475569', show_grid=True)
    add_banner(ws, P, 17,
               "INTERIOR TOMORROW — SETTINGS, TAX MASTER & ROLE CHECKLIST",
               "Editable company parameters, FY 2026-27 GST & TDS rates (Income-tax Act 2025 Sec 393), dropdown lists & Shivam Singh's daily accounting workflow",
               back_to_dash=True)

    add_section_header(ws, 4, 1, 7, "  COMPANY PROFILE & REPORTING PARAMETERS (Edit amber cells)", P)
    profile_rows = [
        ("Company Name", "INTERIOR TOMORROW"),
        ("As-Of Reporting Date", D(2026, 12, 24)),
        ("Home State (GST Place of Supply)", "Uttar Pradesh (09)"),
        ("GSTIN (Sample)", "09AABCI4521K1Z5"),
        ("Financial Year", "FY 2026-27 (Apr 2026 - Mar 2027)"),
        ("Default Retention Hold %", 0.05),
        ("Default Client Credit Days", 15),
        ("Default Vendor Credit Days", 30),
        ("Accountant / Owner", "Shivam Singh | shivamsingh2609@outlook.com | github.com/shivamsingh250225-ops"),
        ("ERP Sync Reference", "Tally Prime & Busy Accounting Software (Lucknow Studio)"),
    ]
    for i, (k, v) in enumerate(profile_rows, start=5):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=7)
        ws.cell(row=i, column=1, value=k)
        val_c = ws.cell(row=i, column=3, value=v)
        style_range(ws, 1, i, 2, i, fill=make_fill(P['tint_bg']),
                    font=make_font(9, bold=True, color=P['primary']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1),
                    border=make_border(all_color=P['border']))
        is_edit = k in ("As-Of Reporting Date", "Home State (GST Place of Supply)", "Default Retention Hold %", "Default Client Credit Days", "Default Vendor Credit Days")
        style_range(ws, 3, i, 7, i, fill=make_fill(SEMANTIC['input_bg'] if is_edit else 'FFFFFF'),
                    font=make_font(9, bold=is_edit, color=P['text']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1),
                    border=make_border(all_color=P['border']))
        if isinstance(v, dt.date):
            val_c.number_format = FMT_DATE
        elif k == "Default Retention Hold %":
            val_c.number_format = FMT_PCT
        ws.row_dimensions[i].height = 19

    # TDS Master Table (Rows 16..23, Cols A..G)
    ws.row_dimensions[15].height = 8
    add_section_header(ws, 16, 1, 7, "  TDS RATE MASTER — FY 2026-27 (Income-tax Act, 2025 Sec 393 | Legacy Sec 194C / 194J / 194H)", P, P['accent'])
    tds_hdrs = ['TDS Code', 'Nature of Payment', 'Rate', 'Single Limit', 'Annual Limit', 'IT Act 2025 Ref', 'Notes']
    for ci, h in enumerate(tds_hdrs, 1):
        c = ws.cell(row=17, column=ci, value=h)
        c.fill = make_fill(P['primary'])
        c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = make_border(all_color='475569')
    ws.row_dimensions[17].height = 22
    tds_data = [
        ('194C-Ind', 'Contractor (Ind / HUF)', 0.01, 30000, 100000, 'Sec 393 (194C)', 'Carpentry, civil, electrical, POP'),
        ('194C-Co',  'Contractor (Co / Firm / LLP)', 0.02, 30000, 100000, 'Sec 393 (194C)', 'Turnkey firms & LLP contractors'),
        ('194J-Tech','Technical Services / FTS', 0.02, 0, 50000, 'Sec 393 (194J)', '3D/CAD drafting & tech fees'),
        ('194J-Prof','Professional Services', 0.10, 0, 50000, 'Sec 393 (194J)', 'Architect, legal, audit, design'),
        ('194H',     'Commission / Brokerage', 0.02, 0, 20000, 'Sec 393 (194H)', 'Referral / brokerage payouts'),
        ('NA',       'Not Applicable / Below Limit', 0.00, 0, 0, '-', 'Pure goods / exempt'),
    ]
    for ri, row in enumerate(tds_data, start=18):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = make_fill(SEMANTIC['input_bg'] if ci == 3 else ('FFFFFF' if ri % 2 == 0 else P['stripe']))
            c.font = make_font(8.5, bold=(ci in (1, 3)), color=P['text'])
            c.border = make_border(all_color=P['border'])
            if ci == 3:
                c.number_format = FMT_PCT
                c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (4, 5):
                c.number_format = FMT_INR_CUR
                c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 6):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[ri].height = 18

    ws.merge_cells('A24:B24')
    ws.cell(row=24, column=1, value='Missing / Invalid PAN TDS Rate:')
    ws.cell(row=24, column=3, value=0.20)
    ws.merge_cells('D24:G24')
    ws.cell(row=24, column=4, value='Sec 397(2) / legacy 206AA — auto-applied on SubContractors when PAN = "No"')
    style_range(ws, 1, 24, 2, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(8.5, bold=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='right', vertical='center'), border=make_border(all_color=SEMANTIC['red_bd']))
    style_range(ws, 3, 24, 3, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(9, bold=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color=SEMANTIC['red_bd']), num_format=FMT_PCT)
    style_range(ws, 4, 24, 7, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(8, italic=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color=SEMANTIC['red_bd']))
    ws.row_dimensions[24].height = 19

    # HSN / SAC Master (Rows 26..37, Cols A..G)
    ws.row_dimensions[25].height = 8
    add_section_header(ws, 26, 1, 7, "  HSN / SAC & GST RATE MASTER (Interior Design & Materials)", P)
    for ci, h in enumerate(['HSN / SAC', 'Type', 'Description', 'GST Rate', 'CGST', 'SGST', 'IGST'], 1):
        c = ws.cell(row=27, column=ci, value=h)
        c.fill = make_fill(P['primary'])
        c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = make_border(all_color='475569')
    ws.row_dimensions[27].height = 20
    hsn_rows = [
        ('SAC 998391', 'Service', 'Interior Design Consultancy (Concept/3D/WD)', 0.18),
        ('SAC 9954',   'Works',   'Turnkey Interior / Composite Execution (RA Bills)', 0.18),
        ('HSN 9403',   'Goods',   'Bespoke Furniture, Wardrobes & Cabinets', 0.18),
        ('HSN 9405',   'Goods',   'Decorative Lighting, Chandeliers & LED', 0.18),
        ('HSN 4412',   'Goods',   'Plywood, Blockboard & Veneer Sheets', 0.18),
        ('HSN 3920',   'Goods',   'Laminates & Acrylic Sheets', 0.18),
        ('HSN 6802',   'Goods',   'Marble, Granite & Engineered Quartz', 0.18),
        ('HSN 3209',   'Goods',   'Interior Paints, Emulsions & Polish', 0.18),
        ('HSN 8302',   'Goods',   'Architectural Hardware, Hinges & Channels', 0.18),
        ('HSN 6809',   'Goods',   'Gypsum Boards & False Ceiling Material', 0.18),
    ]
    for ri, (code, typ, desc, rate) in enumerate(hsn_rows, start=28):
        ws.cell(row=ri, column=1, value=code)
        ws.cell(row=ri, column=2, value=typ)
        ws.cell(row=ri, column=3, value=desc)
        ws.cell(row=ri, column=4, value=rate)
        ws.cell(row=ri, column=5, value=f'=D{ri}/2')
        ws.cell(row=ri, column=6, value=f'=D{ri}/2')
        ws.cell(row=ri, column=7, value=f'=D{ri}')
        for ci in range(1, 8):
            c = ws.cell(row=ri, column=ci)
            c.fill = make_fill('FFFFFF' if ri % 2 == 0 else P['stripe'])
            c.font = make_font(8.5, bold=(ci == 1), color=P['text'])
            c.border = make_border(all_color=P['border'])
            if ci >= 4:
                c.number_format = FMT_PCT
                c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 2):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[ri].height = 17

    # Dropdown Reference Lists (Cols I..Q)
    add_section_header(ws, 4, 9, 17, "  EDITABLE DROPDOWN LISTS (Powers Data Validation Across All Sheets)", P)
    lists_spec = {
        9:  ('Project IDs', ['IT-P01', 'IT-P02', 'IT-P03', 'IT-P04', 'IT-P05', 'IT-P06', 'STUDIO']),
        10: ('Accounts', ['HDFC Current - 4821', 'ICICI Project - 7710', 'Studio Petty Cash']),
        11: ('Pay Modes', ['NEFT/RTGS', 'IMPS', 'UPI', 'Cheque', 'Cash', 'Card']),
        12: ('Billing Stages', ['Advance', 'Concept Design', '3D Design', 'Working Drawings', 'RA-1 Execution', 'RA-2 Execution', 'Final Bill']),
        13: ('Material Cats', ['Bespoke Furniture', 'Lighting & Fixtures', 'Laminates & Veneer', 'Plywood & Hardware', 'FF&E & Decor', 'Stone & Tiles', 'Paint & Polish', 'Gypsum & Electrical']),
        14: ('Expense Cats', ['Site Petty Cash', 'Travel & Conveyance', 'Studio Rent', 'Salaries & Stipends', 'Electricity & Internet', 'Software & Tally', 'Client Hospitality', 'Marketing & Samples', 'Site Labour Misc', 'Repairs & Printing']),
        15: ('Trades', ['Carpentry', 'Civil & Masonry', 'Electrical', 'False Ceiling & POP', 'Plumbing', 'Painting & Polish', 'HVAC & Glass']),
        16: ('TDS Sec', ['194C-Ind', '194C-Co', '194J-Tech', '194J-Prof', '194H', 'NA']),
        17: ('States (POS)', ['Uttar Pradesh (09)', 'Delhi (07)', 'Haryana (06)', 'Rajasthan (08)', 'Gujarat (24)', 'Maharashtra (27)', 'Madhya Pradesh (23)']),
    }
    for col_i, (hdr, items) in lists_spec.items():
        hc = ws.cell(row=5, column=col_i, value=hdr)
        hc.fill = make_fill(P['primary'])
        hc.font = make_font(8, bold=True, color='FFFFFF')
        hc.alignment = Alignment(horizontal='center', vertical='center')
        hc.border = make_border(all_color='475569')
        for ri, item in enumerate(items, start=6):
            cc = ws.cell(row=ri, column=col_i, value=item)
            cc.fill = make_fill(SEMANTIC['input_bg'])
            cc.font = make_font(8, color=P['text'])
            cc.alignment = Alignment(horizontal='left', vertical='center')
            cc.border = make_border(all_color=P['border'])

    # Daily / Weekly / Monthly Accounting Checklist (Rows 39..52, Cols A..Q)
    ws.row_dimensions[38].height = 9
    add_section_header(ws, 39, 1, 17, "  SHIVAM SINGH — DAILY / WEEKLY / MONTHLY ACCOUNTING SOP & AUTOMATION CHECKLIST", P, P['accent'])
    chk_hdrs = [(1, 2, 'Frequency'), (3, 5, 'Task / Responsibility'), (6, 8, 'Workbook Sheet'), (9, 12, 'Key Automation / Check'), (13, 15, 'Tally / Portal Sync'), (16, 17, 'Status')]
    for c1, c2, h in chk_hdrs:
        ws.merge_cells(start_row=40, start_column=c1, end_row=40, end_column=c2)
        ws.cell(row=40, column=c1, value=h)
        style_range(ws, c1, 40, c2, 40, fill=make_fill(P['primary']), font=make_font(8.5, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[40].height = 20

    checklist = [
        ('Daily', 'Record studio receipts, client advances & payouts', 'Cash_Bank', 'Auto Running Bal & BRS Status', 'Tally Receipt/Payment', 'Done'),
        ('Daily', 'Log site petty cash vouchers & material bills', 'Expense_PettyCash', 'Receipt & ITC Eligible Flag', 'Tally Journal/Cash', 'Done'),
        ('Daily', 'Verify PO + Challan + E-Way Bill before payout', 'Purchases', 'Auto 3-Way Match Gate', 'Tally Purchase Vch', 'Active'),
        ('Daily', 'Update material issued to active project sites', 'Inventory', 'Auto Reorder / Low Stock Alert', 'Stock Journal', 'Active'),
        ('Weekly', 'Reconcile HDFC & ICICI bank statements vs books', 'Cash_Bank', 'BRS Variance = ₹0 Check', 'Bank Recon (Tally)', 'Pending'),
        ('Weekly', 'Review overdue client invoices & follow up', 'Sales_RA_Bills', 'Auto Aging Buckets (1-30/31-60/90+)', 'Receivable Aging', 'Active'),
        ('Weekly', 'Check BOQ Budget vs Actual Spend per site', 'BOQ_Projects', 'Auto OVER BUDGET / WATCH Alert', 'Cost-Center Report', 'Active'),
        ('Weekly', 'Process sub-contractor RA bills & TDS holds', 'SubContractors', 'Auto Retention + 194C/J/20% TDS', 'Tally Journal', 'Active'),
        ('Monthly', 'Export & validate B2B/B2C sales for GSTR-1 (11th)', 'GST_TDS_Compliance', 'Auto CGST/SGST vs IGST & HSN', 'GST Portal GSTR-1', 'Active'),
        ('Monthly', 'Reconcile GSTR-2B vs Purchase Register (ITC)', 'GST_TDS_Compliance', 'Mismatch & At-Risk ITC Flag', 'GST Portal 2B Recon', 'Active'),
        ('Monthly', 'Deposit TDS Challan (7th of following month)', 'GST_TDS_Compliance', 'Sec 194C/194J Auto Summary', 'IT e-Filing / OLTAS', 'Pending'),
        ('Monthly', 'File GSTR-3B & offset Output vs ITC (20th)', 'GST_TDS_Compliance', 'Auto Net Cash GST Payable', 'GST Portal GSTR-3B', 'Pending'),
        ('Quarterly', 'Prepare Form 26Q e-TDS Return (31 Jul/Oct/Jan)', 'GST_TDS_Compliance', 'Challan & PAN Completeness Check', 'TRACES / RPU', 'Pending'),
    ]
    for idx, (freq, task, sheet, auto, sync, sts) in enumerate(checklist, start=41):
        bg = make_fill('FFFFFF' if idx % 2 == 1 else P['stripe'])
        vals = [(1, 2, freq, 'center', True), (3, 5, task, 'left', False), (6, 8, sheet, 'center', True),
                (9, 12, auto, 'left', False), (13, 15, sync, 'center', False), (16, 17, sts, 'center', True)]
        for c1, c2, v, al, bd_flag in vals:
            ws.merge_cells(start_row=idx, start_column=c1, end_row=idx, end_column=c2)
            ws.cell(row=idx, column=c1, value=v)
            style_range(ws, c1, idx, c2, idx, fill=bg, font=make_font(8.5, bold=bd_flag, color=P['text']),
                        alignment=Alignment(horizontal=al, vertical='center', indent=(1 if al == 'left' else 0)),
                        border=make_border(all_color=P['border']))
        ws.row_dimensions[idx].height = 18
    add_status_cf(ws, 'P41:Q53', green_words=('Done',), amber_words=('Pending',), blue_words=('Active',))
    add_dropdown(ws, 'P41:P53', '"Done,Active,Pending"')

    # Column widths for Settings_Lists
    s_widths = [14, 13, 28, 12, 13, 14, 24, 3, 13, 21, 14, 18, 20, 21, 20, 12, 20]
    for ci, w in enumerate(s_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # 2. BOQ & PROJECTS (Sample 6 Lucknow Projects)
    # =========================================================================
    ws = wb['BOQ_Projects']
    setup_sheet(ws, P, tab_color='B45309', show_grid=True)
    add_banner(ws, P, 24,
               "INTERIOR TOMORROW — PROJECT MASTER & BOQ VS ACTUAL JOB COSTING",
               "Real-time cost-center tracking linked to Sales RA Bills, Purchases, Sub-Contractors & Site Expenses • SAMPLE DATA (Replace with live Tally projects)",
               back_to_dash=True)

    # Top KPI strip rows 4..5
    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 4, "Total Contract Value (Ex-GST)", "=SUM(I11:I16)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 5, 8, "Total BOQ Budget", "=SUM(M11:M16)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 9, 12, "Total Actual Cost", "=SUM(Q11:Q16)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 13, 16, "BOQ Variance (Under / Over)", "=SUM(R11:R16)", P, FMT_INR_CUR, accent_color='0F766E')
    add_kpi_card(ws, 4, 17, 20, "Total Billed (Ex-GST)", "=SUM(U11:U16)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 21, 24, "Net Margin % (Billed vs Cost)", "=IFERROR(SUM(W11:W16)/SUM(U11:U16),0)", P, FMT_PCT, accent_color='166534')
    ws.row_dimensions[6].height = 7

    # Search bar Row 7
    add_inline_search_bar(ws, 7, 3, 24, 11, 16, ['A', 'B', 'C', 'D', 'E', 'F', 'H', 'T'], 'A', 'I', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 24, "  PROJECT BOQ BUDGET VS ACTUAL COST REGISTER  (Use header ▼ arrows to Sort / Filter)", P)

    p_hdrs = [
        'Project ID', 'Project Name', 'Client Name', 'Type', 'Location (Lucknow)',
        'Lead Architect', 'Start Date', 'Current Stage', 'Contract Value (Ex-GST)',
        'BOQ Material', 'BOQ Sub-Con', 'BOQ Site/Exp', 'Total BOQ Budget',
        'Actual Material', 'Actual Sub-Con', 'Actual Site Exp', 'Total Actual Cost',
        'BOQ Variance (₹)', 'Budget Used %', 'Budget Health',
        'Billed (Ex-GST)', 'Collected (incl GST)', 'Project Margin (₹)', 'Margin %'
    ]
    p_widths = [11, 22, 20, 12, 17, 15, 11.5, 15, 14, 12.5, 12.5, 11.5, 13.5, 12.5, 12.5, 12, 13.5, 13, 10.5, 13, 13, 14, 13.5, 9.5]
    add_excel_table(ws, 'tbl_IT_Projects', 'A10:X16', 10, p_hdrs, P, col_widths=p_widths)

    projects = [
        ('IT-P01', 'Villa Aurelia Fit-Out', 'Rajesh & Neha Agarwal', 'Residential', 'Gomti Nagar Ext', 'Ar. Meera Kapoor', D(2026, 4, 8), 'Final Handover', 2800000, 1050000, 620000, 150000),
        ('IT-P02', 'Hazratganj Heritage Cafe', 'Kesar Hospitality LLP', 'Commercial', 'Hazratganj', 'Ar. Rohan Tiwari', D(2026, 5, 12), 'RA-2 Execution', 3200000, 1180000, 740000, 180000),
        ('IT-P03', 'Golf City Penthouse', 'Dr. Vivek Malhotra', 'Residential', 'Sushant Golf City', 'Ar. Meera Kapoor', D(2026, 6, 3), 'RA-1 Execution', 2400000, 880000, 520000, 120000),
        ('IT-P04', 'Vibhuti Khand FinTech HQ', 'Avadh Capital Advisors', 'Commercial', 'Vibhuti Khand', 'Ar. Kabir Verma', D(2026, 7, 20), 'Working Drawings', 4000000, 1450000, 920000, 210000),
        ('IT-P05', 'Indira Nagar Duplex', 'Ankur & Pooja Mishra', 'Residential', 'Indira Nagar', 'Ar. Rohan Tiwari', D(2026, 9, 10), '3D Design', 1800000, 650000, 380000, 90000),
        ('IT-P06', 'Aliganj Boutique Salon', 'Aura Wellness Studio', 'Commercial', 'Aliganj', 'Ar. Kabir Verma', D(2026, 10, 5), 'RA-1 Execution', 1500000, 500000, 310000, 80000),
    ]
    for i, pr in enumerate(projects, start=11):
        pid, pname, cli, ptyp, loc, arch, sdate, stg, cval, bm, bs, be = pr
        row_vals = [pid, pname, cli, ptyp, loc, arch, sdate, stg, cval, bm, bs, be]
        for ci, v in enumerate(row_vals, 1):
            ws.cell(row=i, column=ci, value=v)
        ws.cell(row=i, column=13, value=f'=SUM(J{i}:L{i})')
        ws.cell(row=i, column=14, value=f"=SUMIFS(Purchases!$M$11:$M$34,Purchases!$D$11:$D$34,A{i})")
        ws.cell(row=i, column=15, value=f"=SUMIFS(SubContractors!$H$11:$H$26,SubContractors!$D$11:$D$26,A{i})")
        ws.cell(row=i, column=16, value=f"=SUMIFS(Expense_PettyCash!$H$11:$H$34,Expense_PettyCash!$D$11:$D$34,A{i})")
        ws.cell(row=i, column=17, value=f'=SUM(N{i}:P{i})')
        ws.cell(row=i, column=18, value=f'=M{i}-Q{i}')
        ws.cell(row=i, column=19, value=f'=IFERROR(Q{i}/M{i},0)')
        ws.cell(row=i, column=20, value=f'=IF(Q{i}>M{i},"OVER BUDGET",IF(S{i}>=0.85,"WATCH","ON TRACK"))')
        ws.cell(row=i, column=21, value=f"=SUMIFS(Sales_RA_Bills!$L$11:$L$32,Sales_RA_Bills!$D$11:$D$32,A{i})")
        ws.cell(row=i, column=22, value=f"=SUMIFS(Sales_RA_Bills!$U$11:$U$32,Sales_RA_Bills!$D$11:$D$32,A{i})")
        ws.cell(row=i, column=23, value=f'=U{i}-Q{i}')
        ws.cell(row=i, column=24, value=f'=IFERROR(W{i}/U{i},0)')
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 25):
            c = ws.cell(row=i, column=ci)
            c.fill = bg
            c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 13, 17, 20)), color=P['text'])
            if ci == 7:
                c.number_format = FMT_DATE
                c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 21, 22, 23):
                c.number_format = FMT_INR_NUM
                c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (19, 24):
                c.number_format = FMT_PCT
                c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 4, 8, 20):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 20

    # Summary Row (outside table so Sort/Filter never moves it!)
    ws.row_dimensions[17].height = 22
    ws.merge_cells('A17:H17')
    ws.cell(row=17, column=1, value='TOTAL — ALL ACTIVE PROJECTS (Dynamic via Formulas)')
    style_range(ws, 1, 17, 8, 17, fill=make_fill(P['soft_bg']), font=make_font(9, bold=True, color=P['primary']),
                alignment=Alignment(horizontal='right', vertical='center'), border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    for ci in (9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 21, 22, 23):
        cl = get_column_letter(ci)
        c = ws.cell(row=17, column=ci, value=f'=SUM({cl}11:{cl}16)')
        c.fill = make_fill(P['soft_bg']); c.font = make_font(9, bold=True, color=P['primary'])
        c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
        c.border = Border(top=med_side(P['primary']), bottom=double_side(P['primary']))
    ws.cell(row=17, column=19, value='=IFERROR(Q17/M17,0)').number_format = FMT_PCT
    ws.cell(row=17, column=24, value='=IFERROR(W17/U17,0)').number_format = FMT_PCT
    ws.cell(row=17, column=20, value='=IF(COUNTIF(T11:T16,"OVER BUDGET")>0,"ACTION REQ","HEALTHY")')
    for ci in (19, 20, 24):
        c = ws.cell(row=17, column=ci)
        c.fill = make_fill(P['soft_bg']); c.font = make_font(8.5, bold=True, color=P['primary'])
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = Border(top=med_side(P['primary']), bottom=double_side(P['primary']))

    add_status_cf(ws, 'T11:T16', green_words=('ON TRACK',), amber_words=('WATCH',), red_words=('OVER BUDGET',))
    ws.conditional_formatting.add('S11:S16', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1.1, color='D97706'))
    ws.conditional_formatting.add('R11:R16', CellIsRule(operator='lessThan', formula=['0'], fill=make_fill(SEMANTIC['red_bg']), font=make_font(8.5, bold=True, color=SEMANTIC['red_fg'])))
    ws.freeze_panes = 'C11'

    # Small helper chart table below row 20 (cleanly formatted)
    add_section_header(ws, 19, 1, 8, "  BOQ BUDGET VS ACTUAL VS BILLED SUMMARY (Chart Source)", P)
    for ci, h in enumerate(['Project', 'BOQ Budget', 'Actual Cost', 'Billed (Ex-GST)'], 1):
        c = ws.cell(row=20, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri in range(6):
        r = 21 + ri
        src = 11 + ri
        ws.cell(row=r, column=1, value=f'=A{src}&" ("&LEFT(B{src},10)&")"')
        ws.cell(row=r, column=2, value=f'=M{src}').number_format = FMT_INR_NUM
        ws.cell(row=r, column=3, value=f'=Q{src}').number_format = FMT_INR_NUM
        ws.cell(row=r, column=4, value=f'=U{src}').number_format = FMT_INR_NUM
        style_range(ws, 1, r, 4, r, fill=make_fill('FFFFFF' if r % 2 == 1 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
    ws.merge_cells('E20:H26')
    ws['E20'] = "Notes:\n• Actual Material auto-pulls from Purchases.\n• Actual Sub-Con auto-pulls from SubContractors.\n• Actual Site Exp auto-pulls from Expense_PettyCash.\n• Billed & Collected auto-pull from Sales_RA_Bills.\n• OVER BUDGET triggers when Actual Cost > BOQ.\n• WATCH triggers at >= 85% BOQ utilization."
    style_range(ws, 5, 20, 8, 26, fill=make_fill(P['tint_bg']), font=make_font(8.5, italic=True, color=P['muted']),
                alignment=Alignment(horizontal='left', vertical='center', wrap_text=True), border=make_border(all_color=P['border']))

    ch_boq = style_bar_chart("BOQ Budget vs Actual Cost vs Billed (₹)", ws, 2, 4, 20, 26, 1, P,
                             width=21, height=9.5, legend_pos='t', colors=['1F2937', 'DC2626', '0F766E'])
    ws.add_chart(ch_boq, 'J19')

    # =========================================================================
    # 3. VENDORS & SUB-CONTRACTORS MASTER (Auto-aggregated ledgers!)
    # =========================================================================
    ws = wb['Vendors']
    setup_sheet(ws, P, tab_color='7C3AED', show_grid=True)
    add_banner(ws, P, 20,
               "INTERIOR TOMORROW — VENDOR & SUB-CONTRACTOR MASTER + LIVE PAYABLE LEDGER",
               "Balances, TDS, Retention Holds, Overdue Bills & GSTR-2B Mismatches auto-aggregate via SUMIFS/COUNTIFS • MSME Sec 43B(h) & PAN 20% TDS flags active",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Active Vendors / Sub-Cons", "=COUNTA(A11:A24)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Total Billed (Purchases+Sub)", "=SUM(M11:M24)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "Total Paid Out", "=SUM(N11:N24)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 10, 12, "Security Retention Held", "=SUM(O11:O24)", P, FMT_INR_CUR, accent_color='2563EB')
    add_kpi_card(ws, 4, 13, 15, "TDS Deducted", "=SUM(P11:P24)", P, FMT_INR_CUR, accent_color='B45309')
    add_kpi_card(ws, 4, 16, 18, "Net Balance Payable", "=SUM(Q11:Q24)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 19, 20, "Compliance Alerts", '=COUNTIF(T11:T24,"<>OK")', P, FMT_INT, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 20, 11, 24, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'T'], 'A', 'Q', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 20, "  VENDOR & SUB-CONTRACTOR MASTER DIRECTORY  (All financial columns are live formulas)", P)

    v_hdrs = [
        'Vendor ID', 'Vendor / Contractor Name', 'Type', 'Category / Trade', 'City / State',
        'GSTIN', 'PAN', 'PAN?', 'Entity Type', 'MSME?', 'Credit Days', 'Bank / IFSC (Masked)',
        'Total Billed (₹)', 'Total Paid (₹)', 'Retention Held (₹)', 'TDS Deducted (₹)',
        'Balance Payable (₹)', 'Overdue Bills', '2B Mismatch', 'Compliance Flag'
    ]
    v_widths = [10, 24, 11.5, 17, 17, 17, 12, 6, 10, 6.5, 8.5, 17, 13, 13, 12.5, 11.5, 13, 8.5, 8.5, 16.5]
    add_excel_table(ws, 'tbl_IT_Vendors', 'A10:T24', 10, v_hdrs, P, col_widths=v_widths)

    vendors = [
        ('V-001', 'Avadh Timbers & Ply', 'Material', 'Plywood & Hardware', 'Lucknow, UP (09)', '09AAACA1122B1Z1', 'AAACA1122B', 'Yes', 'Co/Firm', 'Yes', 30, 'HDFC ••••4102'),
        ('V-002', 'LumeCraft Studio Delhi', 'Material', 'Lighting & Fixtures', 'New Delhi, DL (07)', '07AABCL3344C1Z2', 'AABCL3344C', 'Yes', 'Co/Firm', 'No', 30, 'ICICI ••••8811'),
        ('V-003', 'Royal Laminates House', 'Material', 'Laminates & Veneer', 'Lucknow, UP (09)', '09AAACR5566D1Z3', 'AAACR5566D', 'Yes', 'Co/Firm', 'Yes', 30, 'SBI ••••2019'),
        ('V-004', 'Bespoke Artistry Furn.', 'Material', 'Bespoke Furniture', 'Noida, UP (09)', '09AABCB7788E1Z4', 'AABCB7788E', 'Yes', 'Co/Firm', 'Yes', 45, 'HDFC ••••6634'),
        ('V-005', 'Kishangarh Marble Depot', 'Material', 'Stone & Tiles', 'Kishangarh, RJ (08)', '08AAACK9900F1Z5', 'AAACK9900F', 'Yes', 'Co/Firm', 'No', 21, 'AXIS ••••7745'),
        ('V-006', 'Asian Paints Dealer LKO', 'Material', 'Paint & Polish', 'Lucknow, UP (09)', '09AAACA2233G1Z6', 'AAACA2233G', 'Yes', 'Co/Firm', 'No', 15, 'ICICI ••••3390'),
        ('V-007', 'Verve FF&E Collections', 'Material', 'FF&E & Decor', 'Gurgaon, HR (06)', '06AAACV4455H1Z7', 'AAACV4455H', 'Yes', 'Co/Firm', 'No', 30, 'HDFC ••••9051'),
        ('V-008', 'Metro Gypsum & Elec.', 'Material', 'Gypsum & Electrical', 'Lucknow, UP (09)', '09AAACM6677J1Z8', 'AAACM6677J', 'Yes', 'Co/Firm', 'Yes', 30, 'BOB ••••1142'),
        ('V-009', 'Ramesh Carpentry Works', 'Sub-Con', 'Carpentry', 'Lucknow, UP (09)', 'Unregistered', 'ABKPR1234K', 'Yes', 'Ind/HUF', 'No', 15, 'SBI ••••5561'),
        ('V-010', 'Gomti Civil Buildtech', 'Sub-Con', 'Civil & Masonry', 'Lucknow, UP (09)', '09AABCG8899L1Z9', 'AABCG8899L', 'Yes', 'Co/Firm', 'Yes', 21, 'HDFC ••••8273'),
        ('V-011', 'PowerGrid Elec. Team', 'Sub-Con', 'Electrical', 'Lucknow, UP (09)', 'Unregistered', 'ADEPP5678M', 'Yes', 'Ind/HUF', 'No', 15, 'PNB ••••4418'),
        ('V-012', 'SkyLine False Ceiling', 'Sub-Con', 'False Ceiling & POP', 'Lucknow, UP (09)', '09AAACS1357N1Z0', 'AAACS1357N', 'Yes', 'Co/Firm', 'No', 15, 'ICICI ••••6620'),
        ('V-013', 'Suresh Plumbing & Tile', 'Sub-Con', 'Plumbing', 'Lucknow, UP (09)', 'Unregistered', 'MISSING', 'No', 'Ind/HUF', 'No', 10, 'SBI ••••9104'),
        ('V-014', 'Ar. Kabir Design Studio', 'Service', 'Design / CAD Tech', 'Lucknow, UP (09)', '09AABCA2468P1Z1', 'AABCA2468P', 'Yes', 'Co/Firm', 'No', 15, 'HDFC ••••1987'),
    ]
    for i, vn in enumerate(vendors, start=11):
        for ci, val in enumerate(vn, 1):
            ws.cell(row=i, column=ci, value=val)
        ws.cell(row=i, column=13, value=f'=SUMIFS(Purchases!$S$11:$S$34,Purchases!$E$11:$E$34,B{i})+SUMIFS(SubContractors!$H$11:$H$26,SubContractors!$E$11:$E$26,B{i})+SUMIFS(SubContractors!$I$11:$I$26,SubContractors!$E$11:$E$26,B{i})')
        ws.cell(row=i, column=14, value=f'=SUMIFS(Purchases!$Y$11:$Y$34,Purchases!$E$11:$E$34,B{i})+SUMIFS(SubContractors!$R$11:$R$26,SubContractors!$E$11:$E$26,B{i})+SUMIFS(SubContractors!$J$11:$J$26,SubContractors!$E$11:$E$26,B{i})')
        ws.cell(row=i, column=15, value=f'=SUMIFS(SubContractors!$L$11:$L$26,SubContractors!$E$11:$E$26,B{i})')
        ws.cell(row=i, column=16, value=f'=SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$E$11:$E$26,B{i})')
        ws.cell(row=i, column=17, value=f'=M{i}-N{i}-O{i}-P{i}')
        ws.cell(row=i, column=18, value=f'=COUNTIFS(Purchases!$E$11:$E$34,B{i},Purchases!$AC$11:$AC$34,"Overdue")+COUNTIFS(SubContractors!$E$11:$E$26,B{i},SubContractors!$U$11:$U$26,"Overdue")')
        ws.cell(row=i, column=19, value=f'=COUNTIFS(Purchases!$E$11:$E$34,B{i},Purchases!$X$11:$X$34,"Mismatch")')
        ws.cell(row=i, column=20, value=f'=IF(H{i}="No","NO PAN - 20% TDS",IF(S{i}>0,"GSTR-2B ACTION",IF(AND(J{i}="Yes",R{i}>0),"MSME 43B(h) RISK",IF(R{i}>0,"OVERDUE PAYABLE","OK"))))')
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 21):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 17, 20)), color=P['text'])
            if ci in (13, 14, 15, 16, 17):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 7, 8, 9, 10, 11, 18, 19, 20):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 19

    add_status_cf(ws, 'T11:T24', green_words=('OK',), amber_words=('OVERDUE PAYABLE',),
                  red_words=('NO PAN - 20% TDS', 'GSTR-2B ACTION', 'MSME 43B(h) RISK'))
    add_status_cf(ws, 'H11:H24', green_words=('Yes',), red_words=('No',))
    ws.freeze_panes = 'C11'

    # =========================================================================
    # 4. SALES & RA BILLS (22 Client B2B/B2C Design Milestones + Turnkey RA Bills)
    # =========================================================================
    ws = wb['Sales_RA_Bills']
    setup_sheet(ws, P, tab_color='059669', show_grid=True)
    add_banner(ws, P, 29,
               "INTERIOR TOMORROW — CLIENT TAX INVOICES, DESIGN MILESTONES & TURNKEY RA BILLS",
               "B2B & B2C invoicing (Concept, 3D, Working Drawings, RA Bills) • Auto CGST/SGST vs IGST split • Auto Aging Buckets & E-Invoice / GSTR-1 control • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 4, "Invoices (Filtered)", "=SUBTOTAL(103,A11:A32)", P, FMT_INT)
    add_kpi_card(ws, 4, 5, 8, "Taxable Value (Ex-GST)", "=SUBTOTAL(109,L11:L32)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 9, 12, "Output GST Total", "=SUBTOTAL(109,Q11:Q32)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 13, 16, "Gross Billed (incl GST)", "=SUBTOTAL(109,R11:R32)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 17, 20, "Collections Received", "=SUBTOTAL(109,U11:U32)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 21, 25, "Balance Receivable", "=SUBTOTAL(109,V11:V32)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 26, 29, "Overdue Bills Count", '=COUNTIF(Z11:Z32,"Overdue")', P, FMT_INT, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 29, 11, 32, ['A', 'D', 'E', 'F', 'I', 'K', 'Z', 'AA', 'AC'], 'A', 'R', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 29, "  SALES & RA BILLING REGISTER  (KPI cards above react dynamically when you filter ▼ columns!)", P)

    s_hdrs = [
        'Invoice No', 'Date', 'Month', 'Project ID', 'Client Name', 'Seg',
        'Client GSTIN', 'Place of Supply', 'Milestone / Stage', 'SAC', 'Particulars',
        'Taxable Amt (₹)', 'GST %', 'CGST (₹)', 'SGST (₹)', 'IGST (₹)', 'Total GST (₹)',
        'Invoice Total (₹)', 'Adv/Ret Adj (₹)', 'Net Receivable (₹)', 'Received (₹)',
        'Balance (₹)', 'Due Date', 'Aging Days', 'Aging Bucket', 'Status',
        'E-Inv / E-Way Ref', 'GSTR-1 Status', 'Tally Vch No'
    ]
    s_widths = [13, 11, 8, 9.5, 20, 6.5, 16, 16.5, 15, 9, 25, 12.5, 7, 10, 10, 10, 11, 13, 11, 12.5, 12.5, 12, 11, 8.5, 10.5, 10, 15, 11, 12]
    add_excel_table(ws, 'tbl_IT_Sales', 'A10:AC32', 10, s_hdrs, P, col_widths=s_widths)

    sales_rows = [
        ('IT/26-27/001', D(2026, 4, 12), 'IT-P01', 'Rajesh & Neha Agarwal', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Concept layout & moodboard', 350000, 0.18, 0, 413000, D(2026, 4, 27), 'NA (Service)', 'Filed', 'SLS-001'),
        ('IT/26-27/002', D(2026, 5, 10), 'IT-P01', 'Rajesh & Neha Agarwal', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', '3D Design', '998391', '3D renders & material board', 450000, 0.18, 0, 531000, D(2026, 5, 25), 'NA (Service)', 'Filed', 'SLS-002'),
        ('IT/26-27/003', D(2026, 5, 20), 'IT-P02', 'Kesar Hospitality LLP', 'B2B', '09AAACK1122M1Z1', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Cafe spatial planning & zoning', 400000, 0.18, 0, 472000, D(2026, 6, 4), 'IRN-88201', 'Filed', 'SLS-003'),
        ('IT/26-27/004', D(2026, 6, 15), 'IT-P01', 'Rajesh & Neha Agarwal', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'RA-1 Execution', '9954', 'Civil, false ceiling & wiring RA-1', 850000, 0.18, 0, 1003000, D(2026, 6, 30), 'EWB-550112', 'Filed', 'SLS-004'),
        ('IT/26-27/005', D(2026, 6, 22), 'IT-P03', 'Dr. Vivek Malhotra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Penthouse concept & layout', 320000, 0.18, 0, 377600, D(2026, 7, 7), 'NA (Service)', 'Filed', 'SLS-005'),
        ('IT/26-27/006', D(2026, 7, 8),  'IT-P02', 'Kesar Hospitality LLP', 'B2B', '09AAACK1122M1Z1', 'Uttar Pradesh (09)', '3D Design', '998391', 'Cafe 3D elevation & lighting', 500000, 0.18, 0, 590000, D(2026, 7, 23), 'IRN-88245', 'Filed', 'SLS-006'),
        ('IT/26-27/007', D(2026, 7, 18), 'IT-P01', 'Rajesh & Neha Agarwal', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'RA-2 Execution', '9954', 'Carpentry, wardrobes & veneer', 700000, 0.18, 0, 826000, D(2026, 8, 2), 'EWB-550318', 'Filed', 'SLS-007'),
        ('IT/26-27/008', D(2026, 7, 28), 'IT-P04', 'Avadh Capital Advisors', 'B2B', '09AAACA9988N1Z2', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Office fit-out concept & test-fit', 600000, 0.18, 0, 708000, D(2026, 8, 12), 'IRN-88290', 'Filed', 'SLS-008'),
        ('IT/26-27/009', D(2026, 8, 14), 'IT-P03', 'Dr. Vivek Malhotra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', '3D Design', '998391', 'Penthouse 3D & GFC package', 420000, 0.18, 0, 495600, D(2026, 8, 29), 'NA (Service)', 'Filed', 'SLS-009'),
        ('IT/26-27/010', D(2026, 8, 25), 'IT-P02', 'Kesar Hospitality LLP', 'B2B', '09AAACK1122M1Z1', 'Uttar Pradesh (09)', 'RA-1 Execution', '9954', 'Bar counter, civil & HVAC RA-1', 950000, 0.18, 0, 1121000, D(2026, 9, 9), 'IRN-88342', 'Filed', 'SLS-010'),
        ('IT/26-27/011', D(2026, 9, 6),  'IT-P01', 'Rajesh & Neha Agarwal', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Final Bill', '9954', 'FF&E styling & final handover', 450000, 0.18, 25000, 456000, D(2026, 9, 21), 'EWB-550610', 'Filed', 'SLS-011'),
        ('IT/26-27/012', D(2026, 9, 19), 'IT-P04', 'Avadh Capital Advisors', 'B2B', '09AAACA9988N1Z2', 'Uttar Pradesh (09)', '3D Design', '998391', 'Boardroom & cabin 3D renders', 750000, 0.18, 0, 600000, D(2026, 10, 4), 'IRN-88399', 'Filed', 'SLS-012'),
        ('IT/26-27/013', D(2026, 9, 28), 'IT-P05', 'Ankur & Pooja Mishra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Duplex zoning & theme concept', 380000, 0.18, 0, 448400, D(2026, 10, 13), 'NA (Service)', 'Filed', 'SLS-013'),
        ('IT/26-27/014', D(2026, 10, 10),'IT-P03', 'Dr. Vivek Malhotra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'RA-1 Execution', '9954', 'Marble flooring & ceiling RA-1', 780000, 0.18, 0, 600000, D(2026, 10, 25), 'EWB-550842', 'Filed', 'SLS-014'),
        ('IT/26-27/015', D(2026, 10, 18),'IT-P06', 'Aura Wellness Studio', 'B2B', '09AAACA7766Q1Z3', 'Uttar Pradesh (09)', 'Concept Design', '998391', 'Salon layout & lighting concept', 300000, 0.18, 0, 354000, D(2026, 11, 2), 'IRN-88451', 'Filed', 'SLS-015'),
        ('IT/26-27/016', D(2026, 10, 29),'IT-P02', 'Kesar Hospitality LLP', 'B2B', '09AAACK1122M1Z1', 'Uttar Pradesh (09)', 'RA-2 Execution', '9954', 'Lighting, furniture & finish RA-2', 850000, 0.18, 42500, 500000, D(2026, 11, 13), 'IRN-88488', 'Filed', 'SLS-016'),
        ('IT/26-27/017', D(2026, 11, 9), 'IT-P04', 'Avadh Capital Advisors', 'B2B', '09AAACA9988N1Z2', 'Uttar Pradesh (09)', 'Working Drawings', '998391', 'MEP, joinery & GFC drawings', 800000, 0.18, 0, 500000, D(2026, 11, 24), 'IRN-88520', 'Filed', 'SLS-017'),
        ('IT/26-27/018', D(2026, 11, 18),'IT-P05', 'Ankur & Pooja Mishra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', '3D Design', '998391', 'Living, kitchen & master 3D', 420000, 0.18, 0, 495600, D(2026, 12, 3), 'NA (Service)', 'Filed', 'SLS-018'),
        ('IT/26-27/019', D(2026, 11, 26),'IT-P06', 'Aura Wellness Studio', 'B2B', '09AAACA7766Q1Z3', 'Uttar Pradesh (09)', 'RA-1 Execution', '9954', 'Reception, partitions & mirror RA-1', 620000, 0.18, 0, 300000, D(2026, 12, 11), 'IRN-88561', 'Filed', 'SLS-019'),
        ('IT/26-27/020', D(2026, 12, 5), 'IT-P03', 'Dr. Vivek Malhotra', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'RA-2 Execution', '9954', 'Bespoke furniture & lighting RA-2', 520000, 0.18, 0, 200000, D(2026, 12, 20), 'EWB-551104', 'Pending', 'SLS-020'),
        ('IT/26-27/021', D(2026, 12, 14),'IT-P04', 'Avadh Capital Advisors', 'B2B', '07AAACA9988N2Z9', 'Delhi (07)', 'Working Drawings', '998391', 'Delhi branch advisory (Inter-state)', 450000, 0.18, 0, 0, D(2026, 12, 29), 'IRN-88604', 'Pending', 'SLS-021'),
        ('IT/26-27/022', D(2026, 12, 21),'IT-P06', 'Aura Wellness Studio', 'B2B', '09AAACA7766Q1Z3', 'Uttar Pradesh (09)', 'Working Drawings', '998391', 'Signage & electrical GFC set', 280000, 0.18, 0, 0, D(2027, 1, 5), 'IRN-88628', 'Pending', 'SLS-022'),
    ]
    # Notice Row 11..32 -> IT/26-27/012 (285k bal due Oct 4 = 81 days!), 014 (320k bal due Oct 25 = 60 days!),
    # 016 (460.5k bal due Nov 13 = 41 days!), 017 (444k bal due Nov 24 = 30 days!), 019 (431.6k due Dec 11 = 13 days!), 020 (due Dec 20 = 4 days!)
    # AND IT/26-27/021 is INTER-STATE Delhi (07) -> demonstrates AUTO IGST 18%!
    for i, sr in enumerate(sales_rows, start=11):
        inv, dt_, pid, cli, seg, gstin, pos, stg, sac, desc, tax, gr, adj, rcvd, due, eway, g1, vch = sr
        ws.cell(row=i, column=1, value=inv)
        ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=pid)
        ws.cell(row=i, column=5, value=cli)
        ws.cell(row=i, column=6, value=seg)
        ws.cell(row=i, column=7, value=gstin)
        ws.cell(row=i, column=8, value=pos)
        ws.cell(row=i, column=9, value=stg)
        ws.cell(row=i, column=10, value=sac)
        ws.cell(row=i, column=11, value=desc)
        ws.cell(row=i, column=12, value=tax)
        ws.cell(row=i, column=13, value=gr)
        ws.cell(row=i, column=14, value=f'=IF(H{i}=Settings_Lists!$C$7,ROUND(L{i}*M{i}/2,0),0)')
        ws.cell(row=i, column=15, value=f'=IF(H{i}=Settings_Lists!$C$7,ROUND(L{i}*M{i}/2,0),0)')
        ws.cell(row=i, column=16, value=f'=IF(H{i}<>Settings_Lists!$C$7,ROUND(L{i}*M{i},0),0)')
        ws.cell(row=i, column=17, value=f'=SUM(N{i}:P{i})')
        ws.cell(row=i, column=18, value=f'=L{i}+Q{i}')
        ws.cell(row=i, column=19, value=adj)
        ws.cell(row=i, column=20, value=f'=R{i}-S{i}')
        ws.cell(row=i, column=21, value=rcvd)
        ws.cell(row=i, column=22, value=f'=MAX(0,T{i}-U{i})')
        ws.cell(row=i, column=23, value=due)
        ws.cell(row=i, column=24, value=f'=IF(V{i}<=0,0,MAX(0,Settings_Lists!$C$6-W{i}))')
        ws.cell(row=i, column=25, value=f'=IF(V{i}<=0,"Paid",IF(X{i}=0,"Current",IF(X{i}<=30,"1-30 Days",IF(X{i}<=60,"31-60 Days",IF(X{i}<=90,"61-90 Days","90+ Days")))))')
        ws.cell(row=i, column=26, value=f'=IF(V{i}<=0,"Paid",IF(X{i}>0,"Overdue",IF(U{i}>0,"Partial","Pending")))')
        ws.cell(row=i, column=27, value=eway)
        ws.cell(row=i, column=28, value=g1)
        ws.cell(row=i, column=29, value=vch)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 30):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 18, 22, 26)), color=P['text'])
            if ci in (2, 23):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci == 13:
                c.number_format = '0%'; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (12, 14, 15, 16, 17, 18, 19, 20, 21, 22):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci == 24:
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 3, 4, 6, 9, 10, 25, 26, 28, 29):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'Z11:Z32', green_words=('Paid',), amber_words=('Partial', 'Pending'), red_words=('Overdue',))
    add_status_cf(ws, 'AB11:AB32', green_words=('Filed',), amber_words=('Pending',))
    add_dropdown(ws, 'D11:D32', '=Settings_Lists!$I$6:$I$12')
    add_dropdown(ws, 'H11:H32', '=Settings_Lists!$Q$6:$Q$12')
    add_dropdown(ws, 'I11:I32', '=Settings_Lists!$L$6:$L$12')
    add_dropdown(ws, 'F11:F32', '"B2B,B2C"')
    add_dropdown(ws, 'AB11:AB32', '"Filed,Pending,Amend"')
    ws.freeze_panes = 'F11'

    # =========================================================================
    # 5. PURCHASES (24 Vendor Bills + Auto 3-Way Match PO/Challan/E-Way + GSTR-2B)
    # =========================================================================
    ws = wb['Purchases']
    setup_sheet(ws, P, tab_color='4338CA', show_grid=True)
    add_banner(ws, P, 30,
               "INTERIOR TOMORROW — MATERIAL PURCHASES, 3-WAY MATCH (PO/CHALLAN/E-WAY) & GSTR-2B RECON",
               "Auto CGST/SGST vs IGST • Auto 3-Way Match verification gate (requires E-Way Bill when Bill ≥ ₹50,000) • Direct links to Inventory & BOQ • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 4, "Purchase Bills (Filtered)", "=SUBTOTAL(103,A11:A34)", P, FMT_INT)
    add_kpi_card(ws, 4, 5, 8, "Taxable Purchases", "=SUBTOTAL(109,M11:M34)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 9, 12, "Input GST (Total)", "=SUBTOTAL(109,R11:R34)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 13, 16, "Gross Purchases (incl GST)", "=SUBTOTAL(109,S11:S34)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 17, 20, "Paid to Vendors", "=SUBTOTAL(109,Y11:Y34)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 21, 25, "Vendor Balance Payable", "=SUBTOTAL(109,Z11:Z34)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 26, 30, "3-Way Holds / 2B Mismatches", '=COUNTIF(W11:W34,"HOLD*")+COUNTIF(X11:X34,"Mismatch")', P, FMT_INT, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 30, 11, 34, ['A', 'D', 'E', 'F', 'G', 'H', 'T', 'X', 'AC'], 'A', 'S', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 30, "  VENDOR PURCHASE REGISTER & DOCUMENT VERIFICATION  (Sort & Filter via ▼ arrows)", P)

    pur_hdrs = [
        'Bill No', 'Date', 'Month', 'Project ID', 'Vendor Name', 'Category', 'SKU',
        'Item Description', 'HSN', 'Qty', 'Unit', 'Place of Supply',
        'Taxable Amt (₹)', 'GST %', 'CGST (₹)', 'SGST (₹)', 'IGST (₹)', 'Total GST (₹)',
        'Bill Total (₹)', 'PO No', 'Challan No', 'E-Way Bill No', '3-Way Match',
        'GSTR-2B', 'Paid (₹)', 'Balance (₹)', 'Due Date', 'Aging Days', 'Status', 'Tally Vch No'
    ]
    pur_widths = [12, 11, 8, 9, 20, 16.5, 9, 23, 8.5, 7, 6.5, 16, 12, 7, 9.5, 9.5, 9.5, 10.5, 12.5, 10.5, 10.5, 12, 15.5, 10, 12, 12, 11, 8, 10.5, 11]
    add_excel_table(ws, 'tbl_IT_Purchases', 'A10:AD34', 10, pur_hdrs, P, col_widths=pur_widths)

    purchases = [
        ('ATP/042', D(2026, 4, 18), 'IT-P01', 'Avadh Timbers & Ply', 'Plywood & Hardware', 'MAT-01', 'BWP Marine Ply 18mm', '4412', 110, 'Sht', 'Uttar Pradesh (09)', 242000, 0.18, 'PO-101', 'CH-401', 'EWB-71001', 'Matched', 285560, D(2026, 5, 18), 'PUR-001'),
        ('RLH/118', D(2026, 4, 26), 'IT-P01', 'Royal Laminates House', 'Laminates & Veneer', 'MAT-02', 'Matte Walnut Laminate 1mm', '3920', 85, 'Sht', 'Uttar Pradesh (09)', 144500, 0.18, 'PO-102', 'CH-405', 'EWB-71008', 'Matched', 170510, D(2026, 5, 26), 'PUR-002'),
        ('LCS/209', D(2026, 5, 14), 'IT-P01', 'LumeCraft Studio Delhi', 'Lighting & Fixtures', 'MAT-03', 'Track & Pendant LED Lights', '9405', 45, 'Nos', 'Delhi (07)', 185000, 0.18, 'PO-103', 'CH-412', 'EWB-71022', 'Matched', 218300, D(2026, 6, 13), 'PUR-003'),
        ('KMD/088', D(2026, 5, 24), 'IT-P02', 'Kishangarh Marble Depot', 'Stone & Tiles', 'MAT-04', 'Statuario Quartz Slabs', '6802', 620, 'Sqft', 'Rajasthan (08)', 279000, 0.18, 'PO-104', 'CH-420', 'EWB-71041', 'Matched', 329220, D(2026, 6, 14), 'PUR-004'),
        ('MGE/304', D(2026, 6, 4),  'IT-P01', 'Metro Gypsum & Elec.', 'Gypsum & Electrical', 'MAT-05', 'Gypsum Boards + Channels', '6809', 140, 'Sht', 'Uttar Pradesh (09)', 98000, 0.18, 'PO-105', 'CH-431', 'EWB-71065', 'Matched', 115640, D(2026, 7, 4), 'PUR-005'),
        ('ATP/091', D(2026, 6, 19), 'IT-P02', 'Avadh Timbers & Ply', 'Plywood & Hardware', 'MAT-06', 'Hettich Hinges & Soft Close', '8302', 160, 'Set', 'Uttar Pradesh (09)', 128000, 0.18, 'PO-106', 'CH-444', 'EWB-71082', 'Matched', 151040, D(2026, 7, 19), 'PUR-006'),
        ('BAF/055', D(2026, 6, 28), 'IT-P01', 'Bespoke Artistry Furn.', 'Bespoke Furniture', 'MAT-07', 'Custom Sofa & Dining Set', '9403', 1, 'Lot', 'Uttar Pradesh (09)', 310000, 0.18, 'PO-107', 'CH-459', 'EWB-71102', 'Matched', 365800, D(2026, 8, 12), 'PUR-007'),
        ('APD/411', D(2026, 7, 9),  'IT-P01', 'Asian Paints Dealer LKO', 'Paint & Polish', 'MAT-08', 'Royale Emulsion & PU Polish', '3209', 90, 'Ltr', 'Uttar Pradesh (09)', 67500, 0.18, 'PO-108', 'CH-471', 'EWB-71124', 'Matched', 79650, D(2026, 7, 24), 'PUR-008'),
        ('RLH/203', D(2026, 7, 16), 'IT-P02', 'Royal Laminates House', 'Laminates & Veneer', 'MAT-09', 'Teak Veneer & Fluted Panels', '4412', 120, 'Sht', 'Uttar Pradesh (09)', 240000, 0.18, 'PO-109', 'CH-480', 'EWB-71149', 'Matched', 283200, D(2026, 8, 15), 'PUR-009'),
        ('VFE/112', D(2026, 7, 27), 'IT-P01', 'Verve FF&E Collections', 'FF&E & Decor', 'MAT-10', 'Rugs, Curtains & Artwork', '9403', 1, 'Lot', 'Haryana (06)', 145000, 0.18, 'PO-110', 'CH-493', 'EWB-71170', 'Matched', 171100, D(2026, 8, 26), 'PUR-010'),
        ('ATP/145', D(2026, 8, 11), 'IT-P03', 'Avadh Timbers & Ply', 'Plywood & Hardware', 'MAT-01', 'BWP Marine Ply 18mm', '4412', 95, 'Sht', 'Uttar Pradesh (09)', 209000, 0.18, 'PO-111', 'CH-508', 'EWB-71195', 'Matched', 246620, D(2026, 9, 10), 'PUR-011'),
        ('LCS/318', D(2026, 8, 22), 'IT-P02', 'LumeCraft Studio Delhi', 'Lighting & Fixtures', 'MAT-11', 'Warm Linear Profile & Chandelier', '9405', 38, 'Nos', 'Delhi (07)', 228000, 0.18, 'PO-112', 'CH-519', 'EWB-71215', 'Matched', 269040, D(2026, 9, 21), 'PUR-012'),
        ('KMD/154', D(2026, 9, 4),  'IT-P03', 'Kishangarh Marble Depot', 'Stone & Tiles', 'MAT-04', 'Statuario Quartz Slabs', '6802', 480, 'Sqft', 'Rajasthan (08)', 216000, 0.18, 'PO-113', 'CH-531', 'EWB-71240', 'Matched', 254880, D(2026, 9, 25), 'PUR-013'),
        ('BAF/119', D(2026, 9, 18), 'IT-P02', 'Bespoke Artistry Furn.', 'Bespoke Furniture', 'MAT-12', 'Cafe Booths & Marble Tables', '9403', 14, 'Nos', 'Uttar Pradesh (09)', 336000, 0.18, 'PO-114', 'CH-547', 'EWB-71264', 'Matched', 396480, D(2026, 11, 2), 'PUR-014'),
        ('MGE/421', D(2026, 10, 2), 'IT-P03', 'Metro Gypsum & Elec.', 'Gypsum & Electrical', 'MAT-05', 'Gypsum Boards + Channels', '6809', 110, 'Sht', 'Uttar Pradesh (09)', 77000, 0.18, 'PO-115', 'CH-560', 'EWB-71290', 'Matched', 90860, D(2026, 11, 1), 'PUR-015'),
        ('RLH/290', D(2026, 10, 14),'IT-P03', 'Royal Laminates House', 'Laminates & Veneer', 'MAT-02', 'Matte Walnut Laminate 1mm', '3920', 60, 'Sht', 'Uttar Pradesh (09)', 102000, 0.18, 'PO-116', 'CH-574', 'EWB-71312', 'Mismatch', 60000, D(2026, 11, 13), 'PUR-016'),
        ('APD/582', D(2026, 10, 22),'IT-P02', 'Asian Paints Dealer LKO', 'Paint & Polish', 'MAT-13', 'Texture Coat & Exterior Primer', '3209', 65, 'Ltr', 'Uttar Pradesh (09)', 41600, 0.18, 'PO-117', 'CH-581', 'NA (<50k)', 'Matched', 49088, D(2026, 11, 6), 'PUR-017'),
        ('ATP/214', D(2026, 11, 3), 'IT-P04', 'Avadh Timbers & Ply', 'Plywood & Hardware', 'MAT-01', 'BWP Marine Ply 18mm (HQ)', '4412', 130, 'Sht', 'Uttar Pradesh (09)', 286000, 0.18, 'PO-118', 'CH-595', 'EWB-71340', 'Matched', 150000, D(2026, 12, 3), 'PUR-018'),
        ('BAF/176', D(2026, 11, 12),'IT-P03', 'Bespoke Artistry Furn.', 'Bespoke Furniture', 'MAT-14', 'Master Bed & Lounge Chairs', '9403', 1, 'Lot', 'Uttar Pradesh (09)', 225000, 0.18, 'PO-119', 'CH-604', '', 'Matched', 0, D(2026, 12, 27), 'PUR-019'),
        ('VFE/205', D(2026, 11, 21),'IT-P02', 'Verve FF&E Collections', 'FF&E & Decor', 'MAT-15', 'Ceramic Planters & Brass Decor', '9405', 25, 'Nos', 'Haryana (06)', 92000, 0.18, 'PO-120', 'CH-618', 'EWB-71378', 'Mismatch', 0, D(2026, 12, 21), 'PUR-020'),
        ('MGE/512', D(2026, 11, 29),'IT-P06', 'Metro Gypsum & Elec.', 'Gypsum & Electrical', 'MAT-16', 'Track Wires, DB & Switches', '8536', 1, 'Lot', 'Uttar Pradesh (09)', 84000, 0.18, 'PO-121', 'CH-629', 'EWB-71401', 'Matched', 50000, D(2026, 12, 29), 'PUR-021'),
        ('LCS/405', D(2026, 12, 6), 'IT-P04', 'LumeCraft Studio Delhi', 'Lighting & Fixtures', 'MAT-03', 'Linear LEDs & Downlights', '9405', 60, 'Nos', 'Delhi (07)', 240000, 0.18, 'PO-122', 'CH-640', 'EWB-71422', 'Pending', 0, D(2027, 1, 5), 'PUR-022'),
        ('RLH/344', D(2026, 12, 13),'IT-P06', 'Royal Laminates House', 'Laminates & Veneer', 'MAT-09', 'Acrylic Pastel Shutters/Sheets', '3920', 48, 'Sht', 'Uttar Pradesh (09)', 96000, 0.18, 'PO-123', '', 'EWB-71448', 'Pending', 0, D(2027, 1, 12), 'PUR-023'),
        ('APD/640', D(2026, 12, 19),'IT-P02', 'Asian Paints Dealer LKO', 'Paint & Polish', 'MAT-08', 'Touch-up Emulsion & Wood Seal', '3209', 40, 'Ltr', 'Uttar Pradesh (09)', 32000, 0.18, 'PO-124', 'CH-652', 'NA (<50k)', 'Pending', 37760, D(2027, 1, 3), 'PUR-024'),
    ]
    # Note: PUR-019 missing E-Way Bill (Bill >= 50k -> HOLD - Missing Doc!), PUR-023 missing Challan (-> HOLD - Missing Doc!),
    # PUR-016 & PUR-020 GSTR-2B Mismatch (highlights MSME & 2B risk on Vendors sheet!)
    for i, pr in enumerate(purchases, start=11):
        bno, dt_, pid, ven, cat, sku, desc, hsn, qty, unit, pos, tax, gr, po, ch, ewb, g2b, paid, due, vch = pr
        ws.cell(row=i, column=1, value=bno)
        ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=pid)
        ws.cell(row=i, column=5, value=ven)
        ws.cell(row=i, column=6, value=cat)
        ws.cell(row=i, column=7, value=sku)
        ws.cell(row=i, column=8, value=desc)
        ws.cell(row=i, column=9, value=hsn)
        ws.cell(row=i, column=10, value=qty)
        ws.cell(row=i, column=11, value=unit)
        ws.cell(row=i, column=12, value=pos)
        ws.cell(row=i, column=13, value=tax)
        ws.cell(row=i, column=14, value=gr)
        ws.cell(row=i, column=15, value=f'=IF(L{i}=Settings_Lists!$C$7,ROUND(M{i}*N{i}/2,0),0)')
        ws.cell(row=i, column=16, value=f'=IF(L{i}=Settings_Lists!$C$7,ROUND(M{i}*N{i}/2,0),0)')
        ws.cell(row=i, column=17, value=f'=IF(L{i}<>Settings_Lists!$C$7,ROUND(M{i}*N{i},0),0)')
        ws.cell(row=i, column=18, value=f'=SUM(O{i}:Q{i})')
        ws.cell(row=i, column=19, value=f'=M{i}+R{i}')
        ws.cell(row=i, column=20, value=po)
        ws.cell(row=i, column=21, value=ch)
        ws.cell(row=i, column=22, value=ewb)
        ws.cell(row=i, column=23, value=f'=IF(AND(T{i}<>"",U{i}<>"",OR(S{i}<50000,V{i}<>"")),"VERIFIED","HOLD - Missing Doc")')
        ws.cell(row=i, column=24, value=g2b)
        ws.cell(row=i, column=25, value=paid)
        ws.cell(row=i, column=26, value=f'=MAX(0,S{i}-Y{i})')
        ws.cell(row=i, column=27, value=due)
        ws.cell(row=i, column=28, value=f'=IF(Z{i}<=0,0,MAX(0,Settings_Lists!$C$6-AA{i}))')
        ws.cell(row=i, column=29, value=f'=IF(Z{i}<=0,"Paid",IF(LEFT(W{i},4)="HOLD","HOLD",IF(AB{i}>0,"Overdue",IF(Y{i}>0,"Partial","Pending"))))')
        ws.cell(row=i, column=30, value=vch)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 31):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 19, 23, 26, 29)), color=P['text'])
            if ci in (2, 27):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci == 14:
                c.number_format = '0%'; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (13, 15, 16, 17, 18, 19, 25, 26):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (10, 28):
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 3, 4, 7, 9, 11, 20, 21, 22, 23, 24, 29, 30):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'W11:W34', green_words=('VERIFIED',), red_words=('HOLD - Missing Doc',))
    add_status_cf(ws, 'X11:X34', green_words=('Matched',), amber_words=('Pending',), red_words=('Mismatch',))
    add_status_cf(ws, 'AC11:AC34', green_words=('Paid',), amber_words=('Partial', 'Pending'), red_words=('Overdue', 'HOLD'))
    add_dropdown(ws, 'D11:D34', '=Settings_Lists!$I$6:$I$12')
    add_dropdown(ws, 'F11:F34', '=Settings_Lists!$M$6:$M$13')
    add_dropdown(ws, 'L11:L34', '=Settings_Lists!$Q$6:$Q$12')
    add_dropdown(ws, 'X11:X34', '"Matched,Mismatch,Pending"')
    ws.freeze_panes = 'F11'

    # =========================================================================
    # 6. INVENTORY (16 Studio/Site Material & FF&E SKUs linked to Purchases!)
    # =========================================================================
    ws = wb['Inventory']
    setup_sheet(ws, P, tab_color='0284C7', show_grid=True)
    add_banner(ws, P, 16,
               "INTERIOR TOMORROW — SITE MATERIAL, HARDWARE & FF&E INVENTORY REGISTER",
               "Purchased Qty auto-pulls from Purchases register via SUMIFS • Live Stock Valuation & Low-Stock Reorder Alerts • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Total SKUs Tracked", "=SUBTOTAL(103,A11:A26)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Total Purchased Qty", "=SUBTOTAL(109,G11:G26)", P, FMT_INT)
    add_kpi_card(ws, 4, 7, 9, "Total Closing Qty", "=SUBTOTAL(109,I11:I26)", P, FMT_INT)
    add_kpi_card(ws, 4, 10, 12, "Closing Stock Value (₹)", "=SUBTOTAL(109,K11:K26)", P, FMT_INR_CUR, accent_color='0F766E')
    add_kpi_card(ws, 4, 13, 14, "Low Stock Items", '=COUNTIF(M11:M26,"LOW STOCK")', P, FMT_INT, accent_color='DC2626')
    add_kpi_card(ws, 4, 15, 16, "Reorder Soon", '=COUNTIF(M11:M26,"REORDER")', P, FMT_INT, accent_color='D97706')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 16, 11, 26, ['A', 'B', 'C', 'D', 'M', 'N', 'O'], 'A', 'K', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 16, "  INVENTORY STOCK REGISTER  (Purchased In auto-updates whenever you add rows in Purchases)", P)

    inv_hdrs = ['SKU', 'Item Name', 'Category', 'HSN', 'Unit', 'Opening Qty', 'Purchased In (Auto)',
                'Issued to Sites', 'Closing Qty', 'Unit Cost (₹)', 'Stock Value (₹)', 'Reorder Level',
                'Stock Status', 'Last Project', 'Storage Location', 'Remarks']
    inv_widths = [9.5, 25, 18, 8.5, 6.5, 10, 12, 11, 10, 11, 13, 10, 12, 10, 18, 22]
    add_excel_table(ws, 'tbl_IT_Inventory', 'A10:P26', 10, inv_hdrs, P, col_widths=inv_widths)

    inv_items = [
        ('MAT-01', 'BWP Marine Plywood 18mm', 'Plywood & Hardware', '4412', 'Sht', 25, 315, 2200, 35, 'IT-P04', 'Gomti Nagar Godown', 'Core fit-out stock'),
        ('MAT-02', 'Matte Walnut Laminate 1mm', 'Laminates & Veneer', '3920', 'Sht', 15, 148, 1700, 25, 'IT-P03', 'Gomti Nagar Godown', 'Fast-moving finish'),
        ('MAT-03', 'Track & Pendant LED Lights', 'Lighting & Fixtures', '9405', 'Nos', 8, 92, 4050, 20, 'IT-P04', 'Studio Store Rack A', 'Order before HQ install'),
        ('MAT-04', 'Statuario Quartz Slabs', 'Stone & Tiles', '6802', 'Sqft', 120, 1150, 450, 150, 'IT-P03', 'Shaheed Path Yard', 'Check breakage on receipt'),
        ('MAT-05', 'Gypsum Boards + Channels', 'Gypsum & Electrical', '6809', 'Sht', 30, 255, 700, 30, 'IT-P03', 'Gomti Nagar Godown', 'Reorder threshold close'),
        ('MAT-06', 'Hettich Hinges & Soft Close', 'Plywood & Hardware', '8302', 'Set', 20, 155, 800, 30, 'IT-P02', 'Studio Store Rack B', 'Low buffer'),
        ('MAT-07', 'Custom Sofa & Dining Set', 'Bespoke Furniture', '9403', 'Lot', 0, 1, 310000, 0, 'IT-P01', 'Direct to Site', 'Project-specific'),
        ('MAT-08', 'Royale Emulsion & PU Polish', 'Paint & Polish', '3209', 'Ltr', 18, 120, 760, 25, 'IT-P02', 'Studio Store Rack C', 'Reorder soon'),
        ('MAT-09', 'Teak Veneer & Fluted Panels', 'Laminates & Veneer', '4412', 'Sht', 10, 155, 2000, 20, 'IT-P06', 'Gomti Nagar Godown', 'Verify shade batch'),
        ('MAT-10', 'Rugs, Curtains & Artwork', 'FF&E & Decor', '9403', 'Lot', 0, 1, 145000, 0, 'IT-P01', 'Direct to Site', 'Delivered to Villa'),
        ('MAT-11', 'Warm Linear Profile & Chand.', 'Lighting & Fixtures', '9405', 'Nos', 4, 34, 6000, 10, 'IT-P02', 'Studio Store Rack A', 'LOW - Order spare drivers'),
        ('MAT-12', 'Cafe Booths & Marble Tables', 'Bespoke Furniture', '9403', 'Nos', 0, 14, 24000, 0, 'IT-P02', 'Direct to Site', 'Installed at Cafe'),
        ('MAT-13', 'Texture Coat & Primer', 'Paint & Polish', '3209', 'Ltr', 12, 60, 640, 20, 'IT-P02', 'Studio Store Rack C', 'Reorder check'),
        ('MAT-14', 'Master Bed & Lounge Chairs', 'Bespoke Furniture', '9403', 'Lot', 0, 1, 225000, 0, 'IT-P03', 'In Transit', 'Await E-Way doc'),
        ('MAT-15', 'Ceramic Planters & Decor', 'FF&E & Decor', '9405', 'Nos', 6, 18, 3680, 10, 'IT-P02', 'Studio Display', 'Cafe styling staging'),
        ('MAT-16', 'Track Wires, DB & Switches', 'Gypsum & Electrical', '8536', 'Lot', 0, 1, 84000, 0, 'IT-P06', 'Direct to Site', 'Handed to elec. team'),
    ]
    for i, it in enumerate(inv_items, start=11):
        sku, name, cat, hsn, unit, op, issued, ucost, reord, proj, loc, rem = it
        ws.cell(row=i, column=1, value=sku)
        ws.cell(row=i, column=2, value=name)
        ws.cell(row=i, column=3, value=cat)
        ws.cell(row=i, column=4, value=hsn)
        ws.cell(row=i, column=5, value=unit)
        ws.cell(row=i, column=6, value=op)
        ws.cell(row=i, column=7, value=f'=SUMIFS(Purchases!$J$11:$J$34,Purchases!$G$11:$G$34,A{i})')
        ws.cell(row=i, column=8, value=issued)
        ws.cell(row=i, column=9, value=f'=F{i}+G{i}-H{i}')
        ws.cell(row=i, column=10, value=ucost)
        ws.cell(row=i, column=11, value=f'=I{i}*J{i}')
        ws.cell(row=i, column=12, value=reord)
        ws.cell(row=i, column=13, value=f'=IF(L{i}=0,"OK",IF(I{i}<L{i},"LOW STOCK",IF(I{i}<=L{i}*1.25,"REORDER","OK")))')
        ws.cell(row=i, column=14, value=proj)
        ws.cell(row=i, column=15, value=loc)
        ws.cell(row=i, column=16, value=rem)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 17):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 9, 11, 13)), color=P['text'])
            if ci in (6, 7, 8, 9, 12):
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (10, 11):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 4, 5, 13, 14):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'M11:M26', green_words=('OK',), amber_words=('REORDER',), red_words=('LOW STOCK',))
    ws.freeze_panes = 'C11'

    # =========================================================================
    # 7. EXPENSE & SITE PETTY CASH (24 Vouchers + Category Summary & Chart)
    # =========================================================================
    ws = wb['Expense_PettyCash']
    setup_sheet(ws, P, tab_color='D97706', show_grid=True)
    add_banner(ws, P, 18,
               "INTERIOR TOMORROW — STUDIO EXPENSES & SITE PETTY CASH VOUCHER REGISTER",
               "Linked to BOQ cost-centers (Project ID) & GST ITC tracker • Auto receipt & approval checks • Category breakdown chart below • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Vouchers (Filtered)", "=SUBTOTAL(103,A11:A34)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Base Expense (Ex-GST)", "=SUBTOTAL(109,H11:H34)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "GST on Expenses", "=SUBTOTAL(109,I11:I34)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 10, 12, "Total Expense (incl GST)", "=SUBTOTAL(109,J11:J34)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 13, 15, "Eligible Expense ITC", '=SUMIFS(I11:I34,M11:M34,"Yes")', P, FMT_INR_CUR, accent_color='0F766E')
    add_kpi_card(ws, 4, 16, 18, "Missing Bills / Pending", '=COUNTIF(L11:L34,"No")+COUNTIF(P11:P34,"Pending")', P, FMT_INT, accent_color='D97706')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 18, 11, 34, ['A', 'D', 'E', 'F', 'G', 'K', 'P', 'Q'], 'A', 'J', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 18, "  DAILY EXPENSE & PETTY CASH VOUCHER LOG  (Use header ▼ arrows to Sort / Filter)", P)

    ex_hdrs = ['Voucher No', 'Date', 'Month', 'Project ID', 'Expense Category', 'Paid To',
               'Particulars / Site Note', 'Base Amt (₹)', 'GST Amt (₹)', 'Total Amt (₹)',
               'Mode', 'Bill?', 'ITC Elig?', 'Approved By', 'Paid?', 'Status', 'Tally Vch No', 'Remarks']
    ex_widths = [11.5, 11, 8, 9.5, 19, 17, 25, 11.5, 10, 12, 11, 6.5, 8, 13, 6.5, 10, 11, 18]
    add_excel_table(ws, 'tbl_IT_Expenses', 'A10:R34', 10, ex_hdrs, P, col_widths=ex_widths)

    expenses = [
        ('EXP-001', D(2026, 4, 5),  'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'April studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-101', 'Monthly lease'),
        ('EXP-002', D(2026, 4, 15), 'IT-P01', 'Site Petty Cash', 'Site Supv. Manoj', 'Tea, unloading & misc Villa', 14500, 0, 'Cash', 'Yes', 'No', 'PM', 'Yes', 'CSH-101', 'Signed vouchers'),
        ('EXP-003', D(2026, 4, 28), 'STUDIO', 'Salaries & Stipends', 'Studio Staff Payroll', 'April design & accounts payroll', 185000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-104', 'Bank batch'),
        ('EXP-004', D(2026, 5, 6),  'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'May studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-112', ''),
        ('EXP-005', D(2026, 5, 19), 'IT-P02', 'Travel & Conveyance', 'Cab / Fuel Imprest', 'Site visits Hazratganj & vendor', 11200, 0, 'UPI', 'Yes', 'No', 'Architect', 'Yes', 'PAY-119', ''),
        ('EXP-006', D(2026, 5, 29), 'STUDIO', 'Salaries & Stipends', 'Studio Staff Payroll', 'May payroll disbursement', 185000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-125', ''),
        ('EXP-007', D(2026, 6, 5),  'STUDIO', 'Software & Tally', 'Tally / AutoCAD Renew', 'Annual CAD & Tally Prime TSS', 42000, 7560, 'Card', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-132', 'Tax invoice saved'),
        ('EXP-008', D(2026, 6, 17), 'IT-P01', 'Site Labour Misc', 'Daily Wage Helpers', 'Material shifting & cleaning', 22500, 0, 'Cash', 'Yes', 'No', 'Site Supv', 'Yes', 'CSH-118', 'Muster roll'),
        ('EXP-009', D(2026, 6, 26), 'STUDIO', 'Electricity & Internet', 'MVVNL & Airtel Biz', 'Studio power & fiber Q1', 28400, 2160, 'UPI', 'Yes', 'Yes', 'Accounts', 'Yes', 'PAY-141', ''),
        ('EXP-010', D(2026, 7, 5),  'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'July studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-150', ''),
        ('EXP-011', D(2026, 7, 14), 'IT-P02', 'Site Petty Cash', 'Site Supv. Deepak', 'Fasteners, tape & debris removal', 19800, 0, 'Cash', 'Yes', 'No', 'PM', 'Yes', 'CSH-130', ''),
        ('EXP-012', D(2026, 7, 29), 'STUDIO', 'Marketing & Samples', 'PrintCraft Lucknow', 'Material boxes & portfolio books', 34000, 6120, 'UPI', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-162', ''),
        ('EXP-013', D(2026, 8, 5),  'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'August studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-171', ''),
        ('EXP-014', D(2026, 8, 18), 'IT-P03', 'Travel & Conveyance', 'Fleet / Fuel Card', 'Golf City site supervisions', 14200, 0, 'Card', 'Yes', 'No', 'Architect', 'Yes', 'PAY-180', ''),
        ('EXP-015', D(2026, 8, 30), 'STUDIO', 'Salaries & Stipends', 'Studio Staff Payroll', 'Aug payroll incl. site bonus', 210000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-188', ''),
        ('EXP-016', D(2026, 9, 8),  'IT-P01', 'Client Hospitality', 'Handover Hamper & Shoot', 'Photography & handover event', 38000, 6840, 'Card', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-196', 'Portfolio photos'),
        ('EXP-017', D(2026, 9, 22), 'IT-P02', 'Site Labour Misc', 'Skilled Helper Gang', 'Bar counter shifting & scaffold', 29500, 0, 'Cash', 'Yes', 'No', 'PM', 'Yes', 'CSH-149', ''),
        ('EXP-018', D(2026, 10, 5), 'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'Oct studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-209', ''),
        ('EXP-019', D(2026, 10, 19),'IT-P03', 'Site Petty Cash', 'Site Supv. Manoj', 'Marble polishing consumables', 24600, 0, 'Cash', 'No', 'No', 'Pending', 'Yes', 'CSH-162', 'Bill awaited!'),
        ('EXP-020', D(2026, 11, 5), 'STUDIO', 'Studio Rent', 'Vibhuti Estates Pvt Ltd', 'Nov studio rent - Gomti Nagar', 65000, 11700, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-224', ''),
        ('EXP-021', D(2026, 11, 16),'IT-P04', 'Repairs & Printing', 'Repro Plotters LKO', 'A1/A0 GFC working drawings print', 18500, 3330, 'UPI', 'Yes', 'Yes', 'Architect', 'Yes', 'PAY-231', ''),
        ('EXP-022', D(2026, 11, 28),'IT-P06', 'Site Petty Cash', 'Site Supv. Deepak', 'Demolition debris & local tempo', 16400, 0, 'Cash', 'Yes', 'No', 'PM', 'Yes', 'CSH-175', ''),
        ('EXP-023', D(2026, 12, 8), 'STUDIO', 'Electricity & Internet', 'MVVNL & Airtel Biz', 'Studio power & fiber Q3', 26800, 2016, 'UPI', 'Yes', 'Yes', 'Accounts', 'Yes', 'PAY-244', ''),
        ('EXP-024', D(2026, 12, 20),'IT-P04', 'Client Hospitality', 'Boardroom Mockup Review', 'Sample display & catering', 14800, 2664, 'Card', 'Yes', 'Yes', 'Director', 'No', 'JRN-250', 'Reimbursement due'),
    ]
    for i, ex in enumerate(expenses, start=11):
        vno, dt_, pid, cat, pto, desc, base, gst, mode, bill, itc, app, paid, tvch, rem = ex
        ws.cell(row=i, column=1, value=vno)
        ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=pid)
        ws.cell(row=i, column=5, value=cat)
        ws.cell(row=i, column=6, value=pto)
        ws.cell(row=i, column=7, value=desc)
        ws.cell(row=i, column=8, value=base)
        ws.cell(row=i, column=9, value=gst)
        ws.cell(row=i, column=10, value=f'=H{i}+I{i}')
        ws.cell(row=i, column=11, value=mode)
        ws.cell(row=i, column=12, value=bill)
        ws.cell(row=i, column=13, value=itc)
        ws.cell(row=i, column=14, value=app)
        ws.cell(row=i, column=15, value=paid)
        ws.cell(row=i, column=16, value=f'=IF(L{i}="No","HOLD",IF(O{i}="Yes","Paid","Pending"))')
        ws.cell(row=i, column=17, value=tvch)
        ws.cell(row=i, column=18, value=rem)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 19):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 10, 16)), color=P['text'])
            if ci == 2:
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (8, 9, 10):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 4, 11, 12, 13, 14, 15, 16, 17):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'P11:P34', green_words=('Paid',), amber_words=('Pending',), red_words=('HOLD',))
    add_status_cf(ws, 'L11:L34', green_words=('Yes',), red_words=('No',))
    add_dropdown(ws, 'D11:D34', '=Settings_Lists!$I$6:$I$12')
    add_dropdown(ws, 'E11:E34', '=Settings_Lists!$N$6:$N$15')
    add_dropdown(ws, 'K11:K34', '=Settings_Lists!$K$6:$K$11')
    add_dropdown(ws, 'L11:M34', '"Yes,No"')
    add_dropdown(ws, 'O11:O34', '"Yes,No"')
    ws.freeze_panes = 'F11'

    # Expense by Category Summary & Bar Chart (Row 36..47)
    exp_cats = ['Studio Rent', 'Salaries & Stipends', 'Site Petty Cash', 'Site Labour Misc',
                'Client Hospitality', 'Software & Tally', 'Electricity & Internet',
                'Marketing & Samples', 'Travel & Conveyance', 'Repairs & Printing']
    add_section_header(ws, 36, 1, 5, "  EXPENSE SUMMARY BY CATEGORY (Live SUMIFS)", P)
    for ci, h in enumerate(['Category', 'Base (₹)', 'GST (₹)', 'Total (₹)', '% Share'], 1):
        c = ws.cell(row=37, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for idx, ec in enumerate(exp_cats, start=38):
        ws.cell(row=idx, column=1, value=ec)
        ws.cell(row=idx, column=2, value=f'=SUMIFS($H$11:$H$34,$E$11:$E$34,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS($I$11:$I$34,$E$11:$E$34,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=B{idx}+C{idx}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=f'=IFERROR(D{idx}/SUM($D$38:$D$47),0)').number_format = FMT_PCT
        style_range(ws, 1, idx, 5, idx, fill=make_fill('FFFFFF' if idx % 2 == 0 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[idx].height = 17.5

    ch_exp = style_bar_chart("Expenses by Category (₹ incl GST)", ws, 4, 4, 37, 47, 1, P,
                             chart_type='bar', width=18, height=8.5, colors=['B45309'])
    ws.add_chart(ch_exp, 'G36')

    # =========================================================================
    # 8. SUB-CONTRACTORS (16 RA Bills + Advance Adj + Retention + Auto TDS 194C/194J/20%)
    # =========================================================================
    ws = wb['SubContractors']
    setup_sheet(ws, P, tab_color='BE123C', show_grid=True)
    add_banner(ws, P, 23,
               "INTERIOR TOMORROW — SUB-CONTRACTOR RA BILLS, RETENTION HOLDS & AUTO TDS (194C / 194J)",
               "Auto PAN lookup from Vendors master • Missing PAN triggers 20% TDS automatically • Advance adjustment & Security Retention Hold tracking • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Running Bills", "=SUBTOTAL(103,A11:A26)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Gross Work Value", "=SUBTOTAL(109,H11:H26)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "Advances Adjusted", "=SUBTOTAL(109,J11:J26)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 10, 12, "Security Retention Held", "=SUBTOTAL(109,L11:L26)", P, FMT_INR_CUR, accent_color='2563EB')
    add_kpi_card(ws, 4, 13, 15, "TDS Deducted (Auto)", "=SUBTOTAL(109,P11:P26)", P, FMT_INR_CUR, accent_color='B45309')
    add_kpi_card(ws, 4, 16, 19, "Paid Out (Net)", "=SUBTOTAL(109,R11:R26)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 20, 23, "Balance Payable (Net)", "=SUBTOTAL(109,S11:S26)", P, FMT_INR_CUR, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 23, 11, 26, ['A', 'D', 'E', 'F', 'G', 'M', 'U', 'V'], 'A', 'H', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 23, "  SUB-CONTRACTOR BILLING & STATUTORY DEDUCTION REGISTER  (PAN='No' auto-applies 20% TDS!)", P)

    sc_hdrs = [
        'RA Bill ID', 'Date', 'Month', 'Project ID', 'Contractor Name', 'Trade',
        'Work Description', 'Gross Work (₹)', 'GST Amt (₹)', 'Adv Adj (₹)', 'Ret %',
        'Retention Held (₹)', 'TDS Sec', 'PAN?', 'TDS Rate', 'TDS Amt (₹)',
        'Net Payable (₹)', 'Paid (₹)', 'Balance Due (₹)', 'Ret Release Due',
        'Status', 'Challan / 26Q', 'Tally Vch No'
    ]
    sc_widths = [11, 11, 8, 9, 21, 15, 24, 12, 10, 10.5, 6.5, 11.5, 9.5, 6.5, 8, 10, 12.5, 12, 12, 11.5, 12, 12.5, 11]
    add_excel_table(ws, 'tbl_IT_SubCon', 'A10:W26', 10, sc_hdrs, P, col_widths=sc_widths)

    subcons = [
        ('SC-001', D(2026, 4, 29), 'IT-P01', 'Gomti Civil Buildtech', 'Civil & Masonry', 'Demolition, brickwork & plaster', 190000, 34200, 30000, 0.05, '194C-Co', 181400, D(2027, 4, 29), 'CHL-0426 / Q1', 'JRN-011'),
        ('SC-002', D(2026, 5, 18), 'IT-P01', 'SkyLine False Ceiling', 'False Ceiling & POP', 'Gypsum grid & cove work', 115000, 20700, 15000, 0.05, '194C-Co', 112650, D(2027, 5, 18), 'CHL-0526 / Q1', 'JRN-019'),
        ('SC-003', D(2026, 6, 12), 'IT-P01', 'Ramesh Carpentry Works', 'Carpentry', 'Wardrobes, kitchen & paneling', 240000, 0, 40000, 0.05, '194C-Ind', 185600, D(2027, 6, 12), 'CHL-0626 / Q1', 'JRN-027'),
        ('SC-004', D(2026, 6, 25), 'IT-P01', 'PowerGrid Elec. Team', 'Electrical', 'Concealed wiring & DB install', 88000, 0, 10000, 0.05, '194C-Ind', 72720, D(2027, 6, 25), 'CHL-0626 / Q1', 'JRN-031'),
        ('SC-005', D(2026, 7, 15), 'IT-P02', 'Gomti Civil Buildtech', 'Civil & Masonry', 'Cafe flooring, bar & washroom', 260000, 46800, 40000, 0.05, '194C-Co', 248600, D(2027, 7, 15), 'CHL-0726 / Q2', 'JRN-041'),
        ('SC-006', D(2026, 7, 26), 'IT-P04', 'Ar. Kabir Design Studio', 'Design / CAD Tech', 'Working drawing consultancy', 150000, 27000, 0, 0.00, '194J-Prof', 162000, D(2026, 8, 10), 'CHL-0726 / Q2', 'JRN-047'),
        ('SC-007', D(2026, 8, 14), 'IT-P02', 'SkyLine False Ceiling', 'False Ceiling & POP', 'Baffle ceiling & acoustic POP', 165000, 29700, 20000, 0.05, '194C-Co', 163150, D(2027, 8, 14), 'CHL-0826 / Q2', 'JRN-055'),
        ('SC-008', D(2026, 8, 28), 'IT-P02', 'Ramesh Carpentry Works', 'Carpentry', 'Bar paneling & wooden soffits', 210000, 0, 25000, 0.05, '194C-Ind', 172400, D(2027, 8, 28), 'CHL-0826 / Q2', 'JRN-063'),
        ('SC-009', D(2026, 9, 9),  'IT-P01', 'Suresh Plumbing & Tile', 'Plumbing', 'Sanitary fixtures & handover fix', 62000, 0, 0, 0.05, '194C-Ind', 46500, D(2027, 9, 9), 'CHL-0926 / Q2', 'JRN-070'),
        ('SC-010', D(2026, 9, 25), 'IT-P03', 'Gomti Civil Buildtech', 'Civil & Masonry', 'Penthouse wall rework & floor', 180000, 32400, 25000, 0.05, '194C-Co', 174800, D(2027, 9, 25), 'CHL-0926 / Q2', 'JRN-078'),
        ('SC-011', D(2026, 10, 12),'IT-P03', 'PowerGrid Elec. Team', 'Electrical', 'Automation wiring & profiles', 96000, 0, 10000, 0.05, '194C-Ind', 80240, D(2027, 10, 12), 'CHL-1026 / Q3', 'JRN-089'),
        ('SC-012', D(2026, 10, 27),'IT-P04', 'Ar. Kabir Design Studio', 'Design / CAD Tech', '3D modeling & CAD technicals', 120000, 21600, 0, 0.00, '194J-Tech', 80000, D(2026, 11, 12), 'CHL-1026 / Q3', 'JRN-096'),
        ('SC-013', D(2026, 11, 10),'IT-P03', 'Ramesh Carpentry Works', 'Carpentry', 'Bedroom wardrobes & TV unit', 225000, 0, 30000, 0.05, '194C-Ind', 100000, D(2027, 11, 10), 'CHL-1126 / Q3', 'JRN-108'),
        ('SC-014', D(2026, 11, 24),'IT-P06', 'Gomti Civil Buildtech', 'Civil & Masonry', 'Salon partitions & tile laying', 145000, 26100, 20000, 0.05, '194C-Co', 60000, D(2027, 11, 24), 'CHL-1126 / Q3', 'JRN-116'),
        ('SC-015', D(2026, 12, 7), 'IT-P06', 'SkyLine False Ceiling', 'False Ceiling & POP', 'Curved POP & track lighting', 88000, 15840, 0, 0.05, '194C-Co', 0, D(2027, 12, 7), 'Due 07-Jan-27', 'JRN-125'),
        ('SC-016', D(2026, 12, 18),'IT-P02', 'Suresh Plumbing & Tile', 'Plumbing', 'Cafe drain & RO line (No PAN!)', 55000, 0, 5000, 0.05, '194C-Ind', 0, D(2027, 12, 18), 'Due 07-Jan-27', 'JRN-133'),
    ]
    # Note: Suresh Plumbing has PAN = No in Vendors -> AUTO 20% TDS kicks in on SC-009 and SC-016!
    for i, sc in enumerate(subcons, start=11):
        rid, dt_, pid, cname, trade, desc, gross, gst, adv, retp, tsec, paid, rdue, chln, vch = sc
        ws.cell(row=i, column=1, value=rid)
        ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=pid)
        ws.cell(row=i, column=5, value=cname)
        ws.cell(row=i, column=6, value=trade)
        ws.cell(row=i, column=7, value=desc)
        ws.cell(row=i, column=8, value=gross)
        ws.cell(row=i, column=9, value=gst)
        ws.cell(row=i, column=10, value=adv)
        ws.cell(row=i, column=11, value=retp)
        ws.cell(row=i, column=12, value=f'=ROUND(H{i}*K{i},0)')
        ws.cell(row=i, column=13, value=tsec)
        ws.cell(row=i, column=14, value=f'=IFERROR(VLOOKUP(E{i},Vendors!$B$11:$H$24,7,FALSE),"Yes")')
        ws.cell(row=i, column=15, value=f'=IF(N{i}="No",Settings_Lists!$C$24,IFERROR(VLOOKUP(M{i},Settings_Lists!$A$18:$C$23,3,FALSE),0))')
        ws.cell(row=i, column=16, value=f'=ROUND(H{i}*O{i},0)')
        ws.cell(row=i, column=17, value=f'=H{i}+I{i}-J{i}-L{i}-P{i}')
        ws.cell(row=i, column=18, value=paid)
        ws.cell(row=i, column=19, value=f'=MAX(0,Q{i}-R{i})')
        ws.cell(row=i, column=20, value=rdue)
        ws.cell(row=i, column=21, value=f'=IF(S{i}<=0,IF(L{i}>0,"Retention Hold","Paid"),IF((Settings_Lists!$C$6-B{i})>21,"Overdue",IF(R{i}>0,"Partial","Pending")))')
        ws.cell(row=i, column=22, value=chln)
        ws.cell(row=i, column=23, value=vch)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 24):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 16, 17, 19, 21)), color=P['text'])
            if ci in (2, 20):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (11, 15):
                c.number_format = FMT_PCT_0 if ci == 11 else FMT_PCT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (8, 9, 10, 12, 16, 17, 18, 19):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 4, 13, 14, 21, 22, 23):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'U11:U26', green_words=('Paid',), amber_words=('Partial', 'Pending'), red_words=('Overdue',), blue_words=('Retention Hold',))
    add_status_cf(ws, 'N11:N26', green_words=('Yes',), red_words=('No',))
    add_dropdown(ws, 'D11:D26', '=Settings_Lists!$I$6:$I$12')
    add_dropdown(ws, 'F11:F26', '=Settings_Lists!$O$6:$O$12')
    add_dropdown(ws, 'M11:M26', '=Settings_Lists!$P$6:$P$11')
    ws.freeze_panes = 'F11'

    # =========================================================================
    # 9. CASH & BANK STATEMENT + AUTOMATED BRS (30 Entries)
    # =========================================================================
    ws = wb['Cash_Bank']
    setup_sheet(ws, P, tab_color='0F766E', show_grid=True, fit_height=1)
    add_banner(ws, P, 18,
               "INTERIOR TOMORROW — CASH FLOW, BANK STATEMENT & AUTOMATED BRS",
               "HDFC Current A/c, ICICI Project A/c & Studio Petty Cash • Live Book vs Bank Statement Reconciliation • Monthly Cash Flow Chart below • SAMPLE DATA",
               back_to_dash=True)

    # Automated BRS Summary Box (Rows 4..8)
    add_section_header(ws, 4, 1, 18, "  AUTOMATED BANK RECONCILIATION STATEMENT (BRS) — LIVE SUMMARY BY ACCOUNT", P, '0F766E')
    brs_hdrs = [(1, 3, 'Account'), (4, 5, 'Opening Bal'), (6, 7, 'Total Inflows'), (8, 9, 'Total Outflows'),
                (10, 11, 'Book Closing'), (12, 13, 'Unreconciled Net'), (14, 15, 'Bank Stmt Bal'), (16, 16, 'BRS Diff'), (17, 18, 'BRS Status')]
    for c1, c2, h in brs_hdrs:
        ws.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        ws.cell(row=5, column=c1, value=h)
        style_range(ws, c1, 5, c2, 5, fill=make_fill(P['primary']), font=make_font(8.5, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[5].height = 19
    accts = [('HDFC Current - 4821', 620000), ('ICICI Project - 7710', 380000), ('Studio Petty Cash', 45000)]
    for ri, (aname, op_bal) in enumerate(accts, start=6):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=3)
        ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=5)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=7)
        ws.merge_cells(start_row=ri, start_column=8, end_row=ri, end_column=9)
        ws.merge_cells(start_row=ri, start_column=10, end_row=ri, end_column=11)
        ws.merge_cells(start_row=ri, start_column=12, end_row=ri, end_column=13)
        ws.merge_cells(start_row=ri, start_column=14, end_row=ri, end_column=15)
        ws.merge_cells(start_row=ri, start_column=17, end_row=ri, end_column=18)
        ws.cell(row=ri, column=1, value=aname)
        ws.cell(row=ri, column=4, value=op_bal)
        ws.cell(row=ri, column=6, value=f'=SUMIFS($K$13:$K$42,$D$13:$D$42,A{ri})')
        ws.cell(row=ri, column=8, value=f'=SUMIFS($L$13:$L$42,$D$13:$D$42,A{ri})')
        ws.cell(row=ri, column=10, value=f'=D{ri}+F{ri}-H{ri}')
        # Unreconciled = Uncleared outflows (add back) - Uncleared inflows (deduct)
        ws.cell(row=ri, column=12, value=f'=SUMIFS($L$13:$L$42,$D$13:$D$42,A{ri},$P$13:$P$42,"<>Reconciled")-SUMIFS($K$13:$K$42,$D$13:$D$42,A{ri},$P$13:$P$42,"<>Reconciled")')
        ws.cell(row=ri, column=14, value=f'=D{ri}+SUMIFS($O$13:$O$42,$D$13:$D$42,A{ri},$E$13:$E$42,"Receipt")-SUMIFS($O$13:$O$42,$D$13:$D$42,A{ri},$E$13:$E$42,"Payment")-SUMIFS($O$13:$O$42,$D$13:$D$42,A{ri},$E$13:$E$42,"Contra Out")+SUMIFS($O$13:$O$42,$D$13:$D$42,A{ri},$E$13:$E$42,"Contra In")')
        ws.cell(row=ri, column=16, value=f'=ROUND(J{ri}+L{ri}-N{ri},0)')
        ws.cell(row=ri, column=17, value=f'=IF(P{ri}=0,IF(L{ri}=0,"Reconciled","Pending Clearance"),"Variance")')
        bg = make_fill('FFFFFF' if ri % 2 == 0 else P['stripe'])
        style_range(ws, 1, ri, 18, ri, fill=bg, font=make_font(8.5, color=P['text']), border=make_border(all_color=P['border']))
        ws.cell(row=ri, column=1).font = make_font(8.5, bold=True, color=P['primary'])
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal='left', vertical='center', indent=1)
        for col_n in (4, 6, 8, 10, 12, 14, 16):
            cc = ws.cell(row=ri, column=col_n)
            cc.number_format = FMT_INR_CUR
            cc.alignment = Alignment(horizontal='right', vertical='center')
            if col_n == 10:
                cc.font = make_font(8.5, bold=True, color=P['primary'])
        ws.cell(row=ri, column=17).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=17).font = make_font(8.5, bold=True)
        ws.row_dimensions[ri].height = 19

    # BRS Total row 9
    ws.merge_cells('A9:C9'); ws.merge_cells('D9:E9'); ws.merge_cells('F9:G9'); ws.merge_cells('H9:I9')
    ws.merge_cells('J9:K9'); ws.merge_cells('L9:M9'); ws.merge_cells('N9:O9'); ws.merge_cells('Q9:R9')
    ws.cell(row=9, column=1, value='CONSOLIDATED CASH + BANK')
    for col_n in (4, 6, 8, 10, 12, 14, 16):
        cl = get_column_letter(col_n)
        ws.cell(row=9, column=col_n, value=f'=SUM({cl}6:{cl}8)').number_format = FMT_INR_CUR
    ws.cell(row=9, column=17, value='=IF(P9=0,"Reconciled","Check Diff")')
    style_range(ws, 1, 9, 18, 9, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                alignment=Alignment(horizontal='right', vertical='center'),
                border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=9, column=1).alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.cell(row=9, column=17).alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[9].height = 20
    add_status_cf(ws, 'Q6:R9', green_words=('Reconciled',), amber_words=('Pending Clearance',), red_words=('Variance', 'Check Diff'))

    # Search bar row 10
    add_inline_search_bar(ws, 10, 3, 18, 13, 42, ['A', 'D', 'E', 'F', 'G', 'H', 'I', 'P'], 'A', 'K', P)
    add_section_header(ws, 11, 1, 18, "  DAILY CASH FLOW & BANK STATEMENT LEDGER  (Sort by Date Asc for chronological running balance)", P)

    cb_hdrs = [
        'Txn ID', 'Date', 'Month', 'Account', 'Txn Type', 'Category', 'Project ID',
        'Party / Description', 'UTR / Cheque / Ref', 'Mode', 'Inflow (₹)', 'Outflow (₹)',
        'Running Bal (₹)', 'Bank Stmt Date', 'Cleared Amt (₹)', 'BRS Status', 'Tally Vch Type', 'Remarks'
    ]
    cb_widths = [9.5, 11, 8, 20, 10.5, 15, 9, 25, 14, 10, 12, 12, 13, 11.5, 12, 14.5, 12, 18]
    add_excel_table(ws, 'tbl_IT_CashBank', 'A12:R42', 12, cb_hdrs, P, col_widths=cb_widths)

    # 30 realistic cash/bank txns summing cleanly with collections & vendor/subcon/exp outflows
    cb_rows = [
        ('TXN-001', D(2026, 4, 5),  'HDFC Current - 4821', 'Payment', 'Studio Rent', 'STUDIO', 'Vibhuti Estates - Apr Rent', 'UTR-260405A', 'NEFT/RTGS', 0, 76700, D(2026, 4, 5), 76700, 'Payment', ''),
        ('TXN-002', D(2026, 4, 14), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P01', 'Rajesh Agarwal - Concept Fee', 'IMPS-40148', 'IMPS', 413000, 0, D(2026, 4, 14), 413000, 'Receipt', 'IT/26-27/001'),
        ('TXN-003', D(2026, 4, 22), 'ICICI Project - 7710','Payment', 'Material Purchase', 'IT-P01', 'Avadh Timbers & Ply', 'NEFT-40229', 'NEFT/RTGS', 0, 285560, D(2026, 4, 22), 285560, 'Payment', 'ATP/042'),
        ('TXN-004', D(2026, 4, 28), 'HDFC Current - 4821', 'Payment', 'Payroll', 'STUDIO', 'April Studio Payroll', 'BATCH-0428', 'NEFT/RTGS', 0, 185000, D(2026, 4, 28), 185000, 'Payment', ''),
        ('TXN-005', D(2026, 4, 30), 'HDFC Current - 4821', 'Payment', 'Sub-Contractor', 'IT-P01', 'Gomti Civil Buildtech RA-1', 'NEFT-40301', 'NEFT/RTGS', 0, 181400, D(2026, 4, 30), 181400, 'Payment', 'SC-001'),
        ('TXN-006', D(2026, 5, 11), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P01', 'Rajesh Agarwal - 3D Design', 'RTGS-50112', 'NEFT/RTGS', 531000, 0, D(2026, 5, 11), 531000, 'Receipt', 'IT/26-27/002'),
        ('TXN-007', D(2026, 5, 15), 'HDFC Current - 4821', 'Payment', 'Material Purchase', 'IT-P01', 'Royal Laminates + LumeCraft', 'NEFT-50154', 'NEFT/RTGS', 0, 388810, D(2026, 5, 15), 388810, 'Payment', 'RLH/118+LCS/209'),
        ('TXN-008', D(2026, 5, 22), 'ICICI Project - 7710','Receipt', 'Client Billing', 'IT-P02', 'Kesar Hospitality LLP - Concept', 'RTGS-50223', 'NEFT/RTGS', 472000, 0, D(2026, 5, 22), 472000, 'Receipt', 'IT/26-27/003'),
        ('TXN-009', D(2026, 5, 25), 'ICICI Project - 7710','Payment', 'Material Purchase', 'IT-P02', 'Kishangarh Marble Depot', 'RTGS-50256', 'NEFT/RTGS', 0, 329220, D(2026, 5, 25), 329220, 'Payment', 'KMD/088'),
        ('TXN-010', D(2026, 5, 29), 'HDFC Current - 4821', 'Payment', 'Payroll & Rent', 'STUDIO', 'May Payroll + Rent + Ceiling', 'BATCH-0529', 'NEFT/RTGS', 0, 374350, D(2026, 5, 29), 374350, 'Payment', 'Incl SC-002'),
        ('TXN-011', D(2026, 6, 16), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P01', 'Rajesh Agarwal - RA-1 Exec', 'RTGS-60161', 'NEFT/RTGS', 1003000, 0, D(2026, 6, 16), 1003000, 'Receipt', 'IT/26-27/004'),
        ('TXN-012', D(2026, 6, 20), 'HDFC Current - 4821', 'Contra Out', 'Cash Withdrawal', 'STUDIO', 'Imprest to Studio Petty Cash', 'CHQ-00142', 'Cheque', 0, 60000, D(2026, 6, 20), 60000, 'Contra', 'Contra to Cash'),
        ('TXN-013', D(2026, 6, 20), 'Studio Petty Cash',   'Contra In',  'Cash Withdrawal', 'STUDIO', 'Imprest from HDFC - 4821', 'CHQ-00142', 'Cash', 60000, 0, D(2026, 6, 20), 60000, 'Contra', 'Contra from HDFC'),
        ('TXN-014', D(2026, 6, 23), 'ICICI Project - 7710','Receipt', 'Client Billing', 'IT-P03', 'Dr. Vivek Malhotra - Concept', 'RTGS-60235', 'NEFT/RTGS', 377600, 0, D(2026, 6, 23), 377600, 'Receipt', 'IT/26-27/005'),
        ('TXN-015', D(2026, 6, 28), 'HDFC Current - 4821', 'Payment', 'Material + Sub-Con', 'IT-P01', 'Bespoke + Gypsum + Carp + Elec', 'NEFT-60288', 'NEFT/RTGS', 0, 739760, D(2026, 6, 28), 739760, 'Payment', 'Jun settlements'),
        ('TXN-016', D(2026, 7, 10), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P02', 'Kesar Hospitality - 3D Design', 'RTGS-70101', 'NEFT/RTGS', 590000, 0, D(2026, 7, 10), 590000, 'Receipt', 'IT/26-27/006'),
        ('TXN-017', D(2026, 7, 20), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P01', 'Rajesh Agarwal - RA-2 Exec', 'RTGS-70204', 'NEFT/RTGS', 826000, 0, D(2026, 7, 20), 826000, 'Receipt', 'IT/26-27/007'),
        ('TXN-018', D(2026, 7, 28), 'ICICI Project - 7710','Receipt', 'Client Billing', 'IT-P04', 'Avadh Capital - Concept', 'RTGS-70289', 'NEFT/RTGS', 708000, 0, D(2026, 7, 28), 708000, 'Receipt', 'IT/26-27/008'),
        ('TXN-019', D(2026, 7, 30), 'HDFC Current - 4821', 'Payment', 'Material + Sub-Con', 'IT-P02', 'Veneer/Paint/FF&E/Civil/Prof', 'NEFT-70305', 'NEFT/RTGS', 0, 944550, D(2026, 7, 30), 944550, 'Payment', 'Jul settlements'),
        ('TXN-020', D(2026, 8, 16), 'ICICI Project - 7710','Receipt', 'Client Billing', 'IT-P03', 'Dr. Vivek Malhotra - 3D Design', 'RTGS-80161', 'NEFT/RTGS', 495600, 0, D(2026, 8, 16), 495600, 'Receipt', 'IT/26-27/009'),
        ('TXN-021', D(2026, 8, 27), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P02', 'Kesar Hospitality - RA-1 Exec', 'RTGS-80271', 'NEFT/RTGS', 1121000, 0, D(2026, 8, 27), 1121000, 'Receipt', 'IT/26-27/010'),
        ('TXN-022', D(2026, 8, 30), 'HDFC Current - 4821', 'Payment', 'Mat/Sub/Payroll', 'IT-P02', 'Aug Ply/Light/Sub/Payroll', 'NEFT-80302', 'NEFT/RTGS', 0, 1061210, D(2026, 8, 30), 1061210, 'Payment', 'Aug settlements'),
        ('TXN-023', D(2026, 9, 12), 'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P01', 'Rajesh Agarwal - Final Bill', 'RTGS-90124', 'NEFT/RTGS', 456000, 0, D(2026, 9, 12), 456000, 'Receipt', 'IT/26-27/011'),
        ('TXN-024', D(2026, 9, 24), 'ICICI Project - 7710','Receipt', 'Client Billing', 'IT-P04', 'Avadh Capital + Ankur Mishra', 'RTGS-90248', 'NEFT/RTGS', 1048400, 0, D(2026, 9, 24), 1048400, 'Receipt', 'SLS-012+013'),
        ('TXN-025', D(2026, 9, 29), 'HDFC Current - 4821', 'Payment', 'Mat/Sub/GST/TDS', 'IT-P03', 'Marble/Bespoke/Sub/Q2 Stat.', 'NEFT-90299', 'NEFT/RTGS', 0, 917500, D(2026, 9, 29), 917500, 'Payment', 'Sep settlements'),
        ('TXN-026', D(2026, 10, 18),'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P03', 'Dr. Vivek + Aura + Kesar Part', 'RTGS-A1018', 'NEFT/RTGS', 1454000, 0, D(2026, 10, 18), 1454000, 'Receipt', 'SLS-014/015/016'),
        ('TXN-027', D(2026, 10, 29),'ICICI Project - 7710','Payment', 'Material + Sub-Con', 'IT-P03', 'Gypsum/Lam/Paint/Elec/CAD', 'NEFT-A1029', 'NEFT/RTGS', 0, 436888, D(2026, 10, 29), 436888, 'Payment', 'Oct settlements'),
        ('TXN-028', D(2026, 11, 20),'HDFC Current - 4821', 'Receipt', 'Client Billing', 'IT-P04', 'Avadh/Ankur/Aura Collections', 'RTGS-B1120', 'NEFT/RTGS', 1295600, 0, D(2026, 11, 20), 1295600, 'Receipt', 'SLS-017/018/019'),
        ('TXN-029', D(2026, 12, 10),'Studio Petty Cash',   'Payment', 'Site Petty Cash', 'IT-P06', 'Site petty cash Q2-Q3 aggregate', 'CSH-101..175', 'Cash', 0, 82500, D(2026, 12, 10), 82500, 'Payment', 'Verified vouchers'),
        ('TXN-030', D(2026, 12, 22),'ICICI Project - 7710','Payment', 'Vendor Cheque', 'IT-P04', 'Avadh Timbers - Chq Issued', 'CHQ-00984', 'Cheque', 0, 150000, '', 0, 'Payment', 'Not yet presented'),
    ]
    # Note TXN-030 is an issued unpresented cheque (Pending Clearance!) -> demonstrates BRS live!
    for i, cb in enumerate(cb_rows, start=13):
        tid, dt_, acct, ttyp, cat, pid, desc, ref, mode, infl, outf, bdt, clamt, tvt, rem = cb
        ws.cell(row=i, column=1, value=tid)
        ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=acct)
        ws.cell(row=i, column=5, value=ttyp)
        ws.cell(row=i, column=6, value=cat)
        ws.cell(row=i, column=7, value=pid)
        ws.cell(row=i, column=8, value=desc)
        ws.cell(row=i, column=9, value=ref)
        ws.cell(row=i, column=10, value=mode)
        ws.cell(row=i, column=11, value=infl)
        ws.cell(row=i, column=12, value=outf)
        ws.cell(row=i, column=13, value=f'=SUM($D$6:$D$8)+SUM($K$13:K{i})-SUM($L$13:L{i})')
        ws.cell(row=i, column=14, value=bdt)
        ws.cell(row=i, column=15, value=clamt)
        ws.cell(row=i, column=16, value=f'=IF(N{i}="","Pending Clearance",IF(ROUND(O{i}-(K{i}+L{i}),0)=0,"Reconciled","Variance"))')
        ws.cell(row=i, column=17, value=tvt)
        ws.cell(row=i, column=18, value=rem)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 19):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 13, 16)), color=P['text'])
            if ci in (2, 14):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (11, 12, 13, 15):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 5, 7, 10, 16, 17):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18

    add_status_cf(ws, 'P13:P42', green_words=('Reconciled',), amber_words=('Pending Clearance',), red_words=('Variance',))
    add_dropdown(ws, 'D13:D42', '=Settings_Lists!$J$6:$J$8')
    add_dropdown(ws, 'J13:J42', '=Settings_Lists!$K$6:$K$11')
    ws.freeze_panes = 'E13'

    # Monthly Cash Flow Summary + Chart (Row 44..54)
    add_section_header(ws, 44, 1, 5, "  MONTHLY CASH FLOW SUMMARY (Live SUMIFS)", P)
    for ci, h in enumerate(['Month', 'Inflows (₹)', 'Outflows (₹)', 'Net Flow (₹)', 'Cumul. Balance'], 1):
        c = ws.cell(row=45, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for idx, m in enumerate(MONTHS, start=46):
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS($K$13:$K$42,$C$13:$C$42,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS($L$13:$L$42,$C$13:$C$42,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=B{idx}-C{idx}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=(f'=SUM($D$6:$D$8)+D{idx}' if idx == 46 else f'=E{idx-1}+D{idx}')).number_format = FMT_INR_NUM
        style_range(ws, 1, idx, 5, idx, fill=make_fill('FFFFFF' if idx % 2 == 0 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[idx].height = 17.5

    ch_cb = style_bar_chart("Monthly Cash Inflow vs Outflow (₹)", ws, 2, 3, 45, 54, 1, P,
                            width=19, height=8.5, colors=['0F766E', 'DC2626'])
    ws.add_chart(ch_cb, 'G44')

    # =========================================================================
    # 10. GST & TDS COMPLIANCE HUB (GSTR-1, 3B, 2B Recon, HSN, TDS 194C/J & 26Q)
    # =========================================================================
    ws = wb['GST_TDS_Compliance']
    setup_sheet(ws, P, tab_color='1E3A8A', show_grid=True, fit_height=1)
    add_banner(ws, P, 13,
               "INTERIOR TOMORROW — GST (GSTR-1 / 3B / 2B ITC / HSN) & TDS (194C / 194J / 26Q) HUB",
               "Auto-reconciled statutory schedules linked live to Sales, Purchases, Expenses & Sub-Contractors • FY 2026-27 • SAMPLE DATA",
               back_to_dash=True)

    # Table 1: Monthly GSTR-1 / 3B Liability & ITC Offset
    add_section_header(ws, 4, 1, 13, "  1. MONTHLY GSTR-1 OUTPUT TAX, GSTR-2B ITC & GSTR-3B NET LIABILITY CALCULATOR (₹)", P)
    g_hdrs = ['Month', 'Sales Taxable', 'Output CGST', 'Output SGST', 'Output IGST', 'Total Output GST',
              'Pur. ITC (2B Matched)', 'Expense ITC', 'Total Elig. ITC', 'Net GST Payable', 'GSTR-1 Due', 'GSTR-3B Due', 'Status']
    g_widths = [15.5, 13, 11.5, 11.5, 11.5, 13, 14, 11.5, 12.5, 13, 11, 11, 12]
    for ci, (h, w) in enumerate(zip(g_hdrs, g_widths), 1):
        c = ws.cell(row=5, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.2, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = make_border(all_color='475569')
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[5].height = 26

    due_dates = [
        (D(2026, 5, 11), D(2026, 5, 20), 'Filed'),
        (D(2026, 6, 11), D(2026, 6, 20), 'Filed'),
        (D(2026, 7, 11), D(2026, 7, 20), 'Filed'),
        (D(2026, 8, 11), D(2026, 8, 20), 'Filed'),
        (D(2026, 9, 11), D(2026, 9, 20), 'Filed'),
        (D(2026, 10, 11), D(2026, 10, 20), 'Filed'),
        (D(2026, 11, 11), D(2026, 11, 20), 'Filed'),
        (D(2026, 12, 11), D(2026, 12, 20), 'Filed'),
        (D(2027, 1, 11), D(2027, 1, 20), 'Upcoming'),
    ]
    for idx, m in enumerate(MONTHS, start=6):
        d1, d3, sts = due_dates[idx - 6]
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS(Sales_RA_Bills!$L$11:$L$32,Sales_RA_Bills!$C$11:$C$32,A{idx})')
        ws.cell(row=idx, column=3, value=f'=SUMIFS(Sales_RA_Bills!$N$11:$N$32,Sales_RA_Bills!$C$11:$C$32,A{idx})')
        ws.cell(row=idx, column=4, value=f'=SUMIFS(Sales_RA_Bills!$O$11:$O$32,Sales_RA_Bills!$C$11:$C$32,A{idx})')
        ws.cell(row=idx, column=5, value=f'=SUMIFS(Sales_RA_Bills!$P$11:$P$32,Sales_RA_Bills!$C$11:$C$32,A{idx})')
        ws.cell(row=idx, column=6, value=f'=SUM(C{idx}:E{idx})')
        ws.cell(row=idx, column=7, value=f'=SUMIFS(Purchases!$R$11:$R$34,Purchases!$C$11:$C$34,A{idx},Purchases!$X$11:$X$34,"Matched")')
        ws.cell(row=idx, column=8, value=f'=SUMIFS(Expense_PettyCash!$I$11:$I$34,Expense_PettyCash!$C$11:$C$34,A{idx},Expense_PettyCash!$M$11:$M$34,"Yes")')
        ws.cell(row=idx, column=9, value=f'=G{idx}+H{idx}')
        ws.cell(row=idx, column=10, value=f'=MAX(0,F{idx}-I{idx})')
        ws.cell(row=idx, column=11, value=d1)
        ws.cell(row=idx, column=12, value=d3)
        ws.cell(row=idx, column=13, value=sts)
        bg = make_fill('FFFFFF' if idx % 2 == 0 else P['stripe'])
        for ci in range(1, 14):
            c = ws.cell(row=idx, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 6, 9, 10, 13)), color=P['text'])
            if ci in (11, 12):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 13):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
        ws.row_dimensions[idx].height = 18

    ws.cell(row=15, column=1, value='TOTAL')
    for ci in range(2, 11):
        cl = get_column_letter(ci)
        ws.cell(row=15, column=ci, value=f'=SUM({cl}6:{cl}14)').number_format = FMT_INR_NUM
    ws.cell(row=15, column=13, value='=COUNTIF(M6:M14,"Filed")&"/9 Filed"')
    style_range(ws, 1, 15, 13, 15, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                alignment=Alignment(horizontal='right', vertical='center'),
                border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=15, column=1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=15, column=13).alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[15].height = 20
    add_status_cf(ws, 'M6:M14', green_words=('Filed',), amber_words=('Upcoming',), red_words=('Overdue',))

    # Table 2: GSTR-2B Reconciliation Summary (Rows 17..22, Cols A..F) & HSN Summary (Rows 17..22, Cols H..M)
    ws.row_dimensions[16].height = 8
    add_section_header(ws, 17, 1, 6, "  2. GSTR-2B VS PURCHASE REGISTER ITC RECON", P, '0F766E')
    for ci, h in enumerate(['2B Match Status', 'Bills', 'Taxable (₹)', 'Total GST (₹)', 'ITC Impact', 'Action'], 1):
        c = ws.cell(row=18, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, (sts, imp, act) in enumerate([
        ('Matched', 'Eligible', 'Claim in GSTR-3B'),
        ('Mismatch', 'AT RISK', 'Follow up supplier'),
        ('Pending', 'Deferred', 'Hold till next 2B'),
    ], start=19):
        ws.cell(row=ri, column=1, value=sts)
        ws.cell(row=ri, column=2, value=f'=COUNTIF(Purchases!$X$11:$X$34,A{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=3, value=f'=SUMIFS(Purchases!$M$11:$M$34,Purchases!$X$11:$X$34,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=4, value=f'=SUMIFS(Purchases!$R$11:$R$34,Purchases!$X$11:$X$34,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=5, value=imp)
        ws.cell(row=ri, column=6, value=act)
        style_range(ws, 1, ri, 6, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5, bold=(ri == 20 and True or False), color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=2).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=5).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 18
    add_status_cf(ws, 'A19:A21', green_words=('Matched',), amber_words=('Pending',), red_words=('Mismatch',))

    add_section_header(ws, 17, 8, 13, "  3. GSTR-1 SAC / HSN SALES SUMMARY", P, P['accent'])
    for off, h in enumerate(['SAC Code', 'Invoices', 'Taxable (₹)', 'CGST (₹)', 'SGST (₹)', 'IGST (₹)'], 8):
        c = ws.cell(row=18, column=off, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, sac in enumerate(['998391', '9954'], start=19):
        ws.cell(row=ri, column=8, value=sac)
        ws.cell(row=ri, column=9, value=f'=COUNTIF(Sales_RA_Bills!$J$11:$J$32,H{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=10, value=f'=SUMIFS(Sales_RA_Bills!$L$11:$L$32,Sales_RA_Bills!$J$11:$J$32,H{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=11, value=f'=SUMIFS(Sales_RA_Bills!$N$11:$N$32,Sales_RA_Bills!$J$11:$J$32,H{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=12, value=f'=SUMIFS(Sales_RA_Bills!$O$11:$O$32,Sales_RA_Bills!$J$11:$J$32,H{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=13, value=f'=SUMIFS(Sales_RA_Bills!$P$11:$P$32,Sales_RA_Bills!$J$11:$J$32,H{ri})').number_format = FMT_INR_NUM
        style_range(ws, 8, ri, 13, ri, fill=make_fill('FFFFFF'), font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=8).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=9).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=21, column=8, value='TOTAL')
    ws.cell(row=21, column=9, value='=SUM(I19:I20)').number_format = FMT_INT
    for off in range(10, 14):
        cl = get_column_letter(off)
        ws.cell(row=21, column=off, value=f'=SUM({cl}19:{cl}20)').number_format = FMT_INR_NUM
    style_range(ws, 8, 21, 13, 21, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=21, column=8).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=21, column=9).alignment = Alignment(horizontal='center', vertical='center')

    # Table 4: TDS Summary by Section (Rows 24..30, Cols A..F) & Quarterly Form 26Q (Rows 24..28, Cols H..M)
    ws.row_dimensions[22].height = 8
    add_section_header(ws, 23, 1, 6, "  4. TDS DEDUCTION SUMMARY BY SECTION (Live Sub-Contractors)", P)
    for ci, h in enumerate(['TDS Sec', 'Bills', 'Gross Amt (₹)', 'TDS Deducted', 'IT Act 2025', 'Std Rate'], 1):
        c = ws.cell(row=24, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, (sec, ref, rtxt) in enumerate([
        ('194C-Ind', 'Sec 393', '1% (20% no PAN)'),
        ('194C-Co',  'Sec 393', '2%'),
        ('194J-Tech','Sec 393', '2%'),
        ('194J-Prof','Sec 393', '10%'),
    ], start=25):
        ws.cell(row=ri, column=1, value=sec)
        ws.cell(row=ri, column=2, value=f'=COUNTIF(SubContractors!$M$11:$M$26,A{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=3, value=f'=SUMIFS(SubContractors!$H$11:$H$26,SubContractors!$M$11:$M$26,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=4, value=f'=SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$M$11:$M$26,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=5, value=ref)
        ws.cell(row=ri, column=6, value=rtxt)
        style_range(ws, 1, ri, 6, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        for cc_i in (1, 2, 5, 6):
            ws.cell(row=ri, column=cc_i).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 18
    ws.cell(row=29, column=1, value='TOTAL')
    ws.cell(row=29, column=2, value='=SUM(B25:B28)').number_format = FMT_INT
    ws.cell(row=29, column=3, value='=SUM(C25:C28)').number_format = FMT_INR_NUM
    ws.cell(row=29, column=4, value='=SUM(D25:D28)').number_format = FMT_INR_NUM
    style_range(ws, 1, 29, 6, 29, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=29, column=1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=29, column=2).alignment = Alignment(horizontal='center', vertical='center')

    add_section_header(ws, 23, 8, 13, "  5. QUARTERLY FORM 26Q (e-TDS RETURN) & CHALLAN TRACKER", P, P['accent'])
    for off, h in enumerate(['Quarter', 'Period', 'TDS Amount (₹)', 'Challan Paid', '26Q Due Date', 'Status'], 8):
        c = ws.cell(row=24, column=off, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    q_specs = [
        ('Q1 FY26-27', 'Apr-Jun 26', '=SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$B$11:$B$26,">="&DATE(2026,4,1),SubContractors!$B$11:$B$26,"<="&DATE(2026,6,30))', D(2026, 7, 31), 'Filed'),
        ('Q2 FY26-27', 'Jul-Sep 26', '=SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$B$11:$B$26,">="&DATE(2026,7,1),SubContractors!$B$11:$B$26,"<="&DATE(2026,9,30))', D(2026, 10, 31), 'Filed'),
        ('Q3 FY26-27', 'Oct-Dec 26', '=SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$B$11:$B$26,">="&DATE(2026,10,1),SubContractors!$B$11:$B$26,"<="&DATE(2026,12,31))', D(2027, 1, 31), 'Pending'),
    ]
    for ri, (q, per, frm, due, sts) in enumerate(q_specs, start=25):
        ws.cell(row=ri, column=8, value=q)
        ws.cell(row=ri, column=9, value=per)
        ws.cell(row=ri, column=10, value=frm).number_format = FMT_INR_NUM
        ws.cell(row=ri, column=11, value=f'=IF(M{ri}="Filed",J{ri},SUMIFS(SubContractors!$P$11:$P$26,SubContractors!$V$11:$V$26,"CHL*",SubContractors!$B$11:$B$26,">="&DATE(2026,10,1),SubContractors!$B$11:$B$26,"<="&DATE(2026,12,31)))').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=12, value=due).number_format = FMT_DATE
        ws.cell(row=ri, column=13, value=sts)
        style_range(ws, 8, ri, 13, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        for cc_i in (8, 9, 12, 13):
            ws.cell(row=ri, column=cc_i).alignment = Alignment(horizontal='center', vertical='center')
    add_status_cf(ws, 'M25:M27', green_words=('Filed',), amber_words=('Pending',))

    # Chart: Output GST (F), Total ITC (I), Net Payable (J) via helper mini-table at row 31!
    for ci, h in enumerate(['Month', 'Output GST', 'Eligible ITC', 'Net Cash Payable'], 1):
        ws.cell(row=31, column=ci, value=h)
        ws.cell(row=31, column=ci).font = make_font(8, bold=True, color='FFFFFF')
        ws.cell(row=31, column=ci).fill = make_fill(P['primary'])
    for ri in range(9):
        rr = 32 + ri; sr = 6 + ri
        ws.cell(row=rr, column=1, value=f'=A{sr}')
        ws.cell(row=rr, column=2, value=f'=F{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=3, value=f'=I{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=4, value=f'=J{sr}').number_format = FMT_INR_NUM
        style_range(ws, 1, rr, 4, rr, font=make_font(8), border=make_border(all_color='E2E8F0'))
    ch_gst2 = style_bar_chart("Monthly Output GST vs Eligible ITC vs Net Payable (₹)", ws, 2, 4, 31, 40, 1, P,
                              width=21, height=8.5, colors=['1F2937', '0F766E', 'DC2626'])
    ws.add_chart(ch_gst2, 'F31')
    ws.freeze_panes = 'B6'

    # =========================================================================
    # 11. DASHBOARD (Executive Summary Command Center + 5 Charts + Hyperlinks)
    # =========================================================================
    ws = wb['Dashboard']
    setup_sheet(ws, P, tab_color='B45309', show_grid=False, landscape=True, fit_height=0)
    add_banner(ws, P, 16,
               "INTERIOR TOMORROW — EXECUTIVE ACCOUNTING & PROJECT COMMAND CENTER",
               "Architecture & Interior Design Studio • Lucknow, U.P. • FY 2026-27 (Apr–Dec 2026) | Prepared for Shivam Singh (Tally Prime / Busy MIS) • SAMPLE DATA",
               as_of_formula='="As of: "&TEXT(Settings_Lists!$C$6,"dd-mmm-yyyy")', back_to_dash=False)

    # Row widths for clean 16-col grid
    d_widths = [11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5, 11.5]
    for ci, w in enumerate(d_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # 8 KPI Cards (2 rows of 4 cards, each spanning 4 cols!)
    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 25
    ws.row_dimensions[6].height = 16
    add_kpi_card(ws, 4, 1, 4, "Total Contract Value (Active BOQ)", "=SUM(BOQ_Projects!I11:I16)", P, FMT_INR_CUR,
                 sub_formula='=COUNTA(BOQ_Projects!A11:A16)&" Active Projects | Res & Comm"', accent_color='1F2937')
    add_kpi_card(ws, 4, 5, 8, "Billed Revenue (Ex-GST)", "=SUM(Sales_RA_Bills!L11:L32)", P, FMT_INR_CUR,
                 sub_formula='="Gross incl. GST: ₹"&TEXT(SUM(Sales_RA_Bills!R11:R32),"#,##0")', accent_color='0F766E')
    add_kpi_card(ws, 4, 9, 12, "Collections Received", "=SUM(Sales_RA_Bills!U11:U32)", P, FMT_INR_CUR,
                 sub_formula='="Collection Ratio: "&TEXT(IFERROR(SUM(Sales_RA_Bills!U11:U32)/SUM(Sales_RA_Bills!T11:T32),0),"0.0%")', accent_color='166534')
    add_kpi_card(ws, 4, 13, 16, "Receivables Pending / Overdue", "=SUM(Sales_RA_Bills!V11:V32)", P, FMT_INR_CUR,
                 sub_formula='=COUNTIF(Sales_RA_Bills!Z11:Z32,"Overdue")&" Overdue Invoices (₹"&TEXT(SUMIFS(Sales_RA_Bills!V11:V32,Sales_RA_Bills!Z11:Z32,"Overdue"),"#,##0")&")"', accent_color='DC2626')

    ws.row_dimensions[7].height = 8
    ws.row_dimensions[8].height = 15
    ws.row_dimensions[9].height = 25
    ws.row_dimensions[10].height = 16
    add_kpi_card(ws, 8, 1, 4, "Total Project Cost (Mat+Sub+Exp)", "=SUM(BOQ_Projects!Q11:Q16)", P, FMT_INR_CUR,
                 sub_formula='="vs BOQ Budget: "&TEXT(IFERROR(SUM(BOQ_Projects!Q11:Q16)/SUM(BOQ_Projects!M11:M16),0),"0.0%")&" Used"', accent_color='B45309')
    add_kpi_card(ws, 8, 5, 8, "Net Project Gross Margin", "=SUM(BOQ_Projects!W11:W16)", P, FMT_INR_CUR,
                 sub_formula='="Margin %: "&TEXT(IFERROR(SUM(BOQ_Projects!W11:W16)/SUM(BOQ_Projects!U11:U16),0),"0.0%")', accent_color='166534')
    add_kpi_card(ws, 8, 9, 12, "Closing Cash + Bank Balance", "=Cash_Bank!J9", P, FMT_INR_CUR,
                 sub_formula='="Bank Stmt: ₹"&TEXT(Cash_Bank!N9,"#,##0")&" | "&Cash_Bank!Q9', accent_color='0284C7')
    add_kpi_card(ws, 8, 13, 16, "Statutory Dues (GST + TDS Pending)", "=GST_TDS_Compliance!J15+MAX(0,GST_TDS_Compliance!J27-GST_TDS_Compliance!K27)", P, FMT_INR_CUR,
                 sub_formula='="Net GST: ₹"&TEXT(GST_TDS_Compliance!J15,"#,##0")&" | Q3 TDS Due"', accent_color='7C3AED')

    ws.row_dimensions[11].height = 9

    # Quick Navigation Bar (Row 12..13)
    add_section_header(ws, 12, 1, 16, "  QUICK NAVIGATION — CLICK ANY MODULE TO JUMP DIRECTLY", P)
    nav_links = [
        (1, 2, '🔍 Search & Filter', 'Search_Filter', '2563EB'),
        (3, 4, 'Cash & Bank + BRS', 'Cash_Bank', '0F766E'),
        (5, 6, 'Sales & RA Bills', 'Sales_RA_Bills', '059669'),
        (7, 8, 'Purchases & 3-Way', 'Purchases', '4338CA'),
        (9, 10, 'Inventory Stock', 'Inventory', '0284C7'),
        (11, 12, 'Expenses & Cash', 'Expense_PettyCash', 'D97706'),
        (13, 14, 'Sub-Con & Vendors', 'SubContractors', 'BE123C'),
        (15, 16, 'BOQ • GST/TDS', 'GST_TDS_Compliance', '1E3A8A'),
    ]
    for c1, c2, lbl, target, col_hex in nav_links:
        ws.merge_cells(start_row=13, start_column=c1, end_row=13, end_column=c2)
        cell = ws.cell(row=13, column=c1, value=lbl)
        cell.hyperlink = f"#'{target}'!A1"
        style_range(ws, c1, 13, c2, 13, fill=make_fill(col_hex),
                    font=make_font(8.5, bold=True, color='FFFFFF', underline='none'),
                    alignment=Alignment(horizontal='center', vertical='center'),
                    border=make_border(all_color='FFFFFF'))
    ws.row_dimensions[13].height = 23
    ws.row_dimensions[14].height = 8

    # Operational Alerts Panel (Left: Cols 1..7, Rows 15..22) + Receivables Aging Table (Right: Cols 9..16, Rows 15..22)
    add_section_header(ws, 15, 1, 7, "  ACTION ALERTS & EXCEPTIONS (Live Formula Triggers)", P, '991B1B')
    for ci, (c1, c2, h) in enumerate([(1, 4, 'Control Check'), (5, 5, 'Count'), (6, 7, 'Status')]):
        if c2 > c1:
            ws.merge_cells(start_row=16, start_column=c1, end_row=16, end_column=c2)
        ws.cell(row=16, column=c1, value=h)
        style_range(ws, c1, 16, c2, 16, fill=make_fill(P['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    alerts = [
        ('Overdue Client Invoices', '=COUNTIF(Sales_RA_Bills!Z11:Z32,"Overdue")'),
        ('BOQ Over-Budget / Watch Projects', '=COUNTIF(BOQ_Projects!T11:T16,"OVER BUDGET")+COUNTIF(BOQ_Projects!T11:T16,"WATCH")'),
        ('3-Way Purchase Doc Holds (PO/E-Way)', '=COUNTIF(Purchases!W11:W34,"HOLD*")'),
        ('GSTR-2B Supplier Mismatches', '=COUNTIF(Purchases!X11:X34,"Mismatch")'),
        ('Low Stock / Reorder Materials', '=COUNTIF(Inventory!M11:M26,"LOW STOCK")+COUNTIF(Inventory!M11:M26,"REORDER")'),
        ('Unreconciled Bank / Cheque Items', '=COUNTIF(Cash_Bank!P13:P42,"<>Reconciled")'),
        ('Missing PAN Vendors (20% TDS Alert)', '=COUNTIF(Vendors!H11:H24,"No")'),
    ]
    for ri, (lbl, frm) in enumerate(alerts, start=17):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=4)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=7)
        ws.cell(row=ri, column=1, value=lbl)
        ws.cell(row=ri, column=5, value=frm).number_format = FMT_INT
        ws.cell(row=ri, column=6, value=f'=IF(E{ri}=0,"OK","ACTION REQ")')
        bg = make_fill('FFFFFF' if ri % 2 == 1 else P['stripe'])
        style_range(ws, 1, ri, 7, ri, fill=bg, font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=5).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=5).font = make_font(9, bold=True, color=P['primary'])
        ws.cell(row=ri, column=6).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 18
    add_status_cf(ws, 'F17:G23', green_words=('OK',), red_words=('ACTION REQ',))

    add_section_header(ws, 15, 9, 16, "  RECEIVABLE AGING SUMMARY (Client Invoices incl. GST)", P, '0F766E')
    for c1, c2, h in [(9, 10, 'Aging Bucket'), (11, 11, 'Bills'), (12, 14, 'Balance (₹)'), (15, 16, '% Share')]:
        if c2 > c1:
            ws.merge_cells(start_row=16, start_column=c1, end_row=16, end_column=c2)
        ws.cell(row=16, column=c1, value=h)
        style_range(ws, c1, 16, c2, 16, fill=make_fill(P['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    buckets = ['Current', '1-30 Days', '31-60 Days', '61-90 Days', '90+ Days']
    for ri, bkt in enumerate(buckets, start=17):
        ws.merge_cells(start_row=ri, start_column=9, end_row=ri, end_column=10)
        ws.merge_cells(start_row=ri, start_column=12, end_row=ri, end_column=14)
        ws.merge_cells(start_row=ri, start_column=15, end_row=ri, end_column=16)
        ws.cell(row=ri, column=9, value=bkt)
        ws.cell(row=ri, column=11, value=f'=COUNTIF(Sales_RA_Bills!$Y$11:$Y$32,I{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=12, value=f'=SUMIFS(Sales_RA_Bills!$V$11:$V$32,Sales_RA_Bills!$Y$11:$Y$32,I{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=15, value=f'=IFERROR(L{ri}/SUM($L$17:$L$21),0)').number_format = FMT_PCT
        bg = make_fill('FFFFFF' if ri % 2 == 1 else P['stripe'])
        style_range(ws, 9, ri, 16, ri, fill=bg, font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=9).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=11).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=12).alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(row=ri, column=15).alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells('I22:J22'); ws.merge_cells('L22:N22'); ws.merge_cells('O22:P22')
    ws.cell(row=22, column=9, value='TOTAL PENDING')
    ws.cell(row=22, column=11, value='=SUM(K17:K21)').number_format = FMT_INT
    ws.cell(row=22, column=12, value='=SUM(L17:L21)').number_format = FMT_INR_NUM
    ws.cell(row=22, column=15, value='=SUM(O17:O21)').number_format = FMT_PCT
    style_range(ws, 9, 22, 16, 22, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=22, column=12).alignment = Alignment(horizontal='right', vertical='center')
    ws.row_dimensions[23].height = 18

    # Monthly Trend Data Table (Hidden cleanly at rows 55..65? NO — put visibly below charts for full transparency & auditability!)
    # Charts Zone: Rows 25..40 (2 charts wide across 16 cols), Rows 41..55 (2 more charts!)
    ws.row_dimensions[24].height = 8
    # Data tables placed cleanly at rows 57..68 so Dashboard stays sleek & printable on 2 crisp landscape pages!
    add_section_header(ws, 57, 1, 8, "  MONTHLY PERFORMANCE DATA TABLE (Chart Source — Live SUMIFS)", P)
    for ci, h in enumerate(['Month', 'Billed (Ex-GST)', 'Collections', 'Purchases', 'Sub-Con', 'Expenses', 'Total Outflow', 'Cash Bal'], 1):
        c = ws.cell(row=58, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(7.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for idx, m in enumerate(MONTHS, start=59):
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS(Sales_RA_Bills!$L$11:$L$32,Sales_RA_Bills!$C$11:$C$32,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS(Cash_Bank!$K$13:$K$42,Cash_Bank!$C$13:$C$42,A{idx},Cash_Bank!$E$13:$E$42,"Receipt")').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=SUMIFS(Purchases!$M$11:$M$34,Purchases!$C$11:$C$34,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=f'=SUMIFS(SubContractors!$H$11:$H$26,SubContractors!$C$11:$C$26,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=6, value=f'=SUMIFS(Expense_PettyCash!$H$11:$H$34,Expense_PettyCash!$C$11:$C$34,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=7, value=f'=D{idx}+E{idx}+F{idx}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=8, value=f'=Cash_Bank!E{idx-13}').number_format = FMT_INR_NUM
        style_range(ws, 1, idx, 8, idx, fill=make_fill('FFFFFF' if idx % 2 == 1 else P['stripe']),
                    font=make_font(8, color=P['text']), border=make_border(all_color='E2E8F0'))

    # Project chart source (Rows 57..64, Cols 10..13) & Cost Mix (Rows 57..61, Cols 14..16)
    add_section_header(ws, 57, 10, 13, "  PROJECT BOQ VS ACTUAL", P)
    for off, h in enumerate(['Project', 'BOQ Budget', 'Actual Cost', 'Billed'], 10):
        c = ws.cell(row=58, column=off, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(7.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri in range(6):
        rr = 59 + ri; sr = 11 + ri
        ws.cell(row=rr, column=10, value=f'=BOQ_Projects!A{sr}')
        ws.cell(row=rr, column=11, value=f'=BOQ_Projects!M{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=12, value=f'=BOQ_Projects!Q{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=13, value=f'=BOQ_Projects!U{sr}').number_format = FMT_INR_NUM
        style_range(ws, 10, rr, 13, rr, font=make_font(8), border=make_border(all_color='E2E8F0'))

    add_section_header(ws, 57, 14, 16, "  COST MIX (Ex-GST)", P)
    ws.cell(row=58, column=14, value='Head'); ws.cell(row=58, column=15, value='Amount (₹)'); ws.cell(row=58, column=16, value='%')
    style_range(ws, 14, 58, 16, 58, fill=make_fill(P['primary']), font=make_font(7.5, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='center', vertical='center'))
    for ri, (hd, fm) in enumerate([('Materials', '=SUM(Purchases!M11:M34)'), ('Sub-Contractors', '=SUM(SubContractors!H11:H26)'), ('Studio/Site Exp', '=SUM(Expense_PettyCash!H11:H34)')], start=59):
        ws.cell(row=ri, column=14, value=hd)
        ws.cell(row=ri, column=15, value=fm).number_format = FMT_INR_NUM
        ws.cell(row=ri, column=16, value=f'=IFERROR(O{ri}/SUM($O$59:$O$61),0)').number_format = FMT_PCT
        style_range(ws, 14, ri, 16, ri, font=make_font(8), border=make_border(all_color='E2E8F0'))

    # Place 5 gorgeous charts across Rows 25..55 — exact edge-to-edge alignment across 16 cols!
    ch1 = style_bar_chart("Monthly Billed Revenue vs Collections vs Cost (₹)", ws, 2, 3, 58, 67, 1, P,
                          width=17.4, height=6.4, legend_pos='b', colors=['1F2937', '0F766E'])
    from openpyxl.chart import Reference
    s_cost = Reference(ws, min_col=7, min_row=58, max_row=67)
    ch1.add_data(s_cost, titles_from_data=True)
    ch1.series[2].graphicalProperties.solidFill = 'B45309'
    ch1.series[2].graphicalProperties.line.solidFill = 'B45309'
    ws.add_chart(ch1, 'A25')

    ch2 = style_bar_chart("Project BOQ Budget vs Actual Cost vs Billed (₹)", ws, 11, 13, 58, 64, 10, P,
                          width=17.4, height=6.4, legend_pos='b', colors=['1F2937', 'DC2626', '059669'])
    ws.add_chart(ch2, 'I25')

    ch3 = style_line_chart("Closing Cash & Bank Balance Trend (₹)", ws, 8, 8, 58, 67, 1, P,
                           width=11.3, height=6.2, colors=['0284C7'])
    ws.add_chart(ch3, 'A41')

    ch4 = style_doughnut_chart("Total Cost Structure (Ex-GST)", ws, 15, 58, 61, 14, P,
                               width=11.7, height=6.2, colors=['1F2937', 'B45309', '0F766E'])
    ws.add_chart(ch4, 'F41')

    ch5 = style_bar_chart("Client Receivable Aging (₹)", ws, 12, 12, 16, 21, 9, P,
                          width=10.8, height=6.2, colors=['DC2626'])
    ws.add_chart(ch5, 'L41')

    # Clean page break right before audit data table so Page 1 = Full Visual Dashboard!
    from openpyxl.worksheet.pagebreak import Break
    ws.row_breaks.append(Break(id=56))

    # =========================================================================
    # 12. UNIVERSAL SEARCH & FILTER CONSOLE (+ Hidden _Search_Engine)
    # =========================================================================
    records = []
    for r in range(11, 33):
        records.append({
            'module': 'Sales & RA Bills',
            'doc_id': f"='Sales_RA_Bills'!A{r}", 'date': f"='Sales_RA_Bills'!B{r}",
            'party': f"='Sales_RA_Bills'!E{r}", 'scope': f"='Sales_RA_Bills'!D{r}",
            'cat': f"='Sales_RA_Bills'!I{r}", 'desc': f"='Sales_RA_Bills'!K{r}",
            'base': f"='Sales_RA_Bills'!L{r}", 'gst': f"='Sales_RA_Bills'!Q{r}",
            'total': f"='Sales_RA_Bills'!R{r}", 'paid': f"='Sales_RA_Bills'!U{r}",
            'bal': f"='Sales_RA_Bills'!V{r}", 'status': f"='Sales_RA_Bills'!Z{r}",
            'ref': f"='Sales_RA_Bills'!AA{r}",
        })
    for r in range(11, 35):
        records.append({
            'module': 'Purchases',
            'doc_id': f"='Purchases'!A{r}", 'date': f"='Purchases'!B{r}",
            'party': f"='Purchases'!E{r}", 'scope': f"='Purchases'!D{r}",
            'cat': f"='Purchases'!F{r}", 'desc': f"='Purchases'!H{r}",
            'base': f"='Purchases'!M{r}", 'gst': f"='Purchases'!R{r}",
            'total': f"='Purchases'!S{r}", 'paid': f"='Purchases'!Y{r}",
            'bal': f"='Purchases'!Z{r}", 'status': f"='Purchases'!AC{r}",
            'ref': f"='Purchases'!T{r}",
        })
    for r in range(11, 27):
        records.append({
            'module': 'Sub-Contractors',
            'doc_id': f"='SubContractors'!A{r}", 'date': f"='SubContractors'!B{r}",
            'party': f"='SubContractors'!E{r}", 'scope': f"='SubContractors'!D{r}",
            'cat': f"='SubContractors'!F{r}", 'desc': f"='SubContractors'!G{r}",
            'base': f"='SubContractors'!H{r}", 'gst': f"='SubContractors'!I{r}",
            'total': f"='SubContractors'!Q{r}", 'paid': f"='SubContractors'!R{r}",
            'bal': f"='SubContractors'!S{r}", 'status': f"='SubContractors'!U{r}",
            'ref': f"='SubContractors'!V{r}",
        })
    for r in range(11, 35):
        records.append({
            'module': 'Expenses & Petty Cash',
            'doc_id': f"='Expense_PettyCash'!A{r}", 'date': f"='Expense_PettyCash'!B{r}",
            'party': f"='Expense_PettyCash'!F{r}", 'scope': f"='Expense_PettyCash'!D{r}",
            'cat': f"='Expense_PettyCash'!E{r}", 'desc': f"='Expense_PettyCash'!G{r}",
            'base': f"='Expense_PettyCash'!H{r}", 'gst': f"='Expense_PettyCash'!I{r}",
            'total': f"='Expense_PettyCash'!J{r}", 'paid': f"=IF('Expense_PettyCash'!O{r}=\"Yes\",'Expense_PettyCash'!J{r},0)",
            'bal': f"=IF('Expense_PettyCash'!O{r}=\"Yes\",0,'Expense_PettyCash'!J{r})", 'status': f"='Expense_PettyCash'!P{r}",
            'ref': f"='Expense_PettyCash'!Q{r}",
        })
    for r in range(13, 43):
        records.append({
            'module': 'Cash & Bank',
            'doc_id': f"='Cash_Bank'!A{r}", 'date': f"='Cash_Bank'!B{r}",
            'party': f"='Cash_Bank'!H{r}", 'scope': f"='Cash_Bank'!G{r}",
            'cat': f"='Cash_Bank'!F{r}", 'desc': f"='Cash_Bank'!D{r}",
            'base': f"='Cash_Bank'!K{r}+'Cash_Bank'!L{r}", 'gst': 0,
            'total': f"='Cash_Bank'!K{r}+'Cash_Bank'!L{r}", 'paid': f"='Cash_Bank'!O{r}",
            'bal': f"=MAX(0,('Cash_Bank'!K{r}+'Cash_Bank'!L{r})-'Cash_Bank'!O{r})", 'status': f"='Cash_Bank'!P{r}",
            'ref': f"='Cash_Bank'!I{r}",
        })

    build_universal_search_tab(
        wb, P, "INTERIOR TOMORROW",
        modules=('Sales & RA Bills', 'Purchases', 'Sub-Contractors', 'Expenses & Petty Cash', 'Cash & Bank'),
        statuses=('Paid', 'Partial', 'Pending', 'Overdue', 'HOLD', 'Retention Hold', 'Reconciled', 'Pending Clearance', 'Variance'),
        scope_label='Project',
        scope_values=('IT-P01', 'IT-P02', 'IT-P03', 'IT-P04', 'IT-P05', 'IT-P06', 'STUDIO'),
        records_spec=records,
        sort_options=('Date', 'Amount', 'Balance', 'Party', 'Status', 'Module'),
        max_display_rows=45
    )

    # New: Future Role & Portfolio Roadmap + Step-by-Step Build & Learning Guide
    build_future_role_sheet(wb, P, IT_FUTURE_CFG)
    build_learning_guide_sheet(wb, P, make_it_guide_cfg())
    add_dashboard_new_tab_links(wb['Dashboard'], P, start_col=9)

    wb.save(OUT_PATH)
    print(f"Saved: {OUT_PATH} ({len(wb.sheetnames)} sheets, {len(records)} search-indexed rows)")


if __name__ == '__main__':
    build()
