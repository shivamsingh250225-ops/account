"""
Builds Workbook 2: Semblance_Showroom_Accounting_Suite.xlsx
Tailored to Shivam Singh's role:
  Accountant - Sales & Showroom Operations | SEMBLANCE (Sleek Kitchen by Asian Paints & Fenesta Windows), Lucknow
FY 2026-27 (Sample data Apr-Dec 2026, As-Of Date 24-Dec-2026)
"""
import datetime as dt
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.chart import Reference

from excel_utils import (
    PALETTE_SM as P, SEMANTIC, FMT_INR_CUR, FMT_INR_NUM, FMT_PCT, FMT_PCT_0, FMT_INT, FMT_DATE,
    make_border, make_fill, make_font, style_range, setup_sheet, add_banner,
    add_section_header, add_kpi_card, add_inline_search_bar, add_excel_table,
    add_status_cf, add_dropdown, style_bar_chart, style_line_chart,
    style_doughnut_chart, build_universal_search_tab, med_side, double_side
)
from portfolio_guide_sheets import (
    add_dashboard_new_tab_links, build_future_role_sheet, build_learning_guide_sheet
)
from portfolio_content import SM_FUTURE_CFG, make_sm_guide_cfg

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'workbooks')
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, "Semblance_Showroom_Accounting_Suite.xlsx")

D = dt.date
MONTHS = ['Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26']


def build():
    wb = Workbook()
    sheet_names = [
        'Dashboard', 'Search_Filter', 'Cash_Bank', 'Orders_Dispatch', 'Sales_Billing',
        'Purchases', 'Inventory', 'Expense_PettyCash', 'Principals_Rebate', 'Architect_Comm',
        'Vendors', 'GST_TDS_Compliance', 'Future_Role_Roadmap', 'Build_Learning_Guide',
        'Settings_Lists', '_Search_Engine'
    ]
    ws_dash = wb.active
    ws_dash.title = sheet_names[0]
    for name in sheet_names[1:]:
        wb.create_sheet(title=name)

    # =========================================================================
    # 1. SETTINGS & LISTS
    # =========================================================================
    ws = wb['Settings_Lists']
    setup_sheet(ws, P, tab_color='475569', show_grid=True)
    add_banner(ws, P, 17,
               "SEMBLANCE — SETTINGS, DISCOUNT POLICY, TAX MASTER & ROLE CHECKLIST",
               "Sleek Kitchen by Asian Paints & Fenesta Windows Showroom (Lucknow) • FY 2026-27 GST/TDS Master (IT Act 2025 Sec 393) & SOP",
               back_to_dash=True)

    add_section_header(ws, 4, 1, 7, "  SHOWROOM PROFILE & COMMERCIAL CONTROLS (Edit amber cells)", P)
    profile_rows = [
        ("Showroom Name", "SEMBLANCE (Sleek Kitchen & Fenesta Windows)"),
        ("As-Of Reporting Date", D(2026, 12, 24)),
        ("Home State (GST Place of Supply)", "Uttar Pradesh (09)"),
        ("GSTIN (Sample)", "09AADCS7812M1Z3"),
        ("Financial Year", "FY 2026-27 (Apr 2026 - Mar 2027)"),
        ("Pre-Dispatch Collection Gate %", 0.90),
        ("Default Booking Advance %", 0.30),
        ("Standard Client Credit Days", 10),
        ("Accountant / Owner", "Shivam Singh | shivamsingh2609@outlook.com | github.com/shivamsingh250225-ops"),
        ("Principals Managed", "Asian Paints Ltd (Sleek) & DCM Shriram Ltd (Fenesta)"),
    ]
    for i, (k, v) in enumerate(profile_rows, start=5):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=7)
        ws.cell(row=i, column=1, value=k)
        vc = ws.cell(row=i, column=3, value=v)
        style_range(ws, 1, i, 2, i, fill=make_fill(P['tint_bg']), font=make_font(9, bold=True, color=P['primary']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color=P['border']))
        is_edit = k in ("As-Of Reporting Date", "Home State (GST Place of Supply)", "Pre-Dispatch Collection Gate %", "Default Booking Advance %", "Standard Client Credit Days")
        style_range(ws, 3, i, 7, i, fill=make_fill(SEMANTIC['input_bg'] if is_edit else 'FFFFFF'), font=make_font(9, bold=is_edit, color=P['text']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color=P['border']))
        if isinstance(v, dt.date):
            vc.number_format = FMT_DATE
        elif '%' in k:
            vc.number_format = FMT_PCT_0
        ws.row_dimensions[i].height = 19

    # TDS Master Table (Rows 16..23)
    ws.row_dimensions[15].height = 8
    add_section_header(ws, 16, 1, 7, "  TDS RATE MASTER — FY 2026-27 (Income-tax Act, 2025 Sec 393 | Legacy 194H / 194J / 194C)", P, P['accent'])
    for ci, h in enumerate(['TDS Code', 'Nature of Payment', 'Rate', 'Single Limit', 'Annual Limit', 'IT Act 2025 Ref', 'Use Case'], 1):
        c = ws.cell(row=17, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center'); c.border = make_border(all_color='475569')
    ws.row_dimensions[17].height = 21
    tds_data = [
        ('194H',     'Commission / Referral / Brokerage', 0.02, 0, 20000, 'Sec 393 (194H)', 'Architect / Designer referral'),
        ('194J-Prof','Professional Services', 0.10, 0, 50000, 'Sec 393 (194J)', 'Design / consultancy fees'),
        ('194J-Tech','Technical Services', 0.02, 0, 50000, 'Sec 393 (194J)', 'CAD / site measurement tech'),
        ('194C-Ind', 'Contractor (Ind / HUF)', 0.01, 30000, 100000, 'Sec 393 (194C)', 'Window/kitchen installers'),
        ('194C-Co',  'Contractor (Co / Firm / LLP)', 0.02, 30000, 100000, 'Sec 393 (194C)', 'Transport / install agencies'),
        ('NA',       'Not Applicable', 0.00, 0, 0, '-', 'Pure goods / exempt'),
    ]
    for ri, row in enumerate(tds_data, start=18):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = make_fill(SEMANTIC['input_bg'] if ci == 3 else ('FFFFFF' if ri % 2 == 0 else P['stripe']))
            c.font = make_font(8.5, bold=(ci in (1, 3)), color=P['text']); c.border = make_border(all_color=P['border'])
            if ci == 3:
                c.number_format = FMT_PCT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (4, 5):
                c.number_format = FMT_INR_CUR; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 6):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[ri].height = 18

    ws.merge_cells('A24:B24'); ws.cell(row=24, column=1, value='Missing / Invalid PAN TDS Rate:')
    ws.cell(row=24, column=3, value=0.20)
    ws.merge_cells('D24:G24'); ws.cell(row=24, column=4, value='Sec 397(2) / legacy 206AA — auto-applied on Architect_Comm when PAN = "No"')
    style_range(ws, 1, 24, 2, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(8.5, bold=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='right', vertical='center'), border=make_border(all_color=SEMANTIC['red_bd']))
    style_range(ws, 3, 24, 3, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(9, bold=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color=SEMANTIC['red_bd']), num_format=FMT_PCT)
    style_range(ws, 4, 24, 7, 24, fill=make_fill(SEMANTIC['red_bg']), font=make_font(8, italic=True, color=SEMANTIC['red_fg']), alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color=SEMANTIC['red_bd']))
    ws.row_dimensions[24].height = 19

    # HSN / SAC Master (Rows 26..35)
    ws.row_dimensions[25].height = 8
    add_section_header(ws, 26, 1, 7, "  HSN / SAC & GST RATE MASTER (Modular Kitchens & uPVC/Aluminum Windows)", P)
    for ci, h in enumerate(['HSN / SAC', 'Brand', 'Product Description', 'GST Rate', 'CGST', 'SGST', 'IGST'], 1):
        c = ws.cell(row=27, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center'); c.border = make_border(all_color='475569')
    hsn_rows = [
        ('9403', 'Sleek Kitchen', 'Modular Kitchen Cabinets, Carcass & Units', 0.18),
        ('3920', 'Sleek Kitchen', 'Acrylic, PU & Laminate Shutters', 0.18),
        ('8302', 'Hardware', 'Tandem Boxes, Hinges, Baskets & Locks', 0.18),
        ('3925', 'Fenesta Windows', 'Finished uPVC Windows, Doors & Frames', 0.18),
        ('3916', 'Fenesta Windows', 'Extruded uPVC Profiles (Raw/Lengths)', 0.18),
        ('7610', 'Fenesta Windows', 'Aluminum Window & Door Systems', 0.18),
        ('4016', 'Hardware', 'EPDM Gaskets, Rollers & Weather Strips', 0.18),
        ('9954', 'Installation', 'Kitchen / Window Installation & Fixing', 0.18),
    ]
    for ri, (code, br, desc, rate) in enumerate(hsn_rows, start=28):
        ws.cell(row=ri, column=1, value=code); ws.cell(row=ri, column=2, value=br)
        ws.cell(row=ri, column=3, value=desc); ws.cell(row=ri, column=4, value=rate)
        ws.cell(row=ri, column=5, value=f'=D{ri}/2'); ws.cell(row=ri, column=6, value=f'=D{ri}/2'); ws.cell(row=ri, column=7, value=f'=D{ri}')
        for ci in range(1, 8):
            c = ws.cell(row=ri, column=ci)
            c.fill = make_fill('FFFFFF' if ri % 2 == 0 else P['stripe'])
            c.font = make_font(8.5, bold=(ci == 1), color=P['text']); c.border = make_border(all_color=P['border'])
            if ci >= 4:
                c.number_format = FMT_PCT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 2):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[ri].height = 17.5

    # Dropdown Reference Lists (Cols I..Q)
    add_section_header(ws, 4, 9, 17, "  EDITABLE DROPDOWN LISTS (Data Validation Across Workbook)", P)
    lists_spec = {
        9:  ('Brands', ['Sleek Kitchen', 'Fenesta Windows', 'Hardware']),
        10: ('Accounts', ['Axis Showroom - 9104', 'POS/UPI Settlement', 'Showroom Petty Cash']),
        11: ('Pay Modes', ['NEFT/RTGS', 'IMPS', 'UPI', 'Card/POS', 'Cheque', 'Cash']),
        12: ('Item Cats', ['Kitchen Cabinets', 'Shutters', 'Hardware', 'uPVC Windows', 'Aluminum Doors', 'Installation']),
        13: ('Expense Cats', ['Showroom Rent', 'Staff Salaries', 'Electricity & AC', 'Display & Mockup', 'Freight & Unload', 'Site Installation', 'Architect Events', 'Marketing & Ads', 'POS & Software', 'Petty Cash']),
        14: ('Principals', ['Asian Paints - Sleek', 'DCM Shriram - Fenesta', 'Hardware Vendors']),
        15: ('Claim Types', ['Credit Note', 'Warranty Claim', 'Turnover Incentive', 'Scheme Rebate', 'Debit Note', 'Factory Payment']),
        16: ('TDS Sec', ['194H', '194J-Prof', '194J-Tech', '194C-Ind', '194C-Co', 'NA']),
        17: ('States (POS)', ['Uttar Pradesh (09)', 'Delhi (07)', 'Haryana (06)', 'Rajasthan (08)', 'Gujarat (24)', 'Maharashtra (27)', 'Madhya Pradesh (23)']),
    }
    for col_i, (hdr, items) in lists_spec.items():
        hc = ws.cell(row=5, column=col_i, value=hdr)
        hc.fill = make_fill(P['primary']); hc.font = make_font(8, bold=True, color='FFFFFF')
        hc.alignment = Alignment(horizontal='center', vertical='center'); hc.border = make_border(all_color='475569')
        for ri, item in enumerate(items, start=6):
            cc = ws.cell(row=ri, column=col_i, value=item)
            cc.fill = make_fill(SEMANTIC['input_bg']); cc.font = make_font(8, color=P['text'])
            cc.alignment = Alignment(horizontal='left', vertical='center'); cc.border = make_border(all_color=P['border'])

    # Daily / Weekly / Monthly Checklist
    ws.row_dimensions[36].height = 9
    add_section_header(ws, 37, 1, 17, "  SHIVAM SINGH — SHOWROOM DAILY / WEEKLY / MONTHLY ACCOUNTING CHECKLIST", P, P['accent'])
    for c1, c2, h in [(1, 2, 'Frequency'), (3, 5, 'Responsibility'), (6, 8, 'Sheet'), (9, 12, 'Automation / Control'), (13, 15, 'Portal / Principal Sync'), (16, 17, 'Status')]:
        ws.merge_cells(start_row=38, start_column=c1, end_row=38, end_column=c2)
        ws.cell(row=38, column=c1, value=h)
        style_range(ws, c1, 38, c2, 38, fill=make_fill(P['primary']), font=make_font(8.5, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    checklist = [
        ('Daily', 'Log customer bookings, advances & card/UPI receipts', 'Orders_Dispatch', 'Auto Pre-Dispatch 90% Gate', 'Tally Receipt Vch', 'Done'),
        ('Daily', 'Verify POS/UPI settlement batch vs showroom bank', 'Cash_Bank', 'Auto BRS Diff = ₹0 Check', 'Bank Feed / Tally', 'Active'),
        ('Daily', 'Issue E-Invoice & E-Way Bill before factory dispatch', 'Sales_Billing', 'Auto GST Split & Margin Check', 'NIC e-Inv / E-Way', 'Active'),
        ('Daily', 'Log warehouse receipts & hardware/sample issues', 'Inventory', 'Auto Reorder / Low Stock Flag', 'Tally Stock Journal', 'Active'),
        ('Weekly', 'Track pending pre-dispatch & post-install balances', 'Orders_Dispatch', 'Zero Revenue Leakage Status', 'CRM / Order Book', 'Active'),
        ('Weekly', 'Verify factory bills vs SO & GSTR-2B status', 'Purchases', 'Auto Due Date & Overdue Flag', 'Tally Purchase Vch', 'Active'),
        ('Monthly', 'Reconcile Asian Paints (Sleek) & DCM Shriram (Fenesta)', 'Principals_Rebate', 'Credit Note & Warranty Variance', 'Dealer Portal SOA', 'Active'),
        ('Monthly', 'Process Architect Referral payouts post realization', 'Architect_Comm', 'Auto 194H 2% / 20% No-PAN TDS', 'Tally Journal', 'Pending'),
        ('Monthly', 'File GSTR-1 (11th), 2B ITC Recon & GSTR-3B (20th)', 'GST_TDS_Compliance', 'HSN 9403/3925/8302 Auto Sum', 'GST Portal', 'Pending'),
        ('Quarterly', 'Prepare Form 26Q e-TDS (194H/194C/194J) & Challans', 'GST_TDS_Compliance', 'Challan & PAN Completeness', 'TRACES / RPU', 'Pending'),
    ]
    for idx, (freq, task, sh, auto, sync, sts) in enumerate(checklist, start=39):
        bg = make_fill('FFFFFF' if idx % 2 == 1 else P['stripe'])
        for c1, c2, v, al, bf in [(1, 2, freq, 'center', True), (3, 5, task, 'left', False), (6, 8, sh, 'center', True),
                                   (9, 12, auto, 'left', False), (13, 15, sync, 'center', False), (16, 17, sts, 'center', True)]:
            ws.merge_cells(start_row=idx, start_column=c1, end_row=idx, end_column=c2)
            ws.cell(row=idx, column=c1, value=v)
            style_range(ws, c1, idx, c2, idx, fill=bg, font=make_font(8.5, bold=bf, color=P['text']),
                        alignment=Alignment(horizontal=al, vertical='center', indent=(1 if al == 'left' else 0)),
                        border=make_border(all_color=P['border']))
        ws.row_dimensions[idx].height = 18
    add_status_cf(ws, 'P39:Q48', green_words=('Done',), amber_words=('Pending',), blue_words=('Active',))
    add_dropdown(ws, 'P39:P48', '"Done,Active,Pending"')

    for ci, w in enumerate([13, 13, 28, 12, 13, 14, 24, 3, 15, 22, 13, 16, 18, 22, 18, 12, 20], 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # 2. ORDERS & DISPATCH GATE (18 Customer Orders — Zero Revenue Leakage!)
    # =========================================================================
    ws = wb['Orders_Dispatch']
    setup_sheet(ws, P, tab_color='0E7490', show_grid=True)
    add_banner(ws, P, 22,
               "SEMBLANCE — CUSTOMER ORDER BOOKING, PRE-DISPATCH GATE & INSTALLATION RECONCILIATION",
               "Sleek Modular Kitchens & Fenesta uPVC/Aluminum Windows • Auto 90% Pre-Dispatch Gate prevents unpaid factory dispatch (zero revenue leakage!) • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Orders Booked", "=SUBTOTAL(103,A11:A28)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Net Order Value (Ex-GST)", "=SUBTOTAL(109,K11:K28)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "Grand Total (incl GST)", "=SUBTOTAL(109,M11:M28)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 10, 12, "Total Collected (Adv+Bal)", "=SUBTOTAL(109,N11:N28)+SUBTOTAL(109,P11:P28)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 13, 15, "Final Balance Pending", "=SUBTOTAL(109,U11:U28)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 16, 18, "Orders on Dispatch Hold", '=COUNTIF(Q11:Q28,"HOLD*")', P, FMT_INT, accent_color='DC2626')
    add_kpi_card(ws, 4, 19, 22, "Closed & Reconciled", '=COUNTIF(V11:V28,"CLOSED - RECONCILED")', P, FMT_INT, accent_color='166534')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 22, 11, 28, ['A', 'C', 'D', 'E', 'F', 'G', 'Q', 'V'], 'A', 'M', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 22, "  ORDER-TO-CASH & DISPATCH CLEARANCE TRACKER  (Use ▼ arrows to Sort / Filter)", P)

    od_hdrs = [
        'Order ID', 'Order Date', 'Customer / Builder', 'Seg', 'Brand', 'Product Specification',
        'Referring Architect', 'Quote Value (₹)', 'Trade Disc %', 'Promo Disc (₹)',
        'Net Order (Ex-GST)', 'GST 18% (₹)', 'Grand Total (₹)', 'Advance Recd (₹)',
        'Pre-Disp Req (90%)', 'Disp/Bal Recd (₹)', 'Dispatch Gate', 'Dispatch Date',
        'E-Way Bill No', 'Install Date', 'Balance Due (₹)', 'Recon Status'
    ]
    od_widths = [11, 11, 20, 6.5, 15, 24, 17, 12.5, 8.5, 11, 12.5, 11, 12.5, 12, 12, 12, 19, 11, 12, 11, 12, 19]
    add_excel_table(ws, 'tbl_SM_Orders', 'A10:V28', 10, od_hdrs, P, col_widths=od_widths)

    orders = [
        ('ORD-101', D(2026, 4, 6),  'Sanjay & Ritu Khanna', 'B2C', 'Sleek Kitchen', 'Acrylic L-Shape + Tandem', 'Ar. Meera Kapoor', 680000, 0.10, 15000, 210000, 495826, D(2026, 4, 28), 'EWB-90101', D(2026, 5, 12)),
        ('ORD-102', D(2026, 4, 18), 'Shalimar Builders LLP', 'B2B', 'Fenesta Windows', '18 uPVC Sliders & Fixed', 'Ar. Vikram Seth', 950000, 0.15, 20000, 300000, 629150, D(2026, 5, 14), 'EWB-90118', D(2026, 5, 29)),
        ('ORD-103', D(2026, 5, 4),  'Nikhil & Shreya Jain', 'B2C', 'Sleek Kitchen', 'PU Island Kitchen + Tall Unit', 'Direct Walk-in', 890000, 0.08, 25000, 280000, 657364, D(2026, 5, 28), 'EWB-90142', D(2026, 6, 15)),
        ('ORD-104', D(2026, 5, 19), 'Aakash Infra Pvt Ltd', 'B2B', 'Fenesta Windows', 'Aluminum Villa Doors (10 Nos)', 'Studio Edge Arch.', 1120000, 0.16, 25000, 350000, 730688, D(2026, 6, 12), 'EWB-90179', D(2026, 6, 27)),
        ('ORD-105', D(2026, 6, 8),  'Dr. Aparna Srivastava', 'B2C', 'Sleek Kitchen', 'Laminate U-Shape + Pantry', 'Ar. Rohan Tiwari', 540000, 0.10, 10000, 170000, 391880, D(2026, 6, 30), 'EWB-90205', D(2026, 7, 14)),
        ('ORD-106', D(2026, 6, 22), 'Amitabh & Jyoti Verma', 'B2C', 'Fenesta Windows', 'Soundproof Casement (12 Nos)', 'Ar. Meera Kapoor', 460000, 0.10, 10000, 140000, 336720, D(2026, 7, 18), 'EWB-90233', D(2026, 7, 30)),
        ('ORD-107', D(2026, 7, 7),  'Omaxe Heights Tower-B', 'B2B', 'Fenesta Windows', '24 uPVC Balcony Sliders', 'Ar. Vikram Seth', 1350000, 0.18, 30000, 420000, 850260, D(2026, 8, 2), 'EWB-90261', D(2026, 8, 19)),
        ('ORD-108', D(2026, 7, 21), 'Gaurav & Megha Tandon', 'B2C', 'Sleek Kitchen', 'Ceramic Glass Gloss + Hob', 'Direct Walk-in', 760000, 0.10, 18000, 240000, 545480, D(2026, 8, 15), 'EWB-90298', D(2026, 8, 30)),
        ('ORD-109', D(2026, 8, 5),  'Eldeco Greens Res.', 'B2B', 'Sleek Kitchen', '3 Modular Kitchen Package', 'Studio Edge Arch.', 1480000, 0.16, 40000, 480000, 939496, D(2026, 9, 4), 'EWB-90325', D(2026, 9, 22)),
        ('ORD-110', D(2026, 8, 24), 'Pradeep & Sunita Dubey', 'B2C', 'Fenesta Windows', 'uPVC Arch + French Door', 'Ar. Kabir Verma', 390000, 0.08, 8000, 130000, 283944, D(2026, 9, 17), 'EWB-90359', D(2026, 9, 29)),
        ('ORD-111', D(2026, 9, 10), 'Kunal & Priya Bhatia', 'B2C', 'Sleek Kitchen', 'Matte Lacquer Parallel Kitchen', 'Ar. Rohan Tiwari', 620000, 0.10, 12000, 200000, 444280, D(2026, 10, 5), 'EWB-90392', D(2026, 10, 20)),
        ('ORD-112', D(2026, 9, 25), 'Gomti Developers LLP', 'B2B', 'Fenesta Windows', '16 Aluminum Lift & Slide', 'Ar. Vikram Seth', 980000, 0.15, 22000, 300000, 565000, D(2026, 10, 22), 'EWB-90418', D(2026, 11, 8)),
        ('ORD-113', D(2026, 10, 11),'Rajat & Kavita Rastogi', 'B2C', 'Sleek Kitchen', 'Acrylic G-Shape + Magic Corner', 'Direct Walk-in', 710000, 0.09, 15000, 230000, 450000, D(2026, 11, 6), 'EWB-90451', D(2026, 11, 21)),
        ('ORD-114', D(2026, 10, 26),'Sushant Villas Club', 'B2B', 'Fenesta Windows', 'Curtain Wall & uPVC Lot', 'Studio Edge Arch.', 860000, 0.15, 18000, 260000, 510000, D(2026, 11, 20), 'EWB-90488', ''),
        ('ORD-115', D(2026, 11, 8), 'Harsh & Ananya Pandey', 'B2C', 'Sleek Kitchen', 'Bespoke Walnut + Glass Tall', 'Ar. Meera Kapoor', 640000, 0.10, 15000, 200000, 400000, D(2026, 12, 3), 'EWB-90512', ''),
        ('ORD-116', D(2026, 11, 22),'Vikramaditya Homes', 'B2B', 'Fenesta Windows', '14 uPVC Villa Windows', 'Ar. Kabir Verma', 580000, 0.14, 10000, 175000, 0, '', '', ''),
        ('ORD-117', D(2026, 12, 6), 'Deepak & Nidhi Shukla', 'B2C', 'Sleek Kitchen', 'L-Shape Gloss + Chimney Unit', 'Ar. Rohan Tiwari', 520000, 0.08, 10000, 160000, 150000, '', '', ''),
        ('ORD-118', D(2026, 12, 16),'Arvind & Monika Saxena', 'B2C', 'Fenesta Windows', 'Aluminum Slider Balcony Set', 'Direct Walk-in', 410000, 0.07, 5000, 125000, 0, '', '', ''),
    ]
    # Note ORD-116, ORD-117, ORD-118 intentionally below 90% pre-dispatch gate -> AUTO "HOLD - PAYMENT PENDING"!
    for i, od in enumerate(orders, start=11):
        oid, odt, cust, seg, br, spec, arch, qv, tdisc, pdisc, adv, bal_r, ddt, ewb, idt = od
        ws.cell(row=i, column=1, value=oid); ws.cell(row=i, column=2, value=odt)
        ws.cell(row=i, column=3, value=cust); ws.cell(row=i, column=4, value=seg)
        ws.cell(row=i, column=5, value=br); ws.cell(row=i, column=6, value=spec)
        ws.cell(row=i, column=7, value=arch); ws.cell(row=i, column=8, value=qv)
        ws.cell(row=i, column=9, value=tdisc); ws.cell(row=i, column=10, value=pdisc)
        ws.cell(row=i, column=11, value=f'=ROUND(H{i}*(1-I{i})-J{i},0)')
        ws.cell(row=i, column=12, value=f'=ROUND(K{i}*0.18,0)')
        ws.cell(row=i, column=13, value=f'=K{i}+L{i}')
        ws.cell(row=i, column=14, value=adv)
        ws.cell(row=i, column=15, value=f'=ROUND(M{i}*Settings_Lists!$C$10,0)')
        ws.cell(row=i, column=16, value=bal_r)
        ws.cell(row=i, column=17, value=f'=IF((N{i}+P{i})>=O{i},"CLEARED FOR DISPATCH","HOLD - PAYMENT PENDING")')
        ws.cell(row=i, column=18, value=ddt)
        ws.cell(row=i, column=19, value=ewb)
        ws.cell(row=i, column=20, value=idt)
        ws.cell(row=i, column=21, value=f'=MAX(0,M{i}-N{i}-P{i})')
        ws.cell(row=i, column=22, value=f'=IF(LEFT(Q{i},4)="HOLD","DISPATCH HOLD",IF(T{i}="","INSTALL PENDING",IF(U{i}>0,"BALANCE DUE","CLOSED - RECONCILED")))')
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 23):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 13, 17, 21, 22)), color=P['text'])
            if ci in (2, 18, 20):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci == 9:
                c.number_format = FMT_PCT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (8, 10, 11, 12, 13, 14, 15, 16, 21):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 4, 5, 17, 19, 22):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'Q11:Q28', green_words=('CLEARED FOR DISPATCH',), red_words=('HOLD - PAYMENT PENDING',))
    add_status_cf(ws, 'V11:V28', green_words=('CLOSED - RECONCILED',), amber_words=('INSTALL PENDING',), red_words=('DISPATCH HOLD', 'BALANCE DUE'))
    add_dropdown(ws, 'D11:D28', '"B2B,B2C"')
    add_dropdown(ws, 'E11:E28', '=Settings_Lists!$I$6:$I$8')
    ws.freeze_panes = 'D11'

    # =========================================================================
    # 3. SALES BILLING (20 B2B/B2C Tax Invoices — Margin vs Factory Cost!)
    # =========================================================================
    ws = wb['Sales_Billing']
    setup_sheet(ws, P, tab_color='059669', show_grid=True)
    add_banner(ws, P, 30,
               "SEMBLANCE — B2B & B2C TAX INVOICES, DISCOUNTS, MARGINS & E-INVOICE / E-WAY REGISTER",
               "Auto CGST/SGST vs IGST split • Quotation trade/promo discounts • Factory Cost vs Client Billing Gross Margin • GSTR-1 & Tally Sync • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 4, "Invoices (Filtered)", "=SUBTOTAL(103,A11:A30)", P, FMT_INT)
    add_kpi_card(ws, 4, 5, 8, "Net Taxable Sales", "=SUBTOTAL(109,O11:O30)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 9, 12, "Output GST Total", "=SUBTOTAL(109,T11:T30)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 13, 16, "Invoice Total (incl GST)", "=SUBTOTAL(109,U11:U30)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 17, 20, "Gross Margin (₹)", "=SUBTOTAL(109,W11:W30)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 21, 25, "Gross Margin %", "=IFERROR(SUBTOTAL(109,W11:W30)/SUBTOTAL(109,O11:O30),0)", P, FMT_PCT, accent_color='0E7490')
    add_kpi_card(ws, 4, 26, 30, "Receivable Pending", "=SUBTOTAL(109,Z11:Z30)", P, FMT_INR_CUR, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 30, 11, 30, ['A', 'D', 'E', 'F', 'I', 'J', 'AA', 'AB', 'AC'], 'A', 'U', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 30, "  SALES & MARGIN REGISTER — SLEEK KITCHENS, FENESTA WINDOWS & HARDWARE", P)

    sb_hdrs = [
        'Invoice No', 'Date', 'Month', 'Order ID', 'Customer / Builder', 'Seg', 'GSTIN',
        'Place of Supply', 'Brand', 'Item Category', 'HSN/SAC', 'Gross Quote (₹)',
        'Trade %', 'Promo Disc', 'Taxable (₹)', 'GST %', 'CGST (₹)', 'SGST (₹)', 'IGST (₹)',
        'Total GST', 'Invoice Total', 'Factory Cost', 'Gross Margin', 'Margin %',
        'Received (₹)', 'Balance (₹)', 'Due Date', 'Status', 'IRN / E-Way Ref', 'Tally Vch'
    ]
    sb_widths = [12.5, 11, 8, 9.5, 19.5, 6, 15.5, 15.5, 14.5, 14, 8.5, 12, 7.5, 10, 12, 6.5, 9.5, 9.5, 9.5, 10.5, 12, 11.5, 11.5, 8.5, 12, 11.5, 11, 10, 14.5, 10.5]
    add_excel_table(ws, 'tbl_SM_Sales', 'A10:AD30', 10, sb_hdrs, P, col_widths=sb_widths)

    s_rows = [
        ('SM/26-27/001', D(2026, 4, 28), 'ORD-101', 'Sanjay & Ritu Khanna', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 680000, 0.10, 15000, 0.18, 415000, 704460, D(2026, 5, 8), 'IRN-301 / EWB-90101', 'SLK-001'),
        ('SM/26-27/002', D(2026, 5, 14), 'ORD-102', 'Shalimar Builders LLP', 'B2B', '09AAACS1199K1Z1', 'Uttar Pradesh (09)', 'Fenesta Windows', 'uPVC Windows', '3925', 950000, 0.15, 20000, 0.18, 560000, 929150, D(2026, 5, 24), 'IRN-302 / EWB-90118', 'FEN-002'),
        ('SM/26-27/003', D(2026, 5, 28), 'ORD-103', 'Nikhil & Shreya Jain', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Shutters', '3920', 890000, 0.08, 25000, 0.18, 550000, 937364, D(2026, 6, 7), 'IRN-303 / EWB-90142', 'SLK-003'),
        ('SM/26-27/004', D(2026, 6, 12), 'ORD-104', 'Aakash Infra Pvt Ltd', 'B2B', '09AAACA4433L1Z2', 'Uttar Pradesh (09)', 'Fenesta Windows', 'Aluminum Doors', '7610', 1120000, 0.16, 25000, 0.18, 658000, 1080688, D(2026, 6, 22), 'IRN-304 / EWB-90179', 'FEN-004'),
        ('SM/26-27/005', D(2026, 6, 20), 'WALK-IN', 'Showroom Counter Sales', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Hardware', 'Hardware', '8302', 95000, 0.05, 0, 0.18, 59000, 106495, D(2026, 6, 20), 'B2C (<50k lot)', 'HW-005'),
        ('SM/26-27/006', D(2026, 6, 30), 'ORD-105', 'Dr. Aparna Srivastava', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 540000, 0.10, 10000, 0.18, 332000, 561880, D(2026, 7, 10), 'IRN-306 / EWB-90205', 'SLK-006'),
        ('SM/26-27/007', D(2026, 7, 18), 'ORD-106', 'Amitabh & Jyoti Verma', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Fenesta Windows', 'uPVC Windows', '3925', 460000, 0.10, 10000, 0.18, 282000, 476720, D(2026, 7, 28), 'IRN-307 / EWB-90233', 'FEN-007'),
        ('SM/26-27/008', D(2026, 8, 2),  'ORD-107', 'Omaxe Heights Tower-B', 'B2B', '09AAACO7766M1Z3', 'Uttar Pradesh (09)', 'Fenesta Windows', 'uPVC Windows', '3925', 1350000, 0.18, 30000, 0.18, 795000, 1270260, D(2026, 8, 12), 'IRN-308 / EWB-90261', 'FEN-008'),
        ('SM/26-27/009', D(2026, 8, 15), 'ORD-108', 'Gaurav & Megha Tandon', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 760000, 0.10, 18000, 0.18, 468000, 785480, D(2026, 8, 25), 'IRN-309 / EWB-90298', 'SLK-009'),
        ('SM/26-27/010', D(2026, 8, 28), 'WALK-IN', 'Architect Studio Refills', 'B2B', '09AABCS9922N1Z4', 'Uttar Pradesh (09)', 'Hardware', 'Hardware', '8302', 140000, 0.10, 0, 0.18, 88000, 148680, D(2026, 9, 7), 'IRN-310', 'HW-010'),
        ('SM/26-27/011', D(2026, 9, 4),  'ORD-109', 'Eldeco Greens Res.', 'B2B', '09AAACE2211P1Z5', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 1480000, 0.16, 40000, 0.18, 888000, 1419496, D(2026, 9, 14), 'IRN-311 / EWB-90325', 'SLK-011'),
        ('SM/26-27/012', D(2026, 9, 17), 'ORD-110', 'Pradeep & Sunita Dubey', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Fenesta Windows', 'uPVC Windows', '3925', 390000, 0.08, 8000, 0.18, 244000, 413944, D(2026, 9, 27), 'IRN-312 / EWB-90359', 'FEN-012'),
        ('SM/26-27/013', D(2026, 10, 5), 'ORD-111', 'Kunal & Priya Bhatia', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Shutters', '3920', 620000, 0.10, 12000, 0.18, 382000, 644280, D(2026, 10, 15), 'IRN-313 / EWB-90392', 'SLK-013'),
        ('SM/26-27/014', D(2026, 10, 22),'ORD-112', 'Gomti Developers LLP', 'B2B', '09AAACG8822Q1Z6', 'Uttar Pradesh (09)', 'Fenesta Windows', 'Aluminum Doors', '7610', 980000, 0.15, 22000, 0.18, 582000, 865000, D(2026, 11, 1), 'IRN-314 / EWB-90418', 'FEN-014'),
        ('SM/26-27/015', D(2026, 11, 6), 'ORD-113', 'Rajat & Kavita Rastogi', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 710000, 0.09, 15000, 0.18, 439000, 680000, D(2026, 11, 16), 'IRN-315 / EWB-90451', 'SLK-015'),
        ('SM/26-27/016', D(2026, 11, 20),'ORD-114', 'Sushant Villas Club', 'B2B', '09AAACS3344R1Z7', 'Uttar Pradesh (09)', 'Fenesta Windows', 'uPVC Windows', '3925', 860000, 0.15, 18000, 0.18, 508000, 770000, D(2026, 11, 30), 'IRN-316 / EWB-90488', 'FEN-016'),
        ('SM/26-27/017', D(2026, 11, 28),'WALK-IN', 'Retail Tandem & Baskets', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Hardware', 'Hardware', '8302', 82000, 0.05, 0, 0.18, 51000, 91922, D(2026, 11, 28), 'B2C Retail', 'HW-017'),
        ('SM/26-27/018', D(2026, 12, 3), 'ORD-115', 'Harsh & Ananya Pandey', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Kitchen Cabinets', '9403', 640000, 0.10, 15000, 0.18, 392000, 600000, D(2026, 12, 13), 'IRN-318 / EWB-90512', 'SLK-018'),
        ('SM/26-27/019', D(2026, 12, 12),'DIRECT',  'Delhi Site Supply (IGST)', 'B2B', '07AAACD5566S1Z8', 'Delhi (07)', 'Fenesta Windows', 'uPVC Windows', '3925', 420000, 0.12, 0, 0.18, 258000, 200000, D(2026, 12, 22), 'IRN-319 / EWB-90540', 'FEN-019'),
        ('SM/26-27/020', D(2026, 12, 19),'INSTALL', 'Site Installation Services', 'B2C', 'Unregistered', 'Uttar Pradesh (09)', 'Sleek Kitchen', 'Installation', '9954', 120000, 0.00, 0, 0.18, 62000, 100000, D(2026, 12, 29), 'NA (Service)', 'SRV-020'),
    ]
    for i, sr in enumerate(s_rows, start=11):
        inv, dt_, oid, cust, seg, gstin, pos, br, cat, hsn, gq, td, pd, gr, fc, rcvd, due, ewb, vch = sr
        ws.cell(row=i, column=1, value=inv); ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=oid); ws.cell(row=i, column=5, value=cust)
        ws.cell(row=i, column=6, value=seg); ws.cell(row=i, column=7, value=gstin)
        ws.cell(row=i, column=8, value=pos); ws.cell(row=i, column=9, value=br)
        ws.cell(row=i, column=10, value=cat); ws.cell(row=i, column=11, value=hsn)
        ws.cell(row=i, column=12, value=gq); ws.cell(row=i, column=13, value=td)
        ws.cell(row=i, column=14, value=pd)
        ws.cell(row=i, column=15, value=f'=ROUND(L{i}*(1-M{i})-N{i},0)')
        ws.cell(row=i, column=16, value=gr)
        ws.cell(row=i, column=17, value=f'=IF(H{i}=Settings_Lists!$C$7,ROUND(O{i}*P{i}/2,0),0)')
        ws.cell(row=i, column=18, value=f'=IF(H{i}=Settings_Lists!$C$7,ROUND(O{i}*P{i}/2,0),0)')
        ws.cell(row=i, column=19, value=f'=IF(H{i}<>Settings_Lists!$C$7,ROUND(O{i}*P{i},0),0)')
        ws.cell(row=i, column=20, value=f'=SUM(Q{i}:S{i})')
        ws.cell(row=i, column=21, value=f'=O{i}+T{i}')
        ws.cell(row=i, column=22, value=fc)
        ws.cell(row=i, column=23, value=f'=O{i}-V{i}')
        ws.cell(row=i, column=24, value=f'=IFERROR(W{i}/O{i},0)')
        ws.cell(row=i, column=25, value=rcvd)
        ws.cell(row=i, column=26, value=f'=MAX(0,U{i}-Y{i})')
        ws.cell(row=i, column=27, value=due)
        ws.cell(row=i, column=28, value=f'=IF(Z{i}<=0,"Paid",IF(Settings_Lists!$C$6>AA{i},"Overdue",IF(Y{i}>0,"Partial","Pending")))')
        ws.cell(row=i, column=29, value=ewb); ws.cell(row=i, column=30, value=vch)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 31):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 21, 23, 26, 28)), color=P['text'])
            if ci in (2, 27):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (13, 16, 24):
                c.number_format = ('0%' if ci == 16 else FMT_PCT); c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (12, 14, 15, 17, 18, 19, 20, 21, 22, 23, 25, 26):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 4, 6, 9, 10, 11, 28, 30):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'AB11:AB30', green_words=('Paid',), amber_words=('Partial', 'Pending'), red_words=('Overdue',))
    ws.conditional_formatting.add('X11:X30', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=0.45, color='0E7490'))
    add_dropdown(ws, 'I11:I30', '=Settings_Lists!$I$6:$I$8')
    add_dropdown(ws, 'H11:H30', '=Settings_Lists!$Q$6:$Q$12')
    ws.freeze_panes = 'F11'

    # =========================================================================
    # 4. PURCHASES (18 Factory Bills — Asian Paints/Sleek, DCM Shriram/Fenesta, Hardware)
    # =========================================================================
    ws = wb['Purchases']
    setup_sheet(ws, P, tab_color='4338CA', show_grid=True)
    add_banner(ws, P, 23,
               "SEMBLANCE — FACTORY BILLS (SLEEK & FENESTA) & HARDWARE PURCHASES + GSTR-2B RECON",
               "Direct inter-state IGST factory invoices from Asian Paints (Sleek) & DCM Shriram (Fenesta) • Links live to Inventory & Principals • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Bills (Filtered)", "=SUBTOTAL(103,A11:A28)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 7, "Taxable Purchases", "=SUBTOTAL(109,L11:L28)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 8, 10, "Input GST Total", "=SUBTOTAL(109,Q11:Q28)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 11, 14, "Total Bill Value", "=SUBTOTAL(109,R11:R28)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 15, 17, "Paid to Principals/Vnd", "=SUBTOTAL(109,U11:U28)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 18, 20, "Balance Payable", "=SUBTOTAL(109,V11:V28)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 21, 23, "2B Mismatch / Pending", '=COUNTIF(T11:T28,"Mismatch")+COUNTIF(T11:T28,"Pending")', P, FMT_INT, accent_color='D97706')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 23, 11, 28, ['A', 'D', 'E', 'F', 'G', 'S', 'T', 'W'], 'A', 'R', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 23, "  FACTORY & HARDWARE PURCHASE REGISTER  (Use header ▼ arrows to Sort / Filter)", P)

    pur_hdrs = ['Bill No', 'Date', 'Month', 'Vendor / Principal', 'Brand', 'SKU', 'Description',
                'HSN', 'Qty', 'Unit', 'Place of Supply', 'Taxable (₹)', 'GST %',
                'CGST (₹)', 'SGST (₹)', 'IGST (₹)', 'Total GST', 'Bill Total (₹)',
                'E-Way / LR No', 'GSTR-2B', 'Paid (₹)', 'Balance (₹)', 'Status']
    pur_widths = [12, 11, 8, 22, 14, 9, 23, 8, 7, 6.5, 15.5, 12, 6.5, 9.5, 9.5, 9.5, 10.5, 12.5, 13, 10, 12, 12, 10.5]
    add_excel_table(ws, 'tbl_SM_Purchases', 'A10:W28', 10, pur_hdrs, P, col_widths=pur_widths)

    p_rows = [
        ('AP/SLK/401', D(2026, 4, 22), 'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K01', 'Acrylic Carcass & Tall Units', '9403', 1, 'Lot', 'Maharashtra (27)', 415000, 0.18, 'EWB-AP101', 'Matched', 489700, D(2026, 5, 22)),
        ('DCM/FEN/211', D(2026, 5, 8), 'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F01', '18 uPVC Sliders (ORD-102)', '3925', 18, 'Nos', 'Rajasthan (08)', 560000, 0.18, 'EWB-FN201', 'Matched', 660800, D(2026, 6, 7)),
        ('AP/SLK/448', D(2026, 5, 21), 'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K02', 'PU Island Shutters (ORD-103)', '3920', 1, 'Lot', 'Maharashtra (27)', 550000, 0.18, 'EWB-AP114', 'Matched', 649000, D(2026, 6, 20)),
        ('HFH/088',    D(2026, 6, 3),  'Hafele Hardware Dist.', 'Hardware', 'SM-H01', 'Tandem Box Soft-Close Sets', '8302', 90, 'Set', 'Uttar Pradesh (09)', 162000, 0.18, 'EWB-HF012', 'Matched', 191160, D(2026, 7, 3)),
        ('DCM/FEN/264', D(2026, 6, 6), 'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F02', 'Aluminum Doors (ORD-104)', '7610', 10, 'Nos', 'Rajasthan (08)', 658000, 0.18, 'EWB-FN218', 'Matched', 776440, D(2026, 7, 6)),
        ('AP/SLK/502', D(2026, 6, 24), 'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K01', 'U-Shape Carcass (ORD-105)', '9403', 1, 'Lot', 'Maharashtra (27)', 332000, 0.18, 'EWB-AP132', 'Matched', 391760, D(2026, 7, 24)),
        ('DCM/FEN/309', D(2026, 7, 12),'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F01', 'Casement Soundproof (ORD-106)', '3925', 12, 'Nos', 'Rajasthan (08)', 282000, 0.18, 'EWB-FN241', 'Matched', 332760, D(2026, 8, 11)),
        ('DCM/FEN/356', D(2026, 7, 27),'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F01', '24 uPVC Sliders (ORD-107)', '3925', 24, 'Nos', 'Rajasthan (08)', 795000, 0.18, 'EWB-FN268', 'Matched', 938100, D(2026, 8, 26)),
        ('AP/SLK/571', D(2026, 8, 9),  'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K03', 'Ceramic Glass Kitchen (ORD-108)', '9403', 1, 'Lot', 'Maharashtra (27)', 468000, 0.18, 'EWB-AP155', 'Matched', 552240, D(2026, 9, 8)),
        ('EBD/140',    D(2026, 8, 18), 'Ebco Fittings LKO', 'Hardware', 'SM-H02', 'Hinges, Channels & Magic Corner', '8302', 120, 'Set', 'Uttar Pradesh (09)', 114000, 0.18, 'EWB-EB031', 'Matched', 134520, D(2026, 9, 17)),
        ('AP/SLK/618', D(2026, 8, 29), 'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K01', '3 Kitchen Project Lot (ORD-109)', '9403', 3, 'Lot', 'Maharashtra (27)', 888000, 0.18, 'EWB-AP174', 'Matched', 1047840, D(2026, 9, 28)),
        ('DCM/FEN/412', D(2026, 9, 11),'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F03', 'uPVC Arch + French Door', '3925', 6, 'Nos', 'Rajasthan (08)', 244000, 0.18, 'EWB-FN295', 'Matched', 287920, D(2026, 10, 11)),
        ('AP/SLK/679', D(2026, 9, 29), 'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K02', 'Matte Lacquer Parallel (ORD-111)', '3920', 1, 'Lot', 'Maharashtra (27)', 382000, 0.18, 'EWB-AP198', 'Matched', 450760, D(2026, 10, 29)),
        ('DCM/FEN/468', D(2026, 10, 16),'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F02', '16 Lift & Slide (ORD-112)', '7610', 16, 'Nos', 'Rajasthan (08)', 582000, 0.18, 'EWB-FN319', 'Mismatch', 400000, D(2026, 11, 15)),
        ('AP/SLK/724', D(2026, 10, 30),'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K01', 'Acrylic G-Shape (ORD-113)', '9403', 1, 'Lot', 'Maharashtra (27)', 439000, 0.18, 'EWB-AP221', 'Matched', 300000, D(2026, 11, 29)),
        ('DCM/FEN/521', D(2026, 11, 14),'DCM Shriram - Fenesta', 'Fenesta Windows', 'SM-F01', 'Curtain Wall & uPVC (ORD-114)', '3925', 1, 'Lot', 'Rajasthan (08)', 508000, 0.18, 'EWB-FN348', 'Matched', 250000, D(2026, 12, 14)),
        ('AP/SLK/790', D(2026, 11, 27),'Asian Paints - Sleek', 'Sleek Kitchen', 'SM-K03', 'Bespoke Walnut + Tall (ORD-115)', '9403', 1, 'Lot', 'Maharashtra (27)', 392000, 0.18, 'EWB-AP249', 'Pending', 0, D(2026, 12, 27)),
        ('SGL/091',    D(2026, 12, 10),'Shakti Sealants & Glass', 'Hardware', 'SM-H03', 'EPDM Gaskets, Silicone & Locks', '4016', 140, 'Nos', 'Uttar Pradesh (09)', 63000, 0.18, 'EWB-SG014', 'Pending', 0, D(2027, 1, 9)),
    ]
    for i, pr in enumerate(p_rows, start=11):
        bno, dt_, ven, br, sku, desc, hsn, qty, unit, pos, tax, gr, ewb, g2b, paid, due = pr
        ws.cell(row=i, column=1, value=bno); ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=ven); ws.cell(row=i, column=5, value=br)
        ws.cell(row=i, column=6, value=sku); ws.cell(row=i, column=7, value=desc)
        ws.cell(row=i, column=8, value=hsn); ws.cell(row=i, column=9, value=qty)
        ws.cell(row=i, column=10, value=unit); ws.cell(row=i, column=11, value=pos)
        ws.cell(row=i, column=12, value=tax); ws.cell(row=i, column=13, value=gr)
        ws.cell(row=i, column=14, value=f'=IF(K{i}=Settings_Lists!$C$7,ROUND(L{i}*M{i}/2,0),0)')
        ws.cell(row=i, column=15, value=f'=IF(K{i}=Settings_Lists!$C$7,ROUND(L{i}*M{i}/2,0),0)')
        ws.cell(row=i, column=16, value=f'=IF(K{i}<>Settings_Lists!$C$7,ROUND(L{i}*M{i},0),0)')
        ws.cell(row=i, column=17, value=f'=SUM(N{i}:P{i})')
        ws.cell(row=i, column=18, value=f'=L{i}+Q{i}')
        ws.cell(row=i, column=19, value=ewb); ws.cell(row=i, column=20, value=g2b)
        ws.cell(row=i, column=21, value=paid)
        ws.cell(row=i, column=22, value=f'=MAX(0,R{i}-U{i})')
        ws.cell(row=i, column=23, value=f'=IF(V{i}<=0,"Paid",IF(Settings_Lists!$C$6>DATEVALUE("{due.strftime("%d-%b-%Y")}"),"Overdue",IF(U{i}>0,"Partial","Pending")))')
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 24):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 18, 22, 23)), color=P['text'])
            if ci == 2:
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci == 13:
                c.number_format = '0%'; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (12, 14, 15, 16, 17, 18, 21, 22):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci == 9:
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 3, 5, 6, 8, 10, 19, 20, 23):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'T11:T28', green_words=('Matched',), amber_words=('Pending',), red_words=('Mismatch',))
    add_status_cf(ws, 'W11:W28', green_words=('Paid',), amber_words=('Partial', 'Pending'), red_words=('Overdue',))
    ws.freeze_panes = 'E11'

    # =========================================================================
    # 5. INVENTORY (12 Showroom Display, Hardware & Warehouse Stock SKUs)
    # =========================================================================
    ws = wb['Inventory']
    setup_sheet(ws, P, tab_color='0284C7', show_grid=True)
    add_banner(ws, P, 15,
               "SEMBLANCE — SHOWROOM DISPLAY, HARDWARE & WAREHOUSE INVENTORY",
               "Purchased Qty auto-pulls from Purchases register via SUMIFS • Live Valuation & Low-Stock Reorder Alerts • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "SKUs Tracked", "=SUBTOTAL(103,A11:A22)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Closing Stock Qty", "=SUBTOTAL(109,I11:I22)", P, FMT_INT)
    add_kpi_card(ws, 4, 7, 10, "Closing Stock Value (₹)", "=SUBTOTAL(109,K11:K22)", P, FMT_INR_CUR, accent_color='0E7490')
    add_kpi_card(ws, 4, 11, 13, "Low Stock Alerts", '=COUNTIF(M11:M22,"LOW STOCK")', P, FMT_INT, accent_color='DC2626')
    add_kpi_card(ws, 4, 14, 15, "Reorder Soon", '=COUNTIF(M11:M22,"REORDER")', P, FMT_INT, accent_color='D97706')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 15, 11, 22, ['A', 'B', 'C', 'D', 'M', 'N'], 'A', 'K', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 15, "  SHOWROOM & WAREHOUSE STOCK REGISTER  (Use ▼ arrows to Sort / Filter)", P)

    inv_hdrs = ['SKU', 'Item Name', 'Brand', 'HSN', 'Unit', 'Opening', 'Purchased (Auto)',
                'Dispatched/Sold', 'Closing Qty', 'Unit Cost (₹)', 'Stock Value (₹)', 'Reorder Lvl',
                'Stock Status', 'Location', 'Notes']
    inv_widths = [9.5, 26, 15, 8, 6.5, 9, 12, 12, 10, 11, 13, 10, 12, 18, 22]
    add_excel_table(ws, 'tbl_SM_Inventory', 'A10:O22', 10, inv_hdrs, P, col_widths=inv_widths)

    inv_rows = [
        ('SM-K01', 'Sleek Acrylic/Carcass Lots', 'Sleek Kitchen', '9403', 'Lot', 1, 6, 420000, 1, 'Gomti Nagar Warehouse', 'Live order lots'),
        ('SM-K02', 'Sleek PU & Lacquer Shutters', 'Sleek Kitchen', '3920', 'Lot', 1, 2, 466000, 1, 'Display + Transit', 'Check finish batch'),
        ('SM-K03', 'Sleek Glass & Walnut Tall Units', 'Sleek Kitchen', '9403', 'Lot', 1, 1, 430000, 1, 'Showroom Bay 2', 'Sample + ORD-115'),
        ('SM-F01', 'Fenesta uPVC Window Units', 'Fenesta Windows', '3925', 'Nos', 4, 54, 29000, 6, 'Shaheed Path Yard', 'LOW - Order buffer'),
        ('SM-F02', 'Fenesta Aluminum Door Systems', 'Fenesta Windows', '7610', 'Nos', 2, 26, 47600, 4, 'Shaheed Path Yard', 'Check rollers'),
        ('SM-F03', 'Fenesta Arch & French Doors', 'Fenesta Windows', '3925', 'Nos', 2, 6, 40600, 2, 'Showroom Bay 4', 'Reorder display'),
        ('SM-H01', 'Hafele Tandem Boxes Soft-Close', 'Hardware', '8302', 'Set', 25, 98, 1800, 20, 'Store Rack A1', 'LOW - Reorder 50 sets'),
        ('SM-H02', 'Ebco Hinges, Channels & Corners', 'Hardware', '8302', 'Set', 40, 130, 950, 25, 'Store Rack A2', 'Fast moving'),
        ('SM-H03', 'EPDM Gaskets, Silicone & Locks', 'Hardware', '4016', 'Nos', 50, 165, 450, 30, 'Store Rack B1', 'Reorder check'),
        ('SM-D01', 'Sleek Sample Swatch Boxes', 'Sleek Kitchen', '3920', 'Box', 12, 8, 2500, 6, 'Showroom Desk', 'Architect kits'),
        ('SM-D02', 'Fenesta Mini Corner Profiles', 'Fenesta Windows', '3916', 'Nos', 15, 5, 1800, 5, 'Showroom Desk', 'Demo samples'),
        ('SM-D03', 'Installation Fastener Kits', 'Hardware', '7318', 'Kit', 30, 22, 650, 10, 'Service Van 1', 'Site consumable'),
    ]
    for i, it in enumerate(inv_rows, start=11):
        sku, name, br, hsn, unit, op, sold, ucost, reord, loc, note = it
        ws.cell(row=i, column=1, value=sku); ws.cell(row=i, column=2, value=name)
        ws.cell(row=i, column=3, value=br); ws.cell(row=i, column=4, value=hsn)
        ws.cell(row=i, column=5, value=unit); ws.cell(row=i, column=6, value=op)
        ws.cell(row=i, column=7, value=f'=SUMIFS(Purchases!$I$11:$I$28,Purchases!$F$11:$F$28,A{i})')
        ws.cell(row=i, column=8, value=sold)
        ws.cell(row=i, column=9, value=f'=F{i}+G{i}-H{i}')
        ws.cell(row=i, column=10, value=ucost)
        ws.cell(row=i, column=11, value=f'=I{i}*J{i}')
        ws.cell(row=i, column=12, value=reord)
        ws.cell(row=i, column=13, value=f'=IF(I{i}<L{i},"LOW STOCK",IF(I{i}<=L{i}*1.3,"REORDER","OK"))')
        ws.cell(row=i, column=14, value=loc); ws.cell(row=i, column=15, value=note)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 16):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 9, 11, 13)), color=P['text'])
            if ci in (6, 7, 8, 9, 12):
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (10, 11):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 4, 5, 13):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'M11:M22', green_words=('OK',), amber_words=('REORDER',), red_words=('LOW STOCK',))
    ws.freeze_panes = 'C11'

    # =========================================================================
    # 6. EXPENSE & PETTY CASH (20 Showroom & Installation Expenses + Chart)
    # =========================================================================
    ws = wb['Expense_PettyCash']
    setup_sheet(ws, P, tab_color='D97706', show_grid=True)
    add_banner(ws, P, 16,
               "SEMBLANCE — SHOWROOM OPERATING, FREIGHT & INSTALLATION EXPENSES",
               "Rent, salaries, AC/power, warehouse unloading, installation labor & architect meets • GST ITC eligibility tracked • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Vouchers (Filtered)", "=SUBTOTAL(103,A11:A30)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Base Expense (Ex-GST)", "=SUBTOTAL(109,G11:G30)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "GST on Expenses", "=SUBTOTAL(109,H11:H30)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 10, 12, "Total Expense (incl GST)", "=SUBTOTAL(109,I11:I30)", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 13, 14, "Eligible ITC", '=SUMIFS(H11:H30,L11:L30,"Yes")', P, FMT_INR_CUR, accent_color='0E7490')
    add_kpi_card(ws, 4, 15, 16, "Pending / No Bill", '=COUNTIF(K11:K30,"No")+COUNTIF(O11:O30,"Pending")', P, FMT_INT, accent_color='D97706')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 16, 11, 30, ['A', 'D', 'E', 'F', 'J', 'O', 'P'], 'A', 'I', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 16, "  SHOWROOM & INSTALLATION EXPENSE REGISTER  (Use ▼ arrows to Sort / Filter)", P)

    ex_hdrs = ['Voucher', 'Date', 'Month', 'Category', 'Paid To', 'Description',
               'Base (₹)', 'GST (₹)', 'Total (₹)', 'Mode', 'Bill?', 'ITC?', 'Approved', 'Paid?', 'Status', 'Tally Vch']
    ex_widths = [11, 11, 8, 17, 20, 26, 11.5, 9.5, 11.5, 10.5, 6.5, 6.5, 11, 6.5, 10, 10.5]
    add_excel_table(ws, 'tbl_SM_Expenses', 'A10:P30', 10, ex_hdrs, P, col_widths=ex_widths)

    ex_rows = [
        ('SMX-001', D(2026, 4, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'April showroom lease 3200 sqft', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-401'),
        ('SMX-002', D(2026, 4, 29), 'Staff Salaries', 'Sales & Ops Team Payroll', 'April showroom staff payroll', 220000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-405'),
        ('SMX-003', D(2026, 5, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'May showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-411'),
        ('SMX-004', D(2026, 5, 16), 'Freight & Unload', 'Awadh Roadways', 'Fenesta & Sleek local unloading', 28500, 1425, 'UPI', 'Yes', 'Yes', 'Manager', 'Yes', 'PAY-417'),
        ('SMX-005', D(2026, 5, 30), 'Staff Salaries', 'Sales & Ops Team Payroll', 'May showroom payroll + incent.', 235000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-422'),
        ('SMX-006', D(2026, 6, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'June showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-430'),
        ('SMX-007', D(2026, 6, 18), 'Site Installation', 'Modular Fit Team LKO', 'Kitchen fixing ORD-101/103/105', 46000, 0, 'IMPS', 'Yes', 'No', 'Ops Head', 'Yes', 'PAY-438'),
        ('SMX-008', D(2026, 6, 25), 'Electricity & AC', 'MVVNL Commercial', 'Showroom HVAC & LED power Q1', 42000, 0, 'UPI', 'Yes', 'No', 'Accounts', 'Yes', 'PAY-444'),
        ('SMX-009', D(2026, 7, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'July showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-451'),
        ('SMX-010', D(2026, 7, 22), 'Architect Events', 'Taj / Cafe Meet LKO', 'Fenesta Architect Launch Evening', 58000, 10440, 'Card/POS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-460'),
        ('SMX-011', D(2026, 8, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'August showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-468'),
        ('SMX-012', D(2026, 8, 29), 'Staff Salaries', 'Sales & Ops Team Payroll', 'Aug payroll + target incentive', 252000, 0, 'NEFT/RTGS', 'Yes', 'No', 'Director', 'Yes', 'PAY-476'),
        ('SMX-013', D(2026, 9, 4),  'Showroom Rent', 'Hazratganj Realty LLP', 'Sept showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-484'),
        ('SMX-014', D(2026, 9, 19), 'Display & Mockup', 'Sleek Bay Refurb', 'Acrylic bay lighting upgrade', 44000, 7920, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-492'),
        ('SMX-015', D(2026, 10, 4), 'Showroom Rent', 'Hazratganj Realty LLP', 'Oct showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-501'),
        ('SMX-016', D(2026, 10, 18),'Marketing & Ads', 'Meta / Hoarding LKO', 'Diwali Festive Campaign', 65000, 11700, 'Card/POS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-509'),
        ('SMX-017', D(2026, 11, 4), 'Showroom Rent', 'Hazratganj Realty LLP', 'Nov showroom lease', 110000, 19800, 'NEFT/RTGS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-518'),
        ('SMX-018', D(2026, 11, 15),'POS & Software', 'Tally / CRM / Razorpay', 'Annual Tally & Lead CRM sub', 32000, 5760, 'Card/POS', 'Yes', 'Yes', 'Director', 'Yes', 'PAY-524'),
        ('SMX-019', D(2026, 11, 27),'Petty Cash', 'Showroom Imprest', 'Hospitality, cleaning, stationery', 18400, 0, 'Cash', 'No', 'No', 'Pending', 'Yes', 'CSH-531'),
        ('SMX-020', D(2026, 12, 12),'Site Installation', 'Window Fitters Team', 'Gomti & Sushant window fixes', 34000, 0, 'IMPS', 'Yes', 'No', 'Ops Head', 'No', 'JRN-540'),
    ]
    for i, ex in enumerate(ex_rows, start=11):
        vno, dt_, cat, pto, desc, base, gst, mode, bill, itc, app, paid, tvch = ex
        ws.cell(row=i, column=1, value=vno); ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=cat); ws.cell(row=i, column=5, value=pto)
        ws.cell(row=i, column=6, value=desc); ws.cell(row=i, column=7, value=base)
        ws.cell(row=i, column=8, value=gst); ws.cell(row=i, column=9, value=f'=G{i}+H{i}')
        ws.cell(row=i, column=10, value=mode); ws.cell(row=i, column=11, value=bill)
        ws.cell(row=i, column=12, value=itc); ws.cell(row=i, column=13, value=app)
        ws.cell(row=i, column=14, value=paid)
        ws.cell(row=i, column=15, value=f'=IF(K{i}="No","HOLD",IF(N{i}="Yes","Paid","Pending"))')
        ws.cell(row=i, column=16, value=tvch)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 17):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 9, 15)), color=P['text'])
            if ci == 2:
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (7, 8, 9):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 10, 11, 12, 13, 14, 15, 16):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'O11:O30', green_words=('Paid',), amber_words=('Pending',), red_words=('HOLD',))
    add_status_cf(ws, 'K11:K30', green_words=('Yes',), red_words=('No',))
    ws.freeze_panes = 'E11'

    ecats = ['Showroom Rent', 'Staff Salaries', 'Marketing & Ads', 'Architect Events', 'Site Installation',
             'Display & Mockup', 'Electricity & AC', 'POS & Software', 'Freight & Unload', 'Petty Cash']
    add_section_header(ws, 32, 1, 5, "  EXPENSE SUMMARY BY CATEGORY (Live SUMIFS)", P)
    for ci, h in enumerate(['Category', 'Base (₹)', 'GST (₹)', 'Total (₹)', '% Share'], 1):
        c = ws.cell(row=33, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for idx, ec in enumerate(ecats, start=34):
        ws.cell(row=idx, column=1, value=ec)
        ws.cell(row=idx, column=2, value=f'=SUMIFS($G$11:$G$30,$D$11:$D$30,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS($H$11:$H$30,$D$11:$D$30,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=B{idx}+C{idx}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=f'=IFERROR(D{idx}/SUM($D$34:$D$43),0)').number_format = FMT_PCT
        style_range(ws, 1, idx, 5, idx, fill=make_fill('FFFFFF' if idx % 2 == 0 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[idx].height = 17.5
    ws.add_chart(style_bar_chart("Showroom Expenses by Category (₹ incl GST)", ws, 4, 4, 33, 43, 1, P,
                                 chart_type='bar', width=18, height=8.5, colors=['0E7490']), 'G32')

    # =========================================================================
    # 7. PRINCIPALS LEDGER RECONCILIATION (Asian Paints/Sleek & DCM Shriram/Fenesta)
    # =========================================================================
    ws = wb['Principals_Rebate']
    setup_sheet(ws, P, tab_color='7C3AED', show_grid=True)
    add_banner(ws, P, 14,
               "SEMBLANCE — PRINCIPAL LEDGER RECONCILIATION (ASIAN PAINTS / SLEEK & DCM SHRIRAM / FENESTA)",
               "Tracks Credit Notes, Warranty Replacement Claims, Target Turnover Incentives & Scheme Rebates vs Principal Statement • SAMPLE DATA",
               back_to_dash=True)

    # Reconciliation Summary Box (Rows 4..7)
    add_section_header(ws, 4, 1, 14, "  PRINCIPAL COMPANY LEDGER RECONCILIATION SUMMARY (Live Books vs SOA)", P, '7C3AED')
    for c1, c2, h in [(1, 3, 'Principal Company'), (4, 5, 'Factory Purchases'), (6, 7, 'Payments Made'),
                      (8, 9, 'Credits/Claims (Book)'), (10, 11, 'Credits (SOA)'), (12, 12, 'Variance'), (13, 14, 'Net Payable (Books)')]:
        if c2 > c1:
            ws.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        ws.cell(row=5, column=c1, value=h)
        style_range(ws, c1, 5, c2, 5, fill=make_fill(P['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    for ri, pr_name in enumerate(['Asian Paints - Sleek', 'DCM Shriram - Fenesta'], start=6):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=3)
        ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=5)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=7)
        ws.merge_cells(start_row=ri, start_column=8, end_row=ri, end_column=9)
        ws.merge_cells(start_row=ri, start_column=10, end_row=ri, end_column=11)
        ws.merge_cells(start_row=ri, start_column=13, end_row=ri, end_column=14)
        ws.cell(row=ri, column=1, value=pr_name)
        ws.cell(row=ri, column=4, value=f'=SUMIFS(Purchases!$R$11:$R$28,Purchases!$D$11:$D$28,A{ri})').number_format = FMT_INR_CUR
        ws.cell(row=ri, column=6, value=f'=SUMIFS(Purchases!$U$11:$U$28,Purchases!$D$11:$D$28,A{ri})').number_format = FMT_INR_CUR
        ws.cell(row=ri, column=8, value=f'=SUMIFS($G$12:$G$23,$C$12:$C$23,A{ri})').number_format = FMT_INR_CUR
        ws.cell(row=ri, column=10, value=f'=SUMIFS($H$12:$H$23,$C$12:$C$23,A{ri})').number_format = FMT_INR_CUR
        ws.cell(row=ri, column=12, value=f'=H{ri}-J{ri}').number_format = FMT_INR_CUR
        ws.cell(row=ri, column=13, value=f'=D{ri}-F{ri}-H{ri}').number_format = FMT_INR_CUR
        style_range(ws, 1, ri, 14, ri, fill=make_fill('FFFFFF' if ri == 6 else P['stripe']),
                    font=make_font(8.5, bold=(True if False else False), color=P['text']), border=make_border(all_color=P['border']))
        ws.cell(row=ri, column=1).font = make_font(9, bold=True, color=P['primary'])
        ws.cell(row=ri, column=13).font = make_font(9, bold=True, color=P['primary'])
        ws.row_dimensions[ri].height = 20

    ws.row_dimensions[8].height = 6
    add_inline_search_bar(ws, 9, 3, 14, 12, 23, ['A', 'C', 'D', 'E', 'F', 'L', 'N'], 'A', 'G', P)
    add_section_header(ws, 10, 1, 14, "  CREDIT NOTES, WARRANTY CLAIMS, TURNOVER INCENTIVES & REBATES LOG", P)

    pr_hdrs = ['Entry ID', 'Date', 'Principal Company', 'Doc Type', 'Ref Doc No', 'Linked Order',
               'Book Claim (₹)', 'Principal SOA (₹)', 'Variance (₹)', 'GST Adj (₹)',
               'Expected Credit', 'Status', 'Aging Days', 'Remarks']
    pr_widths = [10.5, 11, 21, 18, 13.5, 11.5, 13, 13, 11.5, 10.5, 11.5, 15, 9, 25]
    add_excel_table(ws, 'tbl_SM_Principals', 'A11:N23', 11, pr_hdrs, P, col_widths=pr_widths)

    pr_rows = [
        ('PR-001', D(2026, 5, 25), 'Asian Paints - Sleek', 'Credit Note', 'AP-CN-1024', 'ORD-101', 28000, 28000, 4271, D(2026, 6, 10), 'Q1 shutter price protection'),
        ('PR-002', D(2026, 6, 28), 'DCM Shriram - Fenesta', 'Turnover Incentive', 'FN-INC-Q1', 'ALL-Q1', 64000, 64000, 0, D(2026, 7, 15), 'Q1 slab achieved (3% tier)'),
        ('PR-003', D(2026, 7, 14), 'Asian Paints - Sleek', 'Warranty Claim', 'AP-WR-088', 'ORD-103', 18500, 18500, 0, D(2026, 8, 5), 'Edge-band replacement approved'),
        ('PR-004', D(2026, 8, 18), 'DCM Shriram - Fenesta', 'Warranty Claim', 'FN-WR-041', 'ORD-104', 22000, 16500, 0, D(2026, 9, 10), 'Handle lock claim partial pass'),
        ('PR-005', D(2026, 9, 12), 'Asian Paints - Sleek', 'Turnover Incentive', 'AP-INC-Q2', 'ALL-Q2', 78000, 78000, 0, D(2026, 10, 15), 'Q2 target achieved'),
        ('PR-006', D(2026, 9, 30), 'DCM Shriram - Fenesta', 'Scheme Rebate', 'FN-SCH-219', 'ORD-107', 45000, 45000, 6864, D(2026, 10, 20), 'Builder bulk order rebate'),
        ('PR-007', D(2026, 10, 24),'Asian Paints - Sleek', 'Scheme Rebate', 'AP-DIW-011', 'ORD-111', 36000, 36000, 5492, D(2026, 11, 12), 'Festive dealer scheme CN'),
        ('PR-008', D(2026, 11, 8), 'DCM Shriram - Fenesta', 'Credit Note', 'FN-CN-441', 'ORD-112', 31000, 0, 4729, D(2026, 11, 30), 'Frame transit dent — SOA awaited'),
        ('PR-009', D(2026, 11, 22),'Asian Paints - Sleek', 'Warranty Claim', 'AP-WR-134', 'ORD-109', 14200, 0, 0, D(2026, 12, 15), 'Soft-close hinge defect claim'),
        ('PR-010', D(2026, 12, 4), 'DCM Shriram - Fenesta', 'Turnover Incentive', 'FN-INC-Q3E', 'ALL-Q3', 82000, 0, 0, D(2027, 1, 20), 'Accrued Q3 turnover bonus'),
        ('PR-011', D(2026, 12, 11),'Asian Paints - Sleek', 'Turnover Incentive', 'AP-INC-Q3E', 'ALL-Q3', 71000, 0, 0, D(2027, 1, 20), 'Accrued Q3 Sleek slab bonus'),
        ('PR-012', D(2026, 12, 18),'DCM Shriram - Fenesta', 'Debit Note', 'FN-DN-019', 'ORD-114', 12500, 12500, 1907, D(2026, 12, 30), 'Glass breakage recovery'),
    ]
    for i, pr in enumerate(pr_rows, start=12):
        eid, dt_, pcom, dtyp, rdoc, lord, bamt, samt, gadj, expd, rem = pr
        ws.cell(row=i, column=1, value=eid); ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=pcom); ws.cell(row=i, column=4, value=dtyp)
        ws.cell(row=i, column=5, value=rdoc); ws.cell(row=i, column=6, value=lord)
        ws.cell(row=i, column=7, value=bamt); ws.cell(row=i, column=8, value=samt)
        ws.cell(row=i, column=9, value=f'=G{i}-H{i}')
        ws.cell(row=i, column=10, value=gadj); ws.cell(row=i, column=11, value=expd)
        ws.cell(row=i, column=12, value=f'=IF(I{i}=0,"RECONCILED",IF(H{i}=0,"PENDING CLAIM","VARIANCE"))')
        ws.cell(row=i, column=13, value=f'=IF(L{i}="RECONCILED",0,MAX(0,Settings_Lists!$C$6-B{i}))')
        ws.cell(row=i, column=14, value=rem)
        bg = make_fill('FFFFFF' if i % 2 == 0 else P['stripe'])
        for ci in range(1, 15):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 9, 12)), color=P['text'])
            if ci in (2, 11):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (7, 8, 9, 10):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci == 13:
                c.number_format = FMT_INT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (1, 4, 5, 6, 12):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'L12:L23', green_words=('RECONCILED',), amber_words=('PENDING CLAIM',), red_words=('VARIANCE',))
    ws.freeze_panes = 'D12'

    # =========================================================================
    # 8. ARCHITECT & DESIGNER REFERRAL COMMISSIONS (TDS Sec 194H + 20% No PAN!)
    # =========================================================================
    ws = wb['Architect_Comm']
    setup_sheet(ws, P, tab_color='BE123C', show_grid=True)
    add_banner(ws, P, 17,
               "SEMBLANCE — ARCHITECT & INTERIOR DESIGNER REFERRAL COMMISSIONS (TDS SEC 194H)",
               "Payout releases ONLY after client payment realization • Auto 2% TDS (Sec 194H) or 20% if PAN missing • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Referrals Tracked", "=COUNTA(A11:A24)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Gross Commission", "=SUM(K11:K24)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "TDS Deducted (194H/20%)", "=SUM(N11:N24)", P, FMT_INR_CUR, accent_color='B45309')
    add_kpi_card(ws, 4, 10, 12, "Paid Out (Net)", "=SUMIFS(O11:O24,P11:P24,\"PAID\")", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 13, 15, "Due for Payout", "=SUMIFS(O11:O24,P11:P24,\"DUE FOR PAYOUT\")", P, FMT_INR_CUR, accent_color='DC2626')
    add_kpi_card(ws, 4, 16, 17, "On Hold (Unpaid)", "=SUMIFS(O11:O24,P11:P24,\"HOLD - CLIENT UNPAID\")", P, FMT_INR_CUR, accent_color='2563EB')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 17, 11, 24, ['A', 'B', 'D', 'E', 'G', 'H', 'P'], 'A', 'L', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 17, "  ARCHITECT REFERRAL PAYOUT & TDS 194H REGISTER  (Use ▼ arrows to Sort / Filter)", P)

    ac_hdrs = ['Comm ID', 'Order ID', 'Date', 'Architect / Designer', 'Firm', 'PAN?', 'Brand',
               'Client Name', 'Net Order (₹)', 'Client Realized?', 'Comm %', 'Gross Comm (₹)',
               'TDS Sec', 'TDS Amt (₹)', 'Net Payout (₹)', 'Payout Status', 'Paid / UTR Ref']
    ac_widths = [10, 10, 11, 19, 18, 6.5, 14, 19, 12, 11, 7.5, 12, 8.5, 10.5, 12, 20, 14]
    add_excel_table(ws, 'tbl_SM_ArchComm', 'A10:Q24', 10, ac_hdrs, P, col_widths=ac_widths)
    # Wait! Fix KPI cell letters above! Let's check exact columns:
    # A=1 CommID, B=2 OrderID, C=3 Date, D=4 Arch, E=5 Firm, F=6 PAN?, G=7 Brand, H=8 Client,
    # I=9 NetOrder, J=10 Realized?, K=11 Comm%, L=12 GrossComm, M=13 TDSSec, N=14 TDSAmt,
    # O=15 NetPayout, P=16 Status, Q=17 PaidRef. -> Gross Comm is L, NOT K! Update KPI row 4..5 right after loop.
    ws.cell(row=5, column=4, value="=SUM(L11:L24)")

    ac_rows = [
        ('CM-001', 'ORD-101', D(2026, 5, 15), 'Ar. Meera Kapoor', 'Kapoor Designs', 'Yes', 'Sleek Kitchen', 'Sanjay & Ritu Khanna', 597000, 'Yes', 0.05, '194H', 'NEFT-6011'),
        ('CM-002', 'ORD-102', D(2026, 6, 1),  'Ar. Vikram Seth', 'Seth Architects', 'Yes', 'Fenesta Windows', 'Shalimar Builders LLP', 787500, 'Yes', 0.04, '194H', 'NEFT-6044'),
        ('CM-003', 'ORD-104', D(2026, 6, 29), 'Studio Edge Arch.', 'Studio Edge LLP', 'Yes', 'Fenesta Windows', 'Aakash Infra Pvt Ltd', 915800, 'Yes', 0.04, '194H', 'NEFT-7009'),
        ('CM-004', 'ORD-105', D(2026, 7, 16), 'Ar. Rohan Tiwari', 'Tiwari Interiors', 'Yes', 'Sleek Kitchen', 'Dr. Aparna Srivastava', 476000, 'Yes', 0.05, '194H', 'NEFT-7058'),
        ('CM-005', 'ORD-106', D(2026, 8, 2),  'Ar. Meera Kapoor', 'Kapoor Designs', 'Yes', 'Fenesta Windows', 'Amitabh & Jyoti Verma', 404000, 'Yes', 0.04, '194H', 'NEFT-8021'),
        ('CM-006', 'ORD-107', D(2026, 8, 22), 'Ar. Vikram Seth', 'Seth Architects', 'Yes', 'Fenesta Windows', 'Omaxe Heights Tower-B', 1077000, 'Yes', 0.04, '194H', 'NEFT-8066'),
        ('CM-007', 'ORD-109', D(2026, 9, 25), 'Studio Edge Arch.', 'Studio Edge LLP', 'Yes', 'Sleek Kitchen', 'Eldeco Greens Res.', 1203200, 'Yes', 0.05, '194H', 'NEFT-9089'),
        ('CM-008', 'ORD-110', D(2026, 10, 4), 'Ar. Kabir Verma', 'Verma Associates', 'No', 'Fenesta Windows', 'Pradeep & Sunita Dubey', 350800, 'Yes', 0.04, '194H', 'NEFT-A012'),
        ('CM-009', 'ORD-111', D(2026, 10, 22),'Ar. Rohan Tiwari', 'Tiwari Interiors', 'Yes', 'Sleek Kitchen', 'Kunal & Priya Bhatia', 546000, 'Yes', 0.05, '194H', ''),
        ('CM-010', 'ORD-112', D(2026, 11, 10),'Ar. Vikram Seth', 'Seth Architects', 'Yes', 'Fenesta Windows', 'Gomti Developers LLP', 811000, 'No', 0.04, '194H', ''),
        ('CM-011', 'ORD-114', D(2026, 11, 24),'Studio Edge Arch.', 'Studio Edge LLP', 'Yes', 'Fenesta Windows', 'Sushant Villas Club', 713000, 'No', 0.04, '194H', ''),
        ('CM-012', 'ORD-115', D(2026, 12, 8), 'Ar. Meera Kapoor', 'Kapoor Designs', 'Yes', 'Sleek Kitchen', 'Harsh & Ananya Pandey', 561000, 'No', 0.05, '194H', ''),
        ('CM-013', 'ORD-116', D(2026, 12, 15),'Ar. Kabir Verma', 'Verma Associates', 'No', 'Fenesta Windows', 'Vikramaditya Homes', 488800, 'No', 0.04, '194H', ''),
        ('CM-014', 'ORD-117', D(2026, 12, 18),'Ar. Rohan Tiwari', 'Tiwari Interiors', 'Yes', 'Sleek Kitchen', 'Deepak & Nidhi Shukla', 468400, 'No', 0.05, '194H', ''),
    ]
    # Note Ar. Kabir Verma has PAN='No' -> AUTO 20% TDS triggered!
    for i, ar in enumerate(ac_rows, start=11):
        cid, oid, dt_, aname, firm, pan, br, cli, netord, realz, cpct, tsec, ref = ar
        ws.cell(row=i, column=1, value=cid); ws.cell(row=i, column=2, value=oid); ws.cell(row=i, column=3, value=dt_)
        ws.cell(row=i, column=4, value=aname); ws.cell(row=i, column=5, value=firm); ws.cell(row=i, column=6, value=pan)
        ws.cell(row=i, column=7, value=br); ws.cell(row=i, column=8, value=cli); ws.cell(row=i, column=9, value=netord)
        ws.cell(row=i, column=10, value=realz); ws.cell(row=i, column=11, value=cpct)
        ws.cell(row=i, column=12, value=f'=ROUND(I{i}*K{i},0)')
        ws.cell(row=i, column=13, value=tsec)
        ws.cell(row=i, column=14, value=f'=ROUND(L{i}*IF(F{i}="No",Settings_Lists!$C$24,IFERROR(VLOOKUP(M{i},Settings_Lists!$A$18:$C$23,3,FALSE),0)),0)')
        ws.cell(row=i, column=15, value=f'=L{i}-N{i}')
        ws.cell(row=i, column=16, value=f'=IF(Q{i}<>"","PAID",IF(J{i}="No","HOLD - CLIENT UNPAID","DUE FOR PAYOUT"))')
        ws.cell(row=i, column=17, value=ref)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 18):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 12, 15, 16)), color=P['text'])
            if ci == 3:
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci == 11:
                c.number_format = FMT_PCT; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (9, 12, 14, 15):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 2, 6, 7, 10, 13, 16, 17):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18.5

    add_status_cf(ws, 'P11:P24', green_words=('PAID',), amber_words=('DUE FOR PAYOUT',), blue_words=('HOLD - CLIENT UNPAID',))
    add_status_cf(ws, 'F11:F24', green_words=('Yes',), red_words=('No',))
    ws.freeze_panes = 'E11'

    # =========================================================================
    # 9. VENDORS & PRINCIPALS DIRECTORY (Auto-aggregated balances)
    # =========================================================================
    ws = wb['Vendors']
    setup_sheet(ws, P, tab_color='475569', show_grid=True)
    add_banner(ws, P, 15,
               "SEMBLANCE — PRINCIPALS, HARDWARE VENDORS & SERVICE PARTNERS DIRECTORY",
               "Auto-aggregated billed, paid, credits/rebates, net payable & GSTR-2B alerts • MSME & PAN compliance checks • SAMPLE DATA",
               back_to_dash=True)

    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 24
    add_kpi_card(ws, 4, 1, 3, "Partners / Vendors", "=COUNTA(A11:A18)", P, FMT_INT)
    add_kpi_card(ws, 4, 4, 6, "Total Billed (Purchases)", "=SUM(I11:I18)", P, FMT_INR_CUR)
    add_kpi_card(ws, 4, 7, 9, "Total Paid", "=SUM(J11:J18)", P, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 4, 10, 12, "Credits / Rebates", "=SUM(K11:K18)", P, FMT_INR_CUR, accent_color='7C3AED')
    add_kpi_card(ws, 4, 13, 15, "Net Balance Payable", "=SUM(L11:L18)", P, FMT_INR_CUR, accent_color='DC2626')
    ws.row_dimensions[6].height = 7

    add_inline_search_bar(ws, 7, 3, 15, 11, 18, ['A', 'B', 'C', 'D', 'E', 'O'], 'A', 'L', P)
    ws.row_dimensions[8].height = 6
    add_section_header(ws, 9, 1, 15, "  VENDOR & PRINCIPAL MASTER LEDGER SUMMARY", P)

    vn_hdrs = ['Vendor ID', 'Partner / Vendor Name', 'Type', 'State', 'GSTIN', 'MSME?', 'Credit Days',
               'Contact / Portal', 'Total Billed (₹)', 'Total Paid (₹)', 'Credits/Claims (₹)',
               'Net Payable (₹)', 'Overdue', '2B Mismatch', 'Compliance Flag']
    vn_widths = [10, 24, 13, 15, 16.5, 6.5, 8.5, 19, 13, 13, 12.5, 13, 8, 9, 16]
    add_excel_table(ws, 'tbl_SM_Vendors', 'A10:O18', 10, vn_hdrs, P, col_widths=vn_widths)

    v_list = [
        ('SV-001', 'Asian Paints - Sleek', 'Principal', 'Maharashtra (27)', '27AAACA3622K1Z1', 'No', 30, 'Dealer Portal / SOA'),
        ('SV-002', 'DCM Shriram - Fenesta', 'Principal', 'Rajasthan (08)', '08AAACD1199L1Z2', 'No', 30, 'Fenesta DMS / SOA'),
        ('SV-003', 'Hafele Hardware Dist.', 'Hardware', 'Uttar Pradesh (09)', '09AAACH5544M1Z3', 'Yes', 30, 'Lucknow Depot'),
        ('SV-004', 'Ebco Fittings LKO', 'Hardware', 'Uttar Pradesh (09)', '09AAACE8822N1Z4', 'Yes', 30, 'Alambagh Hub'),
        ('SV-005', 'Shakti Sealants & Glass', 'Hardware', 'Uttar Pradesh (09)', '09AAACS9911P1Z5', 'Yes', 30, 'Transport Nagar'),
        ('SV-006', 'Awadh Roadways', 'Transporter', 'Uttar Pradesh (09)', '09AAACA4477Q1Z6', 'Yes', 15, 'LR / Freight Desk'),
        ('SV-007', 'Modular Fit Team LKO', 'Installer', 'Uttar Pradesh (09)', 'Unregistered', 'No', 10, 'Kitchen Fitment Lead'),
        ('SV-008', 'Window Fitters Team', 'Installer', 'Uttar Pradesh (09)', 'Unregistered', 'No', 10, 'uPVC Fitment Lead'),
    ]
    for i, vn in enumerate(v_list, start=11):
        for ci, val in enumerate(vn, 1):
            ws.cell(row=i, column=ci, value=val)
        ws.cell(row=i, column=9, value=f'=SUMIFS(Purchases!$R$11:$R$28,Purchases!$D$11:$D$28,B{i})')
        ws.cell(row=i, column=10, value=f'=SUMIFS(Purchases!$U$11:$U$28,Purchases!$D$11:$D$28,B{i})')
        ws.cell(row=i, column=11, value=f'=SUMIFS(Principals_Rebate!$G$12:$G$23,Principals_Rebate!$C$12:$C$23,B{i})')
        ws.cell(row=i, column=12, value=f'=I{i}-J{i}-K{i}')
        ws.cell(row=i, column=13, value=f'=COUNTIFS(Purchases!$D$11:$D$28,B{i},Purchases!$W$11:$W$28,"Overdue")')
        ws.cell(row=i, column=14, value=f'=COUNTIFS(Purchases!$D$11:$D$28,B{i},Purchases!$T$11:$T$28,"Mismatch")')
        ws.cell(row=i, column=15, value=f'=IF(N{i}>0,"GSTR-2B ACTION",IF(AND(F{i}="Yes",M{i}>0),"MSME 43B(h) RISK",IF(M{i}>0,"OVERDUE PAYABLE","OK")))')
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 16):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 12, 15)), color=P['text'])
            if ci in (9, 10, 11, 12):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 6, 7, 13, 14, 15):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 19
    add_status_cf(ws, 'O11:O18', green_words=('OK',), amber_words=('OVERDUE PAYABLE',), red_words=('GSTR-2B ACTION', 'MSME 43B(h) RISK'))
    ws.freeze_panes = 'C11'

    # =========================================================================
    # 10. CASH & BANK STATEMENT + AUTOMATED BRS (26 Entries)
    # =========================================================================
    ws = wb['Cash_Bank']
    setup_sheet(ws, P, tab_color='0F766E', show_grid=True, fit_height=1)
    add_banner(ws, P, 17,
               "SEMBLANCE — CASH FLOW, BANK STATEMENT & AUTOMATED BRS",
               "Axis Showroom A/c, POS/UPI Settlement A/c & Showroom Petty Cash • Automated Book vs Bank Reconciliation • SAMPLE DATA",
               back_to_dash=True)

    add_section_header(ws, 4, 1, 17, "  AUTOMATED BANK RECONCILIATION STATEMENT (BRS) BY ACCOUNT", P, '0E7490')
    for c1, c2, h in [(1, 3, 'Account'), (4, 5, 'Opening Bal'), (6, 7, 'Inflows'), (8, 9, 'Outflows'),
                      (10, 11, 'Book Closing'), (12, 13, 'Unreconciled Net'), (14, 14, 'Bank Stmt Bal'), (15, 15, 'BRS Diff'), (16, 17, 'BRS Status')]:
        if c2 > c1:
            ws.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        ws.cell(row=5, column=c1, value=h)
        style_range(ws, c1, 5, c2, 5, fill=make_fill(P['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    for ri, (an, op) in enumerate([('Axis Showroom - 9104', 850000), ('POS/UPI Settlement', 140000), ('Showroom Petty Cash', 35000)], start=6):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=3)
        ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=5)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=7)
        ws.merge_cells(start_row=ri, start_column=8, end_row=ri, end_column=9)
        ws.merge_cells(start_row=ri, start_column=10, end_row=ri, end_column=11)
        ws.merge_cells(start_row=ri, start_column=12, end_row=ri, end_column=13)
        ws.merge_cells(start_row=ri, start_column=16, end_row=ri, end_column=17)
        ws.cell(row=ri, column=1, value=an); ws.cell(row=ri, column=4, value=op)
        ws.cell(row=ri, column=6, value=f'=SUMIFS($J$13:$J$38,$D$13:$D$38,A{ri})')
        ws.cell(row=ri, column=8, value=f'=SUMIFS($K$13:$K$38,$D$13:$D$38,A{ri})')
        ws.cell(row=ri, column=10, value=f'=D{ri}+F{ri}-H{ri}')
        ws.cell(row=ri, column=12, value=f'=SUMIFS($K$13:$K$38,$D$13:$D$38,A{ri},$O$13:$O$38,"<>Reconciled")-SUMIFS($J$13:$J$38,$D$13:$D$38,A{ri},$O$13:$O$38,"<>Reconciled")')
        ws.cell(row=ri, column=14, value=f'=D{ri}+SUMIFS($N$13:$N$38,$D$13:$D$38,A{ri},$E$13:$E$38,"Receipt")-SUMIFS($N$13:$N$38,$D$13:$D$38,A{ri},$E$13:$E$38,"Payment")-SUMIFS($N$13:$N$38,$D$13:$D$38,A{ri},$E$13:$E$38,"Contra Out")+SUMIFS($N$13:$N$38,$D$13:$D$38,A{ri},$E$13:$E$38,"Contra In")')
        ws.cell(row=ri, column=15, value=f'=ROUND(J{ri}+L{ri}-N{ri},0)')
        ws.cell(row=ri, column=16, value=f'=IF(O{ri}=0,IF(L{ri}=0,"Reconciled","Pending Clearance"),"Variance")')
        style_range(ws, 1, ri, 17, ri, fill=make_fill('FFFFFF' if ri % 2 == 0 else P['stripe']),
                    font=make_font(8.5, color=P['text']), border=make_border(all_color=P['border']))
        ws.cell(row=ri, column=1).font = make_font(8.5, bold=True, color=P['primary'])
        for col_n in (4, 6, 8, 10, 12, 14, 15):
            cc = ws.cell(row=ri, column=col_n); cc.number_format = FMT_INR_CUR; cc.alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(row=ri, column=16).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 19

    ws.merge_cells('A9:C9'); ws.merge_cells('D9:E9'); ws.merge_cells('F9:G9'); ws.merge_cells('H9:I9')
    ws.merge_cells('J9:K9'); ws.merge_cells('L9:M9'); ws.merge_cells('P9:Q9')
    ws.cell(row=9, column=1, value='CONSOLIDATED CASH + BANK')
    for col_n in (4, 6, 8, 10, 12, 14, 15):
        cl = get_column_letter(col_n)
        ws.cell(row=9, column=col_n, value=f'=SUM({cl}6:{cl}8)').number_format = FMT_INR_CUR
    ws.cell(row=9, column=16, value='=IF(O9=0,"Reconciled","Check Diff")')
    style_range(ws, 1, 9, 17, 9, fill=make_fill(P['soft_bg']), font=make_font(8.5, bold=True, color=P['primary']),
                alignment=Alignment(horizontal='right', vertical='center'), border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=9, column=1).alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.cell(row=9, column=16).alignment = Alignment(horizontal='center', vertical='center')
    add_status_cf(ws, 'P6:Q9', green_words=('Reconciled',), amber_words=('Pending Clearance',), red_words=('Variance', 'Check Diff'))

    add_inline_search_bar(ws, 10, 3, 17, 13, 38, ['A', 'D', 'E', 'F', 'G', 'H', 'O'], 'A', 'J', P)
    add_section_header(ws, 11, 1, 17, "  SHOWROOM CASH FLOW & BANK STATEMENT LEDGER", P)

    cb_hdrs = ['Txn ID', 'Date', 'Month', 'Account', 'Txn Type', 'Brand / Head', 'Party / Description',
               'UTR / Ref', 'Mode', 'Inflow (₹)', 'Outflow (₹)', 'Running Bal (₹)', 'Bank Date',
               'Cleared Amt (₹)', 'BRS Status', 'Tally Vch', 'Remarks']
    cb_widths = [9.5, 11, 8, 20, 10.5, 14.5, 25, 13, 10, 12, 12, 13, 11, 12, 14.5, 11, 16]
    add_excel_table(ws, 'tbl_SM_CashBank', 'A12:Q38', 12, cb_hdrs, P, col_widths=cb_widths)

    cb_rows = [
        ('STX-01', D(2026, 4, 4),  'Axis Showroom - 9104', 'Payment', 'Showroom Rent', 'Hazratganj Realty - Apr Rent', 'NEFT-A0404', 'NEFT/RTGS', 0, 129800, D(2026, 4, 4), 129800, 'Payment', ''),
        ('STX-02', D(2026, 4, 12), 'POS/UPI Settlement',   'Receipt', 'Sleek Kitchen', 'Sanjay Khanna Advance ORD-101', 'UPI-41208', 'UPI', 210000, 0, D(2026, 4, 12), 210000, 'Receipt', 'SM-ADV'),
        ('STX-03', D(2026, 4, 22), 'Axis Showroom - 9104', 'Receipt', 'Fenesta Windows', 'Shalimar Builders Adv ORD-102', 'RTGS-42211', 'NEFT/RTGS', 300000, 0, D(2026, 4, 22), 300000, 'Receipt', ''),
        ('STX-04', D(2026, 4, 29), 'Axis Showroom - 9104', 'Payment', 'Factory/Payroll', 'Asian Paints + Staff Payroll', 'NEFT-42908', 'NEFT/RTGS', 0, 709700, D(2026, 4, 29), 709700, 'Payment', ''),
        ('STX-05', D(2026, 5, 10), 'Axis Showroom - 9104', 'Receipt', 'Sleek Kitchen', 'ORD-101 Bal + ORD-103 Adv', 'RTGS-51009', 'NEFT/RTGS', 775826, 0, D(2026, 5, 10), 775826, 'Receipt', ''),
        ('STX-06', D(2026, 5, 18), 'Axis Showroom - 9104', 'Receipt', 'Fenesta Windows', 'ORD-102 Pre-Dispatch + ORD-104 Adv', 'RTGS-51822', 'NEFT/RTGS', 979150, 0, D(2026, 5, 18), 979150, 'Receipt', ''),
        ('STX-07', D(2026, 5, 29), 'Axis Showroom - 9104', 'Payment', 'Factory/Payroll', 'Fenesta + Rent + May Payroll', 'BATCH-529', 'NEFT/RTGS', 0, 1055525, D(2026, 5, 29), 1055525, 'Payment', ''),
        ('STX-08', D(2026, 6, 12), 'Axis Showroom - 9104', 'Receipt', 'Sleek Kitchen', 'ORD-103 Bal + ORD-105 Adv', 'RTGS-61201', 'NEFT/RTGS', 827364, 0, D(2026, 6, 12), 827364, 'Receipt', ''),
        ('STX-09', D(2026, 6, 20), 'POS/UPI Settlement',   'Receipt', 'Hardware', 'Showroom Counter Sales', 'POS-62019', 'Card/POS', 106495, 0, D(2026, 6, 20), 106495, 'Receipt', 'SM/005'),
        ('STX-10', D(2026, 6, 25), 'Axis Showroom - 9104', 'Receipt', 'Fenesta Windows', 'ORD-104 Pre-Disp + ORD-106 Adv', 'RTGS-62511', 'NEFT/RTGS', 870688, 0, D(2026, 6, 25), 870688, 'Receipt', ''),
        ('STX-11', D(2026, 6, 29), 'Axis Showroom - 9104', 'Payment', 'Factory/Ops', 'Sleek/Hafele/Fenesta/Rent/Inst', 'BATCH-629', 'NEFT/RTGS', 0, 1834400, D(2026, 6, 29), 1834400, 'Payment', ''),
        ('STX-12', D(2026, 7, 15), 'Axis Showroom - 9104', 'Receipt', 'Sleek & Fenesta', 'ORD-105/106/107 Collections', 'RTGS-71504', 'NEFT/RTGS', 1148600, 0, D(2026, 7, 15), 1148600, 'Receipt', ''),
        ('STX-13', D(2026, 7, 29), 'Axis Showroom - 9104', 'Payment', 'Factory/Events', 'Sleek/Fenesta/Rent/Arch Meet', 'BATCH-729', 'NEFT/RTGS', 0, 922760, D(2026, 7, 29), 922760, 'Payment', ''),
        ('STX-14', D(2026, 8, 12), 'Axis Showroom - 9104', 'Receipt', 'Fenesta Windows', 'ORD-107 Bal + ORD-108/109 Adv', 'RTGS-81208', 'NEFT/RTGS', 1570260, 0, D(2026, 8, 12), 1570260, 'Receipt', ''),
        ('STX-15', D(2026, 8, 28), 'Axis Showroom - 9104', 'Receipt', 'Sleek & Hardware', 'ORD-108 Bal + HW-010', 'RTGS-82803', 'NEFT/RTGS', 694160, 0, D(2026, 8, 28), 694160, 'Receipt', ''),
        ('STX-16', D(2026, 8, 30), 'Axis Showroom - 9104', 'Payment', 'Factory/Payroll', 'Fenesta/Sleek/Ebco/Aug Payroll', 'BATCH-830', 'NEFT/RTGS', 0, 2006660, D(2026, 8, 30), 2006660, 'Payment', ''),
        ('STX-17', D(2026, 9, 10), 'Axis Showroom - 9104', 'Receipt', 'Sleek Kitchen', 'ORD-109 Pre-Disp + ORD-111 Adv', 'RTGS-91015', 'NEFT/RTGS', 1139496, 0, D(2026, 9, 10), 1139496, 'Receipt', ''),
        ('STX-18', D(2026, 9, 25), 'Axis Showroom - 9104', 'Receipt', 'Fenesta Windows', 'ORD-110 Full + ORD-112 Adv', 'RTGS-92507', 'NEFT/RTGS', 713944, 0, D(2026, 9, 25), 713944, 'Receipt', ''),
        ('STX-19', D(2026, 9, 30), 'Axis Showroom - 9104', 'Payment', 'Factory/Ops', 'Sleek/Display/Rent/Comm', 'BATCH-930', 'NEFT/RTGS', 0, 1229480, D(2026, 9, 30), 1229480, 'Payment', ''),
        ('STX-20', D(2026, 10, 19),'Axis Showroom - 9104', 'Receipt', 'Sleek & Fenesta', 'ORD-111/112/113/114 Collect.', 'RTGS-A1019', 'NEFT/RTGS', 1484280, 0, D(2026, 10, 19), 1484280, 'Receipt', ''),
        ('STX-21', D(2026, 10, 29),'Axis Showroom - 9104', 'Payment', 'Factory/Mktg', 'Fenesta/Sleek/Rent/Diwali Ads', 'BATCH-A29', 'NEFT/RTGS', 0, 1145020, D(2026, 10, 29), 1145020, 'Payment', ''),
        ('STX-22', D(2026, 11, 22),'Axis Showroom - 9104', 'Receipt', 'Sleek & Fenesta', 'ORD-113/114/115/116/HW-017', 'RTGS-B1122', 'NEFT/RTGS', 1396922, 0, D(2026, 11, 22), 1396922, 'Receipt', ''),
        ('STX-23', D(2026, 11, 29),'Axis Showroom - 9104', 'Payment', 'Factory/Rent', 'Sleek/Fenesta Part + Rent/CRM', 'BATCH-B29', 'NEFT/RTGS', 0, 717560, D(2026, 11, 29), 717560, 'Payment', ''),
        ('STX-24', D(2026, 12, 10),'Showroom Petty Cash',  'Payment', 'Petty Cash', 'Showroom imprest Q2-Q3', 'CSH-531', 'Cash', 0, 18400, D(2026, 12, 10), 18400, 'Payment', 'Voucher pend.'),
        ('STX-25', D(2026, 12, 16),'POS/UPI Settlement',   'Receipt', 'Sleek & Fenesta', 'ORD-117/118 Adv + Pre-Disp', 'UPI-C1216', 'UPI', 435000, 0, '', 0, 'Receipt', 'T+1 Pending'),
        ('STX-26', D(2026, 12, 20),'Axis Showroom - 9104', 'Receipt', 'Fenesta & Inst', 'Delhi Supply + Install', 'NEFT-C1220', 'NEFT/RTGS', 300000, 0, D(2026, 12, 20), 300000, 'Receipt', ''),
    ]
    for i, cb in enumerate(cb_rows, start=13):
        tid, dt_, acct, ttyp, br, desc, ref, mode, infl, outf, bdt, clamt, tvt, rem = cb
        ws.cell(row=i, column=1, value=tid); ws.cell(row=i, column=2, value=dt_)
        ws.cell(row=i, column=3, value=f'=TEXT(B{i},"mmm-yy")')
        ws.cell(row=i, column=4, value=acct); ws.cell(row=i, column=5, value=ttyp)
        ws.cell(row=i, column=6, value=br); ws.cell(row=i, column=7, value=desc)
        ws.cell(row=i, column=8, value=ref); ws.cell(row=i, column=9, value=mode)
        ws.cell(row=i, column=10, value=infl); ws.cell(row=i, column=11, value=outf)
        ws.cell(row=i, column=12, value=f'=SUM($D$6:$D$8)+SUM($J$13:J{i})-SUM($K$13:K{i})')
        ws.cell(row=i, column=13, value=bdt); ws.cell(row=i, column=14, value=clamt)
        ws.cell(row=i, column=15, value=f'=IF(M{i}="","Pending Clearance",IF(ROUND(N{i}-(J{i}+K{i}),0)=0,"Reconciled","Variance"))')
        ws.cell(row=i, column=16, value=tvt); ws.cell(row=i, column=17, value=rem)
        bg = make_fill('FFFFFF' if i % 2 == 1 else P['stripe'])
        for ci in range(1, 18):
            c = ws.cell(row=i, column=ci)
            c.fill = bg; c.border = make_border(all_color='E2E8F0')
            c.font = make_font(8.5, bold=(ci in (1, 12, 15)), color=P['text'])
            if ci in (2, 13):
                c.number_format = FMT_DATE; c.alignment = Alignment(horizontal='center', vertical='center')
            elif ci in (10, 11, 12, 14):
                c.number_format = FMT_INR_NUM; c.alignment = Alignment(horizontal='right', vertical='center')
            elif ci in (1, 3, 5, 6, 9, 15, 16):
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[i].height = 18
    add_status_cf(ws, 'O13:O38', green_words=('Reconciled',), amber_words=('Pending Clearance',), red_words=('Variance',))
    ws.freeze_panes = 'E13'

    add_section_header(ws, 40, 1, 5, "  MONTHLY CASH FLOW SUMMARY", P)
    for ci, h in enumerate(['Month', 'Inflows', 'Outflows', 'Net Flow', 'Cumul. Bal'], 1):
        c = ws.cell(row=41, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for idx, m in enumerate(MONTHS, start=42):
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS($J$13:$J$38,$C$13:$C$38,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS($K$13:$K$38,$C$13:$C$38,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=B{idx}-C{idx}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=(f'=SUM($D$6:$D$8)+D{idx}' if idx == 42 else f'=E{idx-1}+D{idx}')).number_format = FMT_INR_NUM
        style_range(ws, 1, idx, 5, idx, fill=make_fill('FFFFFF' if idx % 2 == 0 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[idx].height = 17.5
    ws.add_chart(style_bar_chart("Monthly Showroom Inflow vs Outflow (₹)", ws, 2, 3, 41, 50, 1, P,
                                 width=18.5, height=8.5, colors=['0E7490', 'DC2626']), 'G40')

    # =========================================================================
    # 11. GST & TDS COMPLIANCE HUB
    # =========================================================================
    ws = wb['GST_TDS_Compliance']
    setup_sheet(ws, P, tab_color='1E3A8A', show_grid=True, fit_height=1)
    add_banner(ws, P, 13,
               "SEMBLANCE — GST (GSTR-1 / 3B / 2B ITC / HSN) & TDS (194H / 194C / 26Q) COMPLIANCE",
               "Auto-linked to Sales_Billing, Purchases, Expense_PettyCash & Architect_Comm • FY 2026-27 • SAMPLE DATA",
               back_to_dash=True)

    add_section_header(ws, 4, 1, 13, "  1. MONTHLY GSTR-1 OUTPUT TAX, GSTR-2B ITC & GSTR-3B NET LIABILITY (₹)", P)
    for ci, (h, w) in enumerate(zip(
        ['Month', 'Taxable Sales', 'CGST', 'SGST', 'IGST', 'Output GST',
         'Pur. ITC (2B)', 'Expense ITC', 'Total ITC', 'Net GST Pay', 'GSTR-1 Due', 'GSTR-3B Due', 'Status'],
        [9.5, 13, 11, 11, 11, 12.5, 13, 11, 12, 12.5, 11, 11, 11.5]
    ), 1):
        c = ws.cell(row=5, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.2, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[5].height = 25

    dd_list = [
        (D(2026, 5, 11), D(2026, 5, 20), 'Filed'), (D(2026, 6, 11), D(2026, 6, 20), 'Filed'),
        (D(2026, 7, 11), D(2026, 7, 20), 'Filed'), (D(2026, 8, 11), D(2026, 8, 20), 'Filed'),
        (D(2026, 9, 11), D(2026, 9, 20), 'Filed'), (D(2026, 10, 11), D(2026, 10, 20), 'Filed'),
        (D(2026, 11, 11), D(2026, 11, 20), 'Filed'), (D(2026, 12, 11), D(2026, 12, 20), 'Filed'),
        (D(2027, 1, 11), D(2027, 1, 20), 'Upcoming'),
    ]
    for idx, m in enumerate(MONTHS, start=6):
        d1, d3, sts = dd_list[idx - 6]
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$C$11:$C$30,A{idx})')
        ws.cell(row=idx, column=3, value=f'=SUMIFS(Sales_Billing!$Q$11:$Q$30,Sales_Billing!$C$11:$C$30,A{idx})')
        ws.cell(row=idx, column=4, value=f'=SUMIFS(Sales_Billing!$R$11:$R$30,Sales_Billing!$C$11:$C$30,A{idx})')
        ws.cell(row=idx, column=5, value=f'=SUMIFS(Sales_Billing!$S$11:$S$30,Sales_Billing!$C$11:$C$30,A{idx})')
        ws.cell(row=idx, column=6, value=f'=SUM(C{idx}:E{idx})')
        ws.cell(row=idx, column=7, value=f'=SUMIFS(Purchases!$Q$11:$Q$28,Purchases!$C$11:$C$28,A{idx},Purchases!$T$11:$T$28,"Matched")')
        ws.cell(row=idx, column=8, value=f'=SUMIFS(Expense_PettyCash!$H$11:$H$30,Expense_PettyCash!$C$11:$C$30,A{idx},Expense_PettyCash!$L$11:$L$30,"Yes")')
        ws.cell(row=idx, column=9, value=f'=G{idx}+H{idx}')
        ws.cell(row=idx, column=10, value=f'=MAX(0,F{idx}-I{idx})')
        ws.cell(row=idx, column=11, value=d1); ws.cell(row=idx, column=12, value=d3); ws.cell(row=idx, column=13, value=sts)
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
                alignment=Alignment(horizontal='right', vertical='center'), border=Border(top=med_side(P['primary']), bottom=double_side(P['primary'])))
    ws.cell(row=15, column=1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=15, column=13).alignment = Alignment(horizontal='center', vertical='center')
    add_status_cf(ws, 'M6:M14', green_words=('Filed',), amber_words=('Upcoming',))

    # GSTR-2B Recon & HSN Summary
    ws.row_dimensions[16].height = 8
    add_section_header(ws, 17, 1, 5, "  2. GSTR-2B VS PURCHASE ITC RECON", P, '0E7490')
    for ci, h in enumerate(['Status', 'Bills', 'Taxable (₹)', 'GST (₹)', 'Action'], 1):
        c = ws.cell(row=18, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, (st, act) in enumerate([('Matched', 'Eligible in 3B'), ('Mismatch', 'Follow up DMS'), ('Pending', 'Wait next 2B')], start=19):
        ws.cell(row=ri, column=1, value=st)
        ws.cell(row=ri, column=2, value=f'=COUNTIF(Purchases!$T$11:$T$28,A{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=3, value=f'=SUMIFS(Purchases!$L$11:$L$28,Purchases!$T$11:$T$28,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=4, value=f'=SUMIFS(Purchases!$Q$11:$Q$28,Purchases!$T$11:$T$28,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=5, value=act)
        style_range(ws, 1, ri, 5, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[ri].height = 18
    add_status_cf(ws, 'A19:A21', green_words=('Matched',), amber_words=('Pending',), red_words=('Mismatch',))

    add_section_header(ws, 17, 7, 13, "  3. GSTR-1 HSN / SAC SUMMARY (Sleek, Fenesta, Hardware)", P, P['accent'])
    for off, h in enumerate(['HSN/SAC', 'Inv', 'Taxable (₹)', 'CGST', 'SGST', 'IGST', 'Total GST'], 7):
        c = ws.cell(row=18, column=off, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.2, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, hsn in enumerate(['9403', '3920', '3925', '7610', '8302', '9954'], start=19):
        ws.cell(row=ri, column=7, value=hsn)
        ws.cell(row=ri, column=8, value=f'=COUNTIF(Sales_Billing!$K$11:$K$30,G{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=9, value=f'=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$K$11:$K$30,G{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=10, value=f'=SUMIFS(Sales_Billing!$Q$11:$Q$30,Sales_Billing!$K$11:$K$30,G{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=11, value=f'=SUMIFS(Sales_Billing!$R$11:$R$30,Sales_Billing!$K$11:$K$30,G{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=12, value=f'=SUMIFS(Sales_Billing!$S$11:$S$30,Sales_Billing!$K$11:$K$30,G{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=13, value=f'=SUM(J{ri}:L{ri})').number_format = FMT_INR_NUM
        style_range(ws, 7, ri, 13, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[ri].height = 17.5

    # TDS Sec 194H Summary (Architect Commissions)
    add_section_header(ws, 23, 1, 5, "  4. ARCHITECT TDS (SEC 194H) & QUARTERLY 26Q", P)
    for ci, h in enumerate(['Quarter', 'Gross Comm', 'TDS Deducted', '26Q Due', 'Status'], 1):
        c = ws.cell(row=24, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(8.2, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for ri, (q, d1, d2, due, sts) in enumerate([
        ('Q1 FY26-27', D(2026, 4, 1), D(2026, 6, 30), D(2026, 7, 31), 'Filed'),
        ('Q2 FY26-27', D(2026, 7, 1), D(2026, 9, 30), D(2026, 10, 31), 'Filed'),
        ('Q3 FY26-27', D(2026, 10, 1), D(2026, 12, 31), D(2027, 1, 31), 'Pending'),
    ], start=25):
        ws.cell(row=ri, column=1, value=q)
        ws.cell(row=ri, column=2, value=f'=SUMIFS(Architect_Comm!$L$11:$L$24,Architect_Comm!$C$11:$C$24,">="&DATE({d1.year},{d1.month},{d1.day}),Architect_Comm!$C$11:$C$24,"<="&DATE({d2.year},{d2.month},{d2.day}))').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=3, value=f'=SUMIFS(Architect_Comm!$N$11:$N$24,Architect_Comm!$C$11:$C$24,">="&DATE({d1.year},{d1.month},{d1.day}),Architect_Comm!$C$11:$C$24,"<="&DATE({d2.year},{d2.month},{d2.day}))').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=4, value=due).number_format = FMT_DATE
        ws.cell(row=ri, column=5, value=sts)
        style_range(ws, 1, ri, 5, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[ri].height = 18
    add_status_cf(ws, 'E25:E27', green_words=('Filed',), amber_words=('Pending',))

    for ci, h in enumerate(['Month', 'Output GST', 'Total ITC', 'Net Cash GST'], 1):
        ws.cell(row=29, column=ci, value=h); ws.cell(row=29, column=ci).fill = make_fill(P['primary']); ws.cell(row=29, column=ci).font = make_font(8, bold=True, color='FFFFFF')
    for ri in range(9):
        rr = 30 + ri; sr = 6 + ri
        ws.cell(row=rr, column=1, value=f'=A{sr}')
        ws.cell(row=rr, column=2, value=f'=F{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=3, value=f'=I{sr}').number_format = FMT_INR_NUM
        ws.cell(row=rr, column=4, value=f'=J{sr}').number_format = FMT_INR_NUM
        style_range(ws, 1, rr, 4, rr, font=make_font(8), border=make_border(all_color='E2E8F0'))
    ws.add_chart(style_bar_chart("Monthly Output GST vs ITC vs Net Cash Payable (₹)", ws, 2, 4, 29, 38, 1, P,
                                 width=21, height=8.5, colors=['0F2A44', '0E7490', 'DC2626']), 'F29')

    # =========================================================================
    # 12. DASHBOARD (Showroom Executive Summary — Sleek vs Fenesta vs Hardware!)
    # =========================================================================
    ws = wb['Dashboard']
    setup_sheet(ws, P, tab_color='0E7490', show_grid=False, landscape=True, fit_height=0)
    add_banner(ws, P, 16,
               "SEMBLANCE — SLEEK KITCHENS & FENESTA WINDOWS SHOWROOM COMMAND CENTER",
               "Executive Sales, Pre-Dispatch Gate, Margin & Principal Reconciliation Dashboard | Lucknow, U.P. • FY 2026-27 • SAMPLE DATA",
               as_of_formula='="As of: "&TEXT(Settings_Lists!$C$6,"dd-mmm-yyyy")', back_to_dash=False)
    for ci in range(1, 17):
        ws.column_dimensions[get_column_letter(ci)].width = 11.5

    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 25; ws.row_dimensions[6].height = 16
    add_kpi_card(ws, 4, 1, 4, "Total Order Book (Ex-GST)", "=SUM(Orders_Dispatch!K11:K28)", P, FMT_INR_CUR,
                 sub_formula='=COUNTA(Orders_Dispatch!A11:A28)&" Orders | "&COUNTIF(Orders_Dispatch!Q11:Q28,"HOLD*")&" On Dispatch Hold"', accent_color='0F2A44')
    add_kpi_card(ws, 4, 5, 8, "Invoiced Sales (Ex-GST)", "=SUM(Sales_Billing!O11:O30)", P, FMT_INR_CUR,
                 sub_formula='="incl. GST: ₹"&TEXT(SUM(Sales_Billing!U11:U30),"#,##0")', accent_color='0E7490')
    add_kpi_card(ws, 4, 9, 12, "Gross Margin (After Disc)", "=SUM(Sales_Billing!W11:W30)", P, FMT_INR_CUR,
                 sub_formula='="Margin %: "&TEXT(IFERROR(SUM(Sales_Billing!W11:W30)/SUM(Sales_Billing!O11:O30),0),"0.0%")', accent_color='166534')
    add_kpi_card(ws, 4, 13, 16, "Pending Customer Balance", "=SUM(Orders_Dispatch!U11:U28)", P, FMT_INR_CUR,
                 sub_formula='="Inv Overdue: "&COUNTIF(Sales_Billing!AB11:AB30,"Overdue")&" Bills"', accent_color='DC2626')

    ws.row_dimensions[7].height = 8; ws.row_dimensions[8].height = 15; ws.row_dimensions[9].height = 25; ws.row_dimensions[10].height = 16
    add_kpi_card(ws, 8, 1, 4, "Factory Purchases (incl GST)", "=SUM(Purchases!R11:R28)", P, FMT_INR_CUR,
                 sub_formula='="2B Mismatch: "&COUNTIF(Purchases!T11:T28,"Mismatch")&" | Pending: "&COUNTIF(Purchases!T11:T28,"Pending")', accent_color='4338CA')
    add_kpi_card(ws, 8, 5, 8, "Principal Claims / Rebates", "=SUM(Principals_Rebate!G12:G23)", P, FMT_INR_CUR,
                 sub_formula='="Pending/Var: ₹"&TEXT(SUM(Principals_Rebate!I12:I23),"#,##0")', accent_color='7C3AED')
    add_kpi_card(ws, 8, 9, 12, "Closing Cash + Bank", "=Cash_Bank!J9", P, FMT_INR_CUR,
                 sub_formula='="Bank Stmt: ₹"&TEXT(Cash_Bank!N9,"#,##0")&" | "&Cash_Bank!P9', accent_color='0284C7')
    add_kpi_card(ws, 8, 13, 16, "Arch. Comm Due + Stat Dues", "=SUMIFS(Architect_Comm!O11:O24,Architect_Comm!P11:P24,\"DUE FOR PAYOUT\")+GST_TDS_Compliance!J15", P, FMT_INR_CUR,
                 sub_formula='="Net GST: ₹"&TEXT(GST_TDS_Compliance!J15,"#,##0")&" | 194H TDS: ₹"&TEXT(SUM(Architect_Comm!N11:N24),"#,##0")', accent_color='BE123C')

    ws.row_dimensions[11].height = 9
    add_section_header(ws, 12, 1, 16, "  QUICK NAVIGATION — CLICK ANY SHOWROOM MODULE", P)
    for c1, c2, lbl, target, col_hex in [
        (1, 2, '🔍 Search & Filter', 'Search_Filter', '2563EB'),
        (3, 4, 'Cash & Bank + BRS', 'Cash_Bank', '0F766E'),
        (5, 6, 'Orders & Dispatch', 'Orders_Dispatch', '0E7490'),
        (7, 8, 'Sales & Margin', 'Sales_Billing', '059669'),
        (9, 10, 'Purchases & Stock', 'Purchases', '4338CA'),
        (11, 12, 'Showroom Expenses', 'Expense_PettyCash', 'D97706'),
        (13, 14, 'Principals & Rebate', 'Principals_Rebate', '7C3AED'),
        (15, 16, 'Arch Comm • GST/TDS', 'Architect_Comm', 'BE123C'),
    ]:
        ws.merge_cells(start_row=13, start_column=c1, end_row=13, end_column=c2)
        cell = ws.cell(row=13, column=c1, value=lbl); cell.hyperlink = f"#'{target}'!A1"
        style_range(ws, c1, 13, c2, 13, fill=make_fill(col_hex),
                    font=make_font(8.5, bold=True, color='FFFFFF', underline='none'),
                    alignment=Alignment(horizontal='center', vertical='center'),
                    border=make_border(all_color='FFFFFF'))
    ws.row_dimensions[13].height = 23; ws.row_dimensions[14].height = 8

    # Brand Split (Left 1..8) & Action Alerts (Right 10..16)
    add_section_header(ws, 15, 1, 8, "  BRAND PERFORMANCE — SLEEK vs FENESTA vs HARDWARE (Ex-GST)", P, '0E7490')
    for c1, c2, h in [(1, 2, 'Brand'), (3, 3, 'Inv'), (4, 5, 'Taxable Sales'), (6, 6, 'Factory Cost'), (7, 7, 'Margin ₹'), (8, 8, 'Margin %')]:
        if c2 > c1:
            ws.merge_cells(start_row=16, start_column=c1, end_row=16, end_column=c2)
        ws.cell(row=16, column=c1, value=h)
        style_range(ws, c1, 16, c2, 16, fill=make_fill(P['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    for ri, br in enumerate(['Sleek Kitchen', 'Fenesta Windows', 'Hardware'], start=17):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=2)
        ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=5)
        ws.cell(row=ri, column=1, value=br)
        ws.cell(row=ri, column=3, value=f'=COUNTIF(Sales_Billing!$I$11:$I$30,A{ri})').number_format = FMT_INT
        ws.cell(row=ri, column=4, value=f'=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$I$11:$I$30,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=6, value=f'=SUMIFS(Sales_Billing!$V$11:$V$30,Sales_Billing!$I$11:$I$30,A{ri})').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=7, value=f'=D{ri}-F{ri}').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=8, value=f'=IFERROR(G{ri}/D{ri},0)').number_format = FMT_PCT
        style_range(ws, 1, ri, 8, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[ri].height = 18.5
    # B2B vs B2C mini split (Rows 20..22)
    ws.row_dimensions[20].height = 6
    for ri, seg in enumerate(['B2B', 'B2C'], start=21):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=2)
        ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=5)
        ws.cell(row=ri, column=1, value=f'Segment: {seg}')
        ws.cell(row=ri, column=3, value=f'=COUNTIF(Sales_Billing!$F$11:$F$30,"{seg}")').number_format = FMT_INT
        ws.cell(row=ri, column=4, value=f'=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$F$11:$F$30,"{seg}")').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=6, value=f'=SUMIFS(Sales_Billing!$V$11:$V$30,Sales_Billing!$F$11:$F$30,"{seg}")').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=7, value=f'=D{ri}-F{ri}').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=8, value=f'=IFERROR(G{ri}/D{ri},0)').number_format = FMT_PCT
        style_range(ws, 1, ri, 8, ri, fill=make_fill(P['tint_bg']), font=make_font(8.5, bold=True, color=P['primary']), border=make_border(all_color=P['border']))
        ws.row_dimensions[ri].height = 18.5

    add_section_header(ws, 15, 10, 16, "  SHOWROOM ACTION ALERTS (Live Triggers)", P, '991B1B')
    for c1, c2, h in [(10, 13, 'Control Check'), (14, 14, 'Count'), (15, 16, 'Status')]:
        if c2 > c1:
            ws.merge_cells(start_row=16, start_column=c1, end_row=16, end_column=c2)
        ws.cell(row=16, column=c1, value=h)
        style_range(ws, c1, 16, c2, 16, fill=make_fill(P['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'))
    for ri, (lbl, fm) in enumerate([
        ('Orders Held (Pre-Dispatch <90%)', '=COUNTIF(Orders_Dispatch!Q11:Q28,"HOLD*")'),
        ('Pending Installations', '=COUNTIF(Orders_Dispatch!V11:V28,"INSTALL PENDING")'),
        ('Principal Claim Var / Pending', '=COUNTIF(Principals_Rebate!L12:L23,"<>RECONCILED")'),
        ('GSTR-2B Mismatches', '=COUNTIF(Purchases!T11:T28,"Mismatch")'),
        ('Low Stock / Reorder SKUs', '=COUNTIF(Inventory!M11:M22,"LOW STOCK")+COUNTIF(Inventory!M11:M22,"REORDER")'),
        ('Architects Missing PAN (20% TDS)', '=COUNTIF(Architect_Comm!F11:F24,"No")'),
    ], start=17):
        ws.merge_cells(start_row=ri, start_column=10, end_row=ri, end_column=13)
        ws.merge_cells(start_row=ri, start_column=15, end_row=ri, end_column=16)
        ws.cell(row=ri, column=10, value=lbl)
        ws.cell(row=ri, column=14, value=fm).number_format = FMT_INT
        ws.cell(row=ri, column=15, value=f'=IF(N{ri}=0,"OK","ACTION REQ")')
        style_range(ws, 10, ri, 16, ri, fill=make_fill('FFFFFF' if ri % 2 == 1 else P['stripe']),
                    font=make_font(8.5), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=14).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=14).font = make_font(9, bold=True, color=P['primary'])
        ws.cell(row=ri, column=15).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 18
    add_status_cf(ws, 'O17:P22', green_words=('OK',), red_words=('ACTION REQ',))

    # Monthly Data Table (Rows 56..66) for Dashboard Charts
    add_section_header(ws, 56, 1, 7, "  MONTHLY SHOWROOM TREND DATA (Chart Source — Live SUMIFS)", P)
    for ci, h in enumerate(['Month', 'Sales (Ex-GST)', 'Purchases', 'Collections', 'Expenses', 'Net Cash Flow', 'Cash Bal'], 1):
        c = ws.cell(row=57, column=ci, value=h)
        c.fill = make_fill(P['primary']); c.font = make_font(7.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for idx, m in enumerate(MONTHS, start=58):
        ws.cell(row=idx, column=1, value=m)
        ws.cell(row=idx, column=2, value=f'=SUMIFS(Sales_Billing!$O$11:$O$30,Sales_Billing!$C$11:$C$30,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=3, value=f'=SUMIFS(Purchases!$L$11:$L$28,Purchases!$C$11:$C$28,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=4, value=f'=SUMIFS(Cash_Bank!$J$13:$J$38,Cash_Bank!$C$13:$C$38,A{idx},Cash_Bank!$E$13:$E$38,"Receipt")').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=5, value=f'=SUMIFS(Expense_PettyCash!$G$11:$G$30,Expense_PettyCash!$C$11:$C$30,A{idx})').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=6, value=f'=Cash_Bank!D{idx-16}').number_format = FMT_INR_NUM
        ws.cell(row=idx, column=7, value=f'=Cash_Bank!E{idx-16}').number_format = FMT_INR_NUM
        style_range(ws, 1, idx, 7, idx, font=make_font(8), border=make_border(all_color='E2E8F0'))

    # Brand chart source (Cols 9..11, rows 57..60) & Pipeline status (Cols 13..14, rows 57..61)
    add_section_header(ws, 56, 9, 11, "  BRAND MARGIN", P)
    for off, h in enumerate(['Brand', 'Sales', 'Margin'], 9):
        ws.cell(row=57, column=off, value=h); ws.cell(row=57, column=off).fill = make_fill(P['primary']); ws.cell(row=57, column=off).font = make_font(7.5, bold=True, color='FFFFFF')
    for ri, br in enumerate(['Sleek Kitchen', 'Fenesta Windows', 'Hardware'], start=58):
        ws.cell(row=ri, column=9, value=br)
        ws.cell(row=ri, column=10, value=f'=D{ri-41}').number_format = FMT_INR_NUM
        ws.cell(row=ri, column=11, value=f'=G{ri-41}').number_format = FMT_INR_NUM
        style_range(ws, 9, ri, 11, ri, font=make_font(8), border=make_border(all_color='E2E8F0'))

    add_section_header(ws, 56, 13, 15, "  ORDER PIPELINE", P)
    ws.cell(row=57, column=13, value='Status'); ws.cell(row=57, column=14, value='Orders')
    style_range(ws, 13, 57, 15, 57, fill=make_fill(P['primary']), font=make_font(7.5, bold=True, color='FFFFFF'))
    for ri, st in enumerate(['CLOSED - RECONCILED', 'BALANCE DUE', 'INSTALL PENDING', 'DISPATCH HOLD'], start=58):
        ws.cell(row=ri, column=13, value=st)
        ws.cell(row=ri, column=14, value=f'=COUNTIF(Orders_Dispatch!$V$11:$V$28,M{ri})').number_format = FMT_INT
        style_range(ws, 13, ri, 15, ri, font=make_font(8), border=make_border(all_color='E2E8F0'))

    # 5 Charts across Rows 24..54 — exact edge-to-edge alignment across 16 cols!
    ws.add_chart(style_bar_chart("Monthly Sales vs Factory Purchases vs Collections (₹)", ws, 2, 4, 57, 66, 1, P,
                                 width=17.4, height=6.4, legend_pos='b', colors=['0F2A44', 'D97706', '0E7490']), 'A24')
    ws.add_chart(style_bar_chart("Brand Sales vs Gross Margin (Ex-GST ₹)", ws, 10, 11, 57, 60, 9, P,
                                 width=17.4, height=6.4, legend_pos='b', colors=['0F2A44', '059669']), 'I24')
    ws.add_chart(style_line_chart("Closing Cash & Bank Balance Trend (₹)", ws, 7, 7, 57, 66, 1, P,
                                  width=11.3, height=6.2, colors=['0E7490']), 'A40')
    ws.add_chart(style_doughnut_chart("Order Pipeline Status", ws, 14, 57, 61, 13, P,
                                      width=11.7, height=6.2, colors=['059669', 'DC2626', 'D97706', '6366F1']), 'F40')
    ws.add_chart(style_bar_chart("Monthly Showroom Expenses (Ex-GST ₹)", ws, 5, 5, 57, 66, 1, P,
                                 width=10.8, height=6.2, colors=['0E7490']), 'L40')

    from openpyxl.worksheet.pagebreak import Break
    ws.row_breaks.append(Break(id=55))

    # =========================================================================
    # 13. UNIVERSAL SEARCH & FILTER CONSOLE (+ Hidden _Search_Engine)
    # =========================================================================
    records = []
    for r in range(11, 29):
        records.append({
            'module': 'Orders & Dispatch',
            'doc_id': f"='Orders_Dispatch'!A{r}", 'date': f"='Orders_Dispatch'!B{r}",
            'party': f"='Orders_Dispatch'!C{r}", 'scope': f"='Orders_Dispatch'!E{r}",
            'cat': f"='Orders_Dispatch'!D{r}", 'desc': f"='Orders_Dispatch'!F{r}",
            'base': f"='Orders_Dispatch'!K{r}", 'gst': f"='Orders_Dispatch'!L{r}",
            'total': f"='Orders_Dispatch'!M{r}", 'paid': f"='Orders_Dispatch'!N{r}+'Orders_Dispatch'!P{r}",
            'bal': f"='Orders_Dispatch'!U{r}", 'status': f"='Orders_Dispatch'!V{r}",
            'ref': f"='Orders_Dispatch'!S{r}",
        })
    for r in range(11, 31):
        records.append({
            'module': 'Sales Billing',
            'doc_id': f"='Sales_Billing'!A{r}", 'date': f"='Sales_Billing'!B{r}",
            'party': f"='Sales_Billing'!E{r}", 'scope': f"='Sales_Billing'!I{r}",
            'cat': f"='Sales_Billing'!J{r}", 'desc': f"='Sales_Billing'!D{r}&\" | HSN \"&'Sales_Billing'!K{r}",
            'base': f"='Sales_Billing'!O{r}", 'gst': f"='Sales_Billing'!T{r}",
            'total': f"='Sales_Billing'!U{r}", 'paid': f"='Sales_Billing'!Y{r}",
            'bal': f"='Sales_Billing'!Z{r}", 'status': f"='Sales_Billing'!AB{r}",
            'ref': f"='Sales_Billing'!AC{r}",
        })
    for r in range(11, 29):
        records.append({
            'module': 'Purchases',
            'doc_id': f"='Purchases'!A{r}", 'date': f"='Purchases'!B{r}",
            'party': f"='Purchases'!D{r}", 'scope': f"='Purchases'!E{r}",
            'cat': f"='Purchases'!F{r}", 'desc': f"='Purchases'!G{r}",
            'base': f"='Purchases'!L{r}", 'gst': f"='Purchases'!Q{r}",
            'total': f"='Purchases'!R{r}", 'paid': f"='Purchases'!U{r}",
            'bal': f"='Purchases'!V{r}", 'status': f"='Purchases'!W{r}",
            'ref': f"='Purchases'!S{r}",
        })
    for r in range(12, 24):
        records.append({
            'module': 'Principals & Rebate',
            'doc_id': f"='Principals_Rebate'!A{r}", 'date': f"='Principals_Rebate'!B{r}",
            'party': f"='Principals_Rebate'!C{r}", 'scope': f"=IF(ISNUMBER(SEARCH(\"Sleek\",'Principals_Rebate'!C{r})),\"Sleek Kitchen\",\"Fenesta Windows\")",
            'cat': f"='Principals_Rebate'!D{r}", 'desc': f"='Principals_Rebate'!N{r}",
            'base': f"='Principals_Rebate'!G{r}", 'gst': f"='Principals_Rebate'!J{r}",
            'total': f"='Principals_Rebate'!G{r}", 'paid': f"='Principals_Rebate'!H{r}",
            'bal': f"='Principals_Rebate'!I{r}", 'status': f"='Principals_Rebate'!L{r}",
            'ref': f"='Principals_Rebate'!E{r}",
        })
    for r in range(11, 25):
        records.append({
            'module': 'Architect Comm',
            'doc_id': f"='Architect_Comm'!A{r}", 'date': f"='Architect_Comm'!C{r}",
            'party': f"='Architect_Comm'!D{r}", 'scope': f"='Architect_Comm'!G{r}",
            'cat': f"='Architect_Comm'!M{r}", 'desc': f"='Architect_Comm'!H{r}",
            'base': f"='Architect_Comm'!L{r}", 'gst': f"='Architect_Comm'!N{r}",
            'total': f"='Architect_Comm'!O{r}", 'paid': f"=IF('Architect_Comm'!P{r}=\"PAID\",'Architect_Comm'!O{r},0)",
            'bal': f"=IF('Architect_Comm'!P{r}=\"PAID\",0,'Architect_Comm'!O{r})", 'status': f"='Architect_Comm'!P{r}",
            'ref': f"='Architect_Comm'!Q{r}",
        })
    for r in range(11, 31):
        records.append({
            'module': 'Expenses',
            'doc_id': f"='Expense_PettyCash'!A{r}", 'date': f"='Expense_PettyCash'!B{r}",
            'party': f"='Expense_PettyCash'!E{r}", 'scope': 'Showroom',
            'cat': f"='Expense_PettyCash'!D{r}", 'desc': f"='Expense_PettyCash'!F{r}",
            'base': f"='Expense_PettyCash'!G{r}", 'gst': f"='Expense_PettyCash'!H{r}",
            'total': f"='Expense_PettyCash'!I{r}", 'paid': f"=IF('Expense_PettyCash'!N{r}=\"Yes\",'Expense_PettyCash'!I{r},0)",
            'bal': f"=IF('Expense_PettyCash'!N{r}=\"Yes\",0,'Expense_PettyCash'!I{r})", 'status': f"='Expense_PettyCash'!O{r}",
            'ref': f"='Expense_PettyCash'!P{r}",
        })
    for r in range(13, 39):
        records.append({
            'module': 'Cash & Bank',
            'doc_id': f"='Cash_Bank'!A{r}", 'date': f"='Cash_Bank'!B{r}",
            'party': f"='Cash_Bank'!G{r}", 'scope': f"='Cash_Bank'!F{r}",
            'cat': f"='Cash_Bank'!E{r}", 'desc': f"='Cash_Bank'!D{r}",
            'base': f"='Cash_Bank'!J{r}+'Cash_Bank'!K{r}", 'gst': 0,
            'total': f"='Cash_Bank'!J{r}+'Cash_Bank'!K{r}", 'paid': f"='Cash_Bank'!N{r}",
            'bal': f"=MAX(0,('Cash_Bank'!J{r}+'Cash_Bank'!K{r})-'Cash_Bank'!N{r})", 'status': f"='Cash_Bank'!O{r}",
            'ref': f"='Cash_Bank'!H{r}",
        })

    build_universal_search_tab(
        wb, P, "SEMBLANCE",
        modules=('Orders & Dispatch', 'Sales Billing', 'Purchases', 'Principals & Rebate', 'Architect Comm', 'Expenses', 'Cash & Bank'),
        statuses=('CLOSED - RECONCILED', 'BALANCE DUE', 'INSTALL PENDING', 'DISPATCH HOLD', 'Paid', 'Partial', 'Pending', 'Overdue', 'HOLD', 'RECONCILED', 'PENDING CLAIM', 'VARIANCE', 'PAID', 'DUE FOR PAYOUT', 'HOLD - CLIENT UNPAID', 'Reconciled', 'Pending Clearance'),
        scope_label='Brand',
        scope_values=('Sleek Kitchen', 'Fenesta Windows', 'Hardware', 'Showroom'),
        records_spec=records,
        sort_options=('Date', 'Amount', 'Balance', 'Party', 'Status', 'Module'),
        max_display_rows=45
    )

    # New: Future Role & Portfolio Roadmap + Step-by-Step Build & Learning Guide
    build_future_role_sheet(wb, P, SM_FUTURE_CFG)
    build_learning_guide_sheet(wb, P, make_sm_guide_cfg())
    add_dashboard_new_tab_links(wb['Dashboard'], P, start_col=9)

    wb.save(OUT_PATH)
    print(f"Saved: {OUT_PATH} ({len(wb.sheetnames)} sheets, {len(records)} search-indexed rows)")


if __name__ == '__main__':
    build()
