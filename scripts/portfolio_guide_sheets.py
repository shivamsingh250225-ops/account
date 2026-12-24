"""
Shared generator for two portfolio & self-learning tabs added to both workbooks:
  1. 'Future_Role_Roadmap'  - Target role blueprint, 5 portfolio projects tied directly
                              to the company's live workbook data, SQL/DAX/Python starter
                              blueprints, and 12-month skill-gap tracker + chart.
  2. 'Build_Learning_Guide' - Complete 8-step build walkthrough, 16-row live formula
                              dictionary (Excel <-> SQL <-> DAX <-> Python), hidden
                              _Search_Engine deep dive, 10 hands-on lab challenges,
                              and interview STAR talking points.

Tailored directly to Shivam Singh's Data Analytics Resume:
  - Online MBA (Analytics & Data Science + IT & FinTech), Manipal Univ Jaipur (SGPA 7.75)
  - Stack: SQL Server 2022, MySQL (CTEs, Window Functions), Power BI (DAX, Star Schema,
           Power Query M), Advanced Excel, Tableau, Python (pandas, SciPy, scikit-learn)
  - GitHub: github.com/shivamsingh250225-ops | Flagship repo: DAP (Lending Club)
"""
from openpyxl.styles import Alignment, Border
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import DataBarRule, CellIsRule
from openpyxl.worksheet.pagebreak import Break

from excel_utils import (
    SEMANTIC, FMT_INR_CUR, FMT_INR_NUM, FMT_PCT, FMT_PCT_0, FMT_INT, FMT_DATE,
    make_border, make_fill, make_font, style_range, setup_sheet, add_banner,
    add_section_header, add_kpi_card, add_status_cf, add_dropdown,
    style_bar_chart, med_side, double_side
)


def add_dashboard_new_tab_links(ws, palette, start_col=9):
    """Places 2 crisp hyperlink buttons inside unused dark-header Row 1 of Dashboard (zero row shift!)."""
    ws.unmerge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=start_col - 1)
    ws.cell(row=1, column=1).font = make_font(12, bold=True, color='FFFFFF')

    # Pill 1: Future Role & Portfolio (cols 9..11)
    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=start_col + 2)
    c1 = ws.cell(row=1, column=start_col, value="★ Future Role & Portfolio")
    c1.hyperlink = "#'Future_Role_Roadmap'!A1"
    style_range(ws, start_col, 1, start_col + 2, 1,
                fill=make_fill('5B21B6'),
                font=make_font(8.5, bold=True, color='FFFFFF', underline='none'),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color='FFFFFF'))

    # Pill 2: Step-by-Step Guide (cols 12..14)
    ws.merge_cells(start_row=1, start_column=start_col + 3, end_row=1, end_column=start_col + 5)
    c2 = ws.cell(row=1, column=start_col + 3, value="Step-by-Step Build Guide")
    c2.hyperlink = "#'Build_Learning_Guide'!A1"
    style_range(ws, start_col + 3, 1, start_col + 5, 1,
                fill=make_fill('0F766E'),
                font=make_font(8.5, bold=True, color='FFFFFF', underline='none'),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color='FFFFFF'))


def build_future_role_sheet(wb, palette, cfg):
    """
    Creates the 'Future_Role_Roadmap' sheet tailored via cfg dict:
      company, subtitle, current_role, target_roles, live_kpis (list of 4 tuples),
      future_responsibilities (list of tuples), projects (list of 5 dicts),
      code_star, code_sql, code_dax, code_python, skills (list of tuples)
    """
    ws = wb['Future_Role_Roadmap']
    setup_sheet(ws, palette, tab_color='6D28D9', show_grid=True, landscape=True, fit_height=0)

    max_col = 14
    col_widths = [11, 21, 14, 13, 18, 22, 24, 12, 11, 11, 11, 12, 12, 13]
    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    add_banner(
        ws, palette, max_col,
        f"{cfg['company']} — FUTURE ROLE, RESPONSIBILITIES & DATA ANALYTICS PORTFOLIO ROADMAP",
        cfg['subtitle'],
        back_to_dash=True
    )

    # Top Profile & Live Portfolio KPI Strip (Rows 4..6)
    ws.row_dimensions[4].height = 15
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 15
    add_kpi_card(ws, 4, 1, 3, "Portfolio Projects Planned", "=COUNTA(A21:A25)", palette, FMT_INT,
                 sub_formula='=COUNTIF(L21:L25,"Completed")+COUNTIF(L21:L25,"Published")&" Done | "&COUNTIF(L21:L25,"In Progress")&" Active"',
                 accent_color='6D28D9')
    add_kpi_card(ws, 4, 4, 6, "Avg Portfolio Progress", "=IFERROR(AVERAGE(M21:M25),0)", palette, FMT_PCT,
                 sub_formula='="Target: 100% on GitHub + Power BI"', accent_color='0E7490')
    add_kpi_card(ws, 4, 7, 9, "Skill Readiness Score", "=IFERROR(AVERAGE(E43:E54)/AVERAGE(F43:F54),0)", palette, FMT_PCT,
                 sub_formula='="Avg Gap: "&TEXT(AVERAGE(G43:G54),"0.0")&" / 5.0 pts"', accent_color='059669')
    # 2 live company metrics bridging today's accounting to tomorrow's analytics!
    lk1_lbl, lk1_frm, lk1_fmt, lk1_sub = cfg['live_kpis'][0]
    lk2_lbl, lk2_frm, lk2_fmt, lk2_sub = cfg['live_kpis'][1]
    add_kpi_card(ws, 4, 10, 11, lk1_lbl, lk1_frm, palette, lk1_fmt, sub_formula=lk1_sub, accent_color=palette['accent'])
    add_kpi_card(ws, 4, 12, 14, lk2_lbl, lk2_frm, palette, lk2_fmt, sub_formula=lk2_sub, accent_color='DC2626')
    ws.row_dimensions[7].height = 7

    # Section 1: Resume Alignment & Target Role Evolution (Rows 8..10) + Future Responsibilities (Rows 11..18)
    add_section_header(ws, 8, 1, 14, "  1. CAREER EVOLUTION BLUEPRINT — FROM COMMERCIAL ACCOUNTANT TO FINTECH & BI ANALYST (MBA + DAP PROFILE)", palette, '5B21B6')
    evo_rows = [
        ("Candidate & Links", "Shivam Singh | Online MBA (Analytics & Data Science + IT & FinTech, Manipal Univ Jaipur, Sem 1 SGPA: 7.75) | GitHub: github.com/shivamsingh250225-ops | LinkedIn: linkedin.com/in/shivam-singh-193973319"),
        ("Current → Target Path", cfg['career_path']),
        ("Portfolio Proof Already Built", "1) DAP Credit Risk (39,717 Lending Club loans | SQL Server Star Schema + 24 DAX + Python ROC-AUC 0.6872)  •  2) MySQL Sales & Profitability Pipeline (CTEs, RANK, LAG, Power BI)  •  3) Blinkit Retail Inventory (8,523 SKUs | Excel, Power BI, Tableau)  •  4) AI for Data Analysis (Coursera, Sep 2026)"),
    ]
    for off, (lbl, txt) in enumerate(evo_rows):
        rr = 9 + off
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=14)
        ws.cell(row=rr, column=1, value=lbl)
        ws.cell(row=rr, column=3, value=txt)
        style_range(ws, 1, rr, 2, rr, fill=make_fill(palette['tint_bg']),
                    font=make_font(8.5, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1),
                    border=make_border(all_color=palette['border']))
        style_range(ws, 3, rr, 14, rr, fill=make_fill('FFFFFF'),
                    font=make_font(8.3, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1),
                    border=make_border(all_color=palette['border']))
        ws.row_dimensions[rr].height = 24 if off != 1 else 20

    # Future Roles & Responsibilities Table (Rows 12..17)
    ws.merge_cells('A12:B12'); ws.cell(row=12, column=1, value='Domain Pillar')
    ws.merge_cells('C12:E12'); ws.cell(row=12, column=3, value='Current Accounting Responsibility')
    ws.merge_cells('F12:I12'); ws.cell(row=12, column=6, value='Future Analytics / BI Responsibility (Next 6-18 Mo)')
    ws.merge_cells('J12:L12'); ws.cell(row=12, column=10, value='Tech Stack Upgrade')
    ws.merge_cells('M12:N12'); ws.cell(row=12, column=13, value='Target KPI / Outcome')
    style_range(ws, 1, 12, 14, 12, fill=make_fill(palette['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[12].height = 20

    for idx, (pillar, curr, fut, stack, kpi) in enumerate(cfg['future_responsibilities'], start=13):
        bg = make_fill('FFFFFF' if idx % 2 == 1 else palette['stripe'])
        for c1, c2, v, al, bd in [(1, 2, pillar, 'left', True), (3, 5, curr, 'left', False),
                                  (6, 9, fut, 'left', False), (10, 12, stack, 'center', False),
                                  (13, 14, kpi, 'center', True)]:
            ws.merge_cells(start_row=idx, start_column=c1, end_row=idx, end_column=c2)
            ws.cell(row=idx, column=c1, value=v)
            style_range(ws, c1, idx, c2, idx, fill=bg, font=make_font(8, bold=bd, color=palette['text']),
                        alignment=Alignment(horizontal=al, vertical='center', wrap_text=True, indent=(1 if al == 'left' else 0)),
                        border=make_border(all_color='E2E8F0'))
        ws.row_dimensions[idx].height = 29

    # Section 2: 5 Portfolio-Ready Projects (Rows 19..25)
    ws.row_dimensions[18].height = 7
    add_section_header(ws, 19, 1, 14, "  2. FUTURE PROJECT & PORTFOLIO TRACKER — 5 DATA ANALYTICS PROJECTS BUILT DIRECTLY ON THIS WORKBOOK (Edit amber Status / % cells)", palette, '0E7490')
    p_hdrs = [
        (1, 1, 'Proj ID'), (2, 2, 'Portfolio Project Title'), (3, 4, 'Data Source Sheets & Model'),
        (5, 5, 'Tools / Stack'), (6, 6, 'Key SQL / DAX / ML Method'),
        (7, 7, 'Business Impact & Deliverable'), (8, 8, 'Priority'),
        (9, 10, 'Target Timeline'), (11, 11, 'Resume Link'),
        (12, 12, 'Status'), (13, 13, 'Progress %'), (14, 14, 'Portfolio Ready?')
    ]
    for c1, c2, h in p_hdrs:
        if c2 > c1:
            ws.merge_cells(start_row=20, start_column=c1, end_row=20, end_column=c2)
        ws.cell(row=20, column=c1, value=h)
        style_range(ws, c1, 20, c2, 20, fill=make_fill(palette['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center', wrap_text=True),
                    border=make_border(all_color='475569'))
    ws.row_dimensions[20].height = 24

    for ri, proj in enumerate(cfg['projects'], start=21):
        bg = make_fill('FFFFFF' if ri % 2 == 1 else palette['stripe'])
        ws.cell(row=ri, column=1, value=proj['id'])
        ws.cell(row=ri, column=2, value=proj['title'])
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=4)
        ws.cell(row=ri, column=3, value=proj['source'])
        ws.cell(row=ri, column=5, value=proj['stack'])
        ws.cell(row=ri, column=6, value=proj['method'])
        ws.cell(row=ri, column=7, value=proj['impact'])
        ws.cell(row=ri, column=8, value=proj['priority'])
        ws.merge_cells(start_row=ri, start_column=9, end_row=ri, end_column=10)
        ws.cell(row=ri, column=9, value=proj['timeline'])
        ws.cell(row=ri, column=11, value=proj['bridge'])
        ws.cell(row=ri, column=12, value=proj['status'])
        ws.cell(row=ri, column=13, value=proj['pct'])
        ws.cell(row=ri, column=14, value=f'=IF(M{ri}>=1,"PUBLISH NOW",IF(M{ri}>=0.5,"IN REVIEW","PLANNED"))')

        style_range(ws, 1, ri, 14, ri, fill=bg, font=make_font(8, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True),
                    border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=1).font = make_font(8.5, bold=True, color=palette['primary'])
        ws.cell(row=ri, column=2).font = make_font(8.2, bold=True, color=palette['primary'])
        for cc in (1, 8, 9, 11, 12, 13, 14):
            ws.cell(row=ri, column=cc).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(row=ri, column=12).fill = make_fill(SEMANTIC['input_bg'])
        ws.cell(row=ri, column=13).fill = make_fill(SEMANTIC['input_bg'])
        ws.cell(row=ri, column=13).number_format = FMT_PCT_0
        ws.row_dimensions[ri].height = 42

    add_dropdown(ws, 'L21:L25', '"Idea,In Progress,Completed,Published"')
    add_dropdown(ws, 'H21:H25', '"P1 - Flagship,P2 - Core,P3 - Stretch"')
    add_status_cf(ws, 'L21:L25', green_words=('Completed', 'Published'), amber_words=('In Progress',), blue_words=('Idea',))
    add_status_cf(ws, 'H21:H25', red_words=('P1 - Flagship',), amber_words=('P2 - Core',), blue_words=('P3 - Stretch',))
    add_status_cf(ws, 'N21:N25', green_words=('PUBLISH NOW',), amber_words=('IN REVIEW',), blue_words=('PLANNED',))
    ws.conditional_formatting.add('M21:M25', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='0E7490'))

    # Page break before Technical Blueprint & Skills Matrix for gorgeous 2-page PDF print!
    ws.row_breaks.append(Break(id=26))
    ws.row_dimensions[26].height = 8

    # Section 3: Copy-Paste Technical Blueprint (Star Schema + SQL + DAX + Python) (Rows 27..39)
    add_section_header(ws, 27, 1, 14, "  3. TECHNICAL PORTFOLIO BLUEPRINT — STAR SCHEMA, SQL, POWER BI (DAX) & PYTHON STARTER CODE (TAILORED TO THIS WORKBOOK)", palette, '1E3A8A')
    ws.merge_cells('A28:G28'); ws.cell(row=28, column=1, value="A. STAR SCHEMA DESIGN (Power BI / SQL Server 2022)")
    ws.merge_cells('H28:N28'); ws.cell(row=28, column=8, value="B. SQL CTE & WINDOW FUNCTION QUERY (MySQL / SQL Server)")
    style_range(ws, 1, 28, 14, 28, fill=make_fill(palette['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color='475569'))
    ws.row_dimensions[28].height = 19

    ws.merge_cells('A29:G33'); ws.cell(row=29, column=1, value=cfg['code_star'])
    ws.merge_cells('H29:N33'); ws.cell(row=29, column=8, value=cfg['code_sql'])
    style_range(ws, 1, 29, 7, 33, fill=make_fill('F0F9FF'),
                font=make_font(8, color='0F172A'),
                alignment=Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1),
                border=make_border(all_color=palette['border']))
    style_range(ws, 8, 29, 14, 33, fill=make_fill('F8FAFC'),
                font=make_font(8, color='0F172A'),
                alignment=Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1),
                border=make_border(all_color=palette['border']))
    # Switch code font to Consolas for razor-sharp readability!
    from openpyxl.styles import Font as XLFont
    for r_c in (29,):
        ws.cell(row=r_c, column=1).font = XLFont(name='Consolas', size=7.8, color='0F2A44')
        ws.cell(row=r_c, column=8).font = XLFont(name='Consolas', size=7.8, color='0F2A44')
    for rr in range(29, 34):
        ws.row_dimensions[rr].height = 29

    ws.merge_cells('A34:G34'); ws.cell(row=34, column=1, value="C. POWER BI DAX MEASURES (Add to _Measures Table)")
    ws.merge_cells('H34:N34'); ws.cell(row=34, column=8, value="D. PYTHON ANALYTICS & ML SNIPPET (pandas / SciPy / scikit-learn)")
    style_range(ws, 1, 34, 14, 34, fill=make_fill(palette['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1), border=make_border(all_color='475569'))
    ws.row_dimensions[34].height = 19

    ws.merge_cells('A35:G39'); ws.cell(row=35, column=1, value=cfg['code_dax'])
    ws.merge_cells('H35:N39'); ws.cell(row=35, column=8, value=cfg['code_python'])
    style_range(ws, 1, 35, 7, 39, fill=make_fill('FFFBEB'),
                font=XLFont(name='Consolas', size=7.8, color='78350F'),
                alignment=Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1),
                border=make_border(all_color=palette['border']))
    style_range(ws, 8, 35, 14, 39, fill=make_fill('F0FDF4'),
                font=XLFont(name='Consolas', size=7.8, color='14532D'),
                alignment=Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1),
                border=make_border(all_color=palette['border']))
    for rr in range(35, 40):
        ws.row_dimensions[rr].height = 25

    # Section 4: 12-Month Skill Matrix & Gap Chart (Rows 41..54)
    ws.row_dimensions[40].height = 7
    add_section_header(ws, 41, 1, 8, "  4. SKILL-GAP MATRIX — CURRENT VS TARGET PROFICIENCY (1–5 SCALE, Edit amber cells)", palette, '5B21B6')
    sk_hdrs = [(1, 2, 'Skill / Tool'), (3, 4, 'Domain Cluster'), (5, 5, 'Current'), (6, 6, 'Target'), (7, 7, 'Gap'), (8, 8, 'Priority')]
    for c1, c2, h in sk_hdrs:
        if c2 > c1:
            ws.merge_cells(start_row=42, start_column=c1, end_row=42, end_column=c2)
        ws.cell(row=42, column=c1, value=h)
        style_range(ws, c1, 42, c2, 42, fill=make_fill(palette['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[42].height = 20

    skills = [
        ('Tally Prime & GST/TDS', 'Accounting & Tax', 4.5, 5.0),
        ('Advanced Excel & Formulas', 'BI & Reporting', 4.0, 5.0),
        ('Power Query M (ETL)', 'BI & Reporting', 3.5, 4.5),
        ('Power BI & DAX Modeling', 'BI & Reporting', 3.5, 5.0),
        ('Tableau Dashboards', 'BI & Reporting', 3.0, 4.0),
        ('SQL Server Star Schema', 'Databases & SQL', 3.5, 4.5),
        ('MySQL CTEs & Windows', 'Databases & SQL', 3.5, 4.5),
        ('Python (pandas / NumPy)', 'Data Science', 3.0, 4.5),
        ('SciPy Hypothesis Testing', 'Data Science', 3.0, 4.0),
        ('scikit-learn (LogReg)', 'Data Science', 2.5, 4.0),
        ('Git / GitHub Portfolio', 'Engineering', 3.0, 4.5),
        ('Executive Storytelling', 'Soft Skills', 3.5, 5.0),
    ]
    for ri, (sk, cl, cur, tgt) in enumerate(skills, start=43):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=2)
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=4)
        ws.cell(row=ri, column=1, value=sk)
        ws.cell(row=ri, column=3, value=cl)
        ws.cell(row=ri, column=5, value=cur)
        ws.cell(row=ri, column=6, value=tgt)
        ws.cell(row=ri, column=7, value=f'=F{ri}-E{ri}')
        ws.cell(row=ri, column=8, value=f'=IF(G{ri}>=1.5,"HIGH",IF(G{ri}>=1,"MEDIUM","MAINTAIN"))')
        bg = make_fill('FFFFFF' if ri % 2 == 1 else palette['stripe'])
        style_range(ws, 1, ri, 8, ri, fill=bg, font=make_font(8, color=palette['text']), border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=5).fill = make_fill(SEMANTIC['input_bg'])
        ws.cell(row=ri, column=6).fill = make_fill(SEMANTIC['input_bg'])
        for cc in (5, 6, 7):
            ws.cell(row=ri, column=cc).number_format = '0.0'
            ws.cell(row=ri, column=cc).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=8).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 17.5

    add_status_cf(ws, 'H43:H54', red_words=('HIGH',), amber_words=('MEDIUM',), green_words=('MAINTAIN',))
    ws.conditional_formatting.add('G43:G54', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=2, color='6D28D9'))

    # Chart: Current vs Target Proficiency (Placed neatly at J41..N54!)
    add_section_header(ws, 41, 10, 14, "  SKILL READINESS GAP CHART (1–5 Scale)", palette, '0E7490')
    ch_sk = style_bar_chart("Current vs Target Skill Proficiency", ws, 5, 6, 42, 54, 1, palette,
                            chart_type='bar', width=11.4, height=6.9, legend_pos='b',
                            colors=['0E7490', '6D28D9'])
    ws.add_chart(ch_sk, 'J42')

    # Footer row note
    ws.row_dimensions[55].height = 6
    ws.merge_cells('A56:N56')
    ws['A56'] = "Next Step: Open 'Build_Learning_Guide' tab → complete Hands-On Lab #1–#10 → load this .xlsx directly into Power Query / SQL Server / Power BI to turn live daily accounting into your 4th flagship GitHub portfolio project!"
    style_range(ws, 1, 56, 14, 56, fill=make_fill(palette['soft_bg']),
                font=make_font(8.5, bold=True, color=palette['primary']),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color=palette['border']))
    ws.row_dimensions[56].height = 20
    ws.freeze_panes = 'A4'


def build_learning_guide_sheet(wb, palette, cfg):
    """
    Creates 'Build_Learning_Guide' — full end-to-end learning textbook inside Excel
    covering every step built, live Formula Dictionary (Excel/SQL/DAX/Python),
    hidden _Search_Engine anatomy, 10 hands-on lab challenges, and STAR interview bullets.
    """
    ws = wb['Build_Learning_Guide']
    setup_sheet(ws, palette, tab_color='0D9488', show_grid=True, landscape=True, fit_height=3)

    max_col = 12
    col_widths = [8, 20, 26, 16, 22, 22, 20, 19, 13, 12, 12, 13]
    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    add_banner(
        ws, palette, max_col,
        f"{cfg['company']} — STEP-BY-STEP BUILD GUIDE, FORMULA DICTIONARY & SELF-LEARNING LAB",
        "Learn every single step, formula, automation & architecture pattern used to build this workbook — mapped to SQL, Power BI (DAX) & Python for self-study",
        back_to_dash=True
    )

    # Top Learning Progress KPIs (Rows 4..6)
    ws.row_dimensions[4].height = 15; ws.row_dimensions[5].height = 24; ws.row_dimensions[6].height = 15
    add_kpi_card(ws, 4, 1, 3, "Build Steps Mastered", '=COUNTIF(L10:L17,"Mastered")&" / "&COUNTA(A10:A17)', palette, '@',
                 sub_formula='="Mark amber dropdowns as you learn"', accent_color='0D9488')
    add_kpi_card(ws, 4, 4, 6, "Formulas Documented", "=COUNTA(A21:A36)", palette, FMT_INT,
                 sub_formula='="Live examples + SQL/DAX/Python"', accent_color='1E3A8A')
    add_kpi_card(ws, 4, 7, 9, "Lab Challenges Done", '=COUNTIF(L48:L57,"Done")&" / "&COUNTA(A48:A57)', palette, '@',
                 sub_formula='="Beginner → Advanced Portfolio Lab"', accent_color='6D28D9')
    add_kpi_card(ws, 4, 10, 12, "Overall Mastery %", '=IFERROR((COUNTIF(L10:L17,"Mastered")+COUNTIF(L48:L57,"Done"))/(COUNTA(A10:A17)+COUNTA(A48:A57)),0)', palette, FMT_PCT,
                 sub_formula='="Update amber cells to track growth"', accent_color='059669')
    ws.row_dimensions[7].height = 7

    # Section 1: 8-Step Build Walkthrough (Rows 8..17)
    add_section_header(ws, 8, 1, 12, "  1. HOW THIS WORKBOOK WAS BUILT — COMPLETE 8-STEP ARCHITECTURE WALKTHROUGH", palette, '0D9488')
    st_hdrs = [(1, 1, 'Step'), (2, 2, 'Phase Name'), (3, 5, 'Exactly What We Built'),
               (6, 8, 'Why This Matters (Design Thinking)'), (9, 11, 'Key Sheet / Artifact'), (12, 12, 'Self-Check')]
    for c1, c2, h in st_hdrs:
        if c2 > c1:
            ws.merge_cells(start_row=9, start_column=c1, end_row=9, end_column=c2)
        ws.cell(row=9, column=c1, value=h)
        style_range(ws, c1, 9, c2, 9, fill=make_fill(palette['primary']), font=make_font(8.2, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[9].height = 20

    steps_data = [
        ('Step 1', 'Resume & Domain Audit', 'Mapped every bullet from both resumes (Accounting + Data Analytics) into business modules, statutory rules (GST/TDS IT Act 2025 Sec 393), and career-growth metrics.', 'A good BI/accounting tool mirrors real operational decisions—not generic templates. Separating IT (BOQ/RA) vs Semblance (Dispatch Gate/Principals) prevents clutter.', 'Both Workbooks + Role Blueprint', 'Mastered'),
        ('Step 2', 'Central Settings & Tax Master', 'Created Settings_Lists as a single source of truth: As-Of Date, Home State (UP 09), Retention/Pre-Dispatch Gate %, TDS rates (194C/J/H + 20% no-PAN), HSN/SAC, and dropdowns.', 'Zero hardcoded constants inside data rows! Updating a tax rate or As-Of Date once recalculates every aging bucket, GST split, and TDS hold across all tabs automatically.', 'Settings_Lists ($C$5:$C$24)', 'Practicing'),
        ('Step 3', 'Excel Tables & Data Validation', 'Built one clean Excel ListObject Table per sheet (unique headers, autoFilter ▼ arrows, banded styling) plus Data Validation dropdowns pointing to Settings_Lists.', 'One ListObject per tab guarantees native Sort & Filter never clips or shifts an adjacent table. Dropdowns eliminate typo bugs that silently break SUMIFS/COUNTIFS joins.', 'All Operational Sheets (tbl_*)', 'Practicing'),
        ('Step 4', 'Cross-Sheet Live Formulas', 'Connected sheets like a relational database: Inventory pulls Purchases, BOQ/Vendors pull Purchases/SubCons/Expenses/Sales, GST Hub aggregates Taxes, Dashboard rolls everything up.', 'Practicing primary-key joins (Project ID, SKU, Vendor Name, Month) in Excel directly prepares you for SQL Server Star Schema modeling & Power BI relationships.', 'BOQ_Projects / Vendors / GST Hub', 'To Learn'),
        ('Step 5', 'Automated Business Gates', cfg['step5_desc'], 'Encodes internal controls directly in formulas—turning passive spreadsheets into proactive exception monitors (zero manual checking needed).', cfg['step5_ref'], 'To Learn'),
        ('Step 6', 'Universal Search & Sort Engine', 'Built Search_Filter + hidden _Search_Engine using 100% classic Excel formulas (SEARCH, COUNTIFS rank + tie-break, INDEX/MATCH) — zero dynamic-array #NAME? risk.', 'Shows real engineering discipline: works on Excel 2016–365, Google Sheets, LibreOffice, and mobile with ZERO VBA macros or security warnings.', 'Search_Filter + _Search_Engine', 'To Learn'),
        ('Step 7', 'Visual UX, CF & Charts', 'Applied custom Indian Lakh/Crore ₹ format, amber input-cell cues, semantic Green/Amber/Red Conditional Formatting, DataBars, KPI cards, clickable nav pills, and 5 aligned charts.', 'Executives scan anomalies in 3 seconds when color encodes meaning consistently. Setting legend.overlay=False and explicit Page Breaks ensures crisp PDF printing.', 'Dashboard + All Chart Tabs', 'Practicing'),
        ('Step 8', 'Excel COM Audit & Visual QA', 'Opened both .xlsx files inside real Microsoft Excel (win32com), forced CalculateFullRebuild(), scanned EVERY cell for 7 error types, stress-tested Search, and visually inspected PDFs.', 'Never trust code generation blind! Testing live cached formula values, BRS Diff = ₹0, negative-stock checks, and rendered PDF pages catches real layout & logic bugs early.', 'verify_and_export.py + pdf_preview/', 'To Learn'),
    ]
    for ri, (st, ph, what, why, ref, chk) in enumerate(steps_data, start=10):
        ws.cell(row=ri, column=1, value=st)
        ws.cell(row=ri, column=2, value=ph)
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=5); ws.cell(row=ri, column=3, value=what)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=8); ws.cell(row=ri, column=6, value=why)
        ws.merge_cells(start_row=ri, start_column=9, end_row=ri, end_column=11); ws.cell(row=ri, column=9, value=ref)
        ws.cell(row=ri, column=12, value=chk)
        bg = make_fill('FFFFFF' if ri % 2 == 0 else palette['stripe'])
        style_range(ws, 1, ri, 12, ri, fill=bg, font=make_font(8, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True),
                    border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=1).font = make_font(8.2, bold=True, color=palette['accent'])
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=2).font = make_font(8.2, bold=True, color=palette['primary'])
        ws.cell(row=ri, column=9).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.cell(row=ri, column=12).fill = make_fill(SEMANTIC['input_bg'])
        ws.cell(row=ri, column=12).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 36

    add_dropdown(ws, 'L10:L17', '"To Learn,Practicing,Mastered"')
    add_status_cf(ws, 'L10:L17', green_words=('Mastered',), amber_words=('Practicing',), blue_words=('To Learn',))

    # Section 2: Formula & Technique Dictionary with LIVE Output + SQL / DAX / Python Equivalents (Rows 19..36)
    # Clean 3-page layout: Page 1 = KPIs + 8 Steps, Page 2 = All 16 Formulas, Page 3 = Engine + 10 Labs + STAR
    ws.row_breaks.append(Break(id=18))
    ws.row_dimensions[18].height = 7
    add_section_header(ws, 19, 1, 12, "  2. MASTER FORMULA DICTIONARY — EXACT EXCEL PATTERNS, LIVE OUTPUT & SQL / DAX / PYTHON EQUIVALENTS", palette, '1E3A8A')
    fd_hdrs = ['#', 'Function / Pattern', 'Syntax Used in Workbook (Text)', 'Where Used',
               'Plain-English Purpose', 'SQL Equivalent', 'Power BI / DAX Equiv.',
               'Python (pandas) Equiv.', 'Live Output', 'Skill Tier']
    # Merge cols 9..10 for Live Output? Actually 12 cols: 1=#, 2=Func, 3=Syntax, 4=Where, 5=Purpose, 6=SQL, 7=DAX, 8=Python, 9..10=Live Result, 11..12=Tier
    col_spans = [(1, 1, '#'), (2, 2, 'Function / Pattern'), (3, 3, 'Exact Formula Pattern'),
                 (4, 4, 'Where Used'), (5, 5, 'Plain-English Purpose'), (6, 6, 'SQL Equivalent'),
                 (7, 7, 'Power BI / DAX'), (8, 8, 'Python (pandas)'),
                 (9, 10, 'Live Demo Result'), (11, 12, 'Level')]
    for c1, c2, h in col_spans:
        if c2 > c1:
            ws.merge_cells(start_row=20, start_column=c1, end_row=20, end_column=c2)
        ws.cell(row=20, column=c1, value=h)
        style_range(ws, c1, 20, c2, 20, fill=make_fill(palette['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center', wrap_text=True), border=make_border(all_color='475569'))
    ws.row_dimensions[20].height = 22

    from openpyxl.styles import Font as XLFont
    for idx, row in enumerate(cfg['formula_dict'], start=21):
        num, fn, syn, where, purp, sql, dax, py, live_frm, live_fmt, lvl = row
        ws.cell(row=idx, column=1, value=num)
        ws.cell(row=idx, column=2, value=fn)
        c_syn = ws.cell(row=idx, column=3, value=syn)
        c_syn.data_type = 's'
        c_syn.number_format = '@'
        ws.cell(row=idx, column=4, value=where)
        ws.cell(row=idx, column=5, value=purp)
        c_sql = ws.cell(row=idx, column=6, value=sql); c_sql.data_type = 's'
        c_dax = ws.cell(row=idx, column=7, value=dax); c_dax.data_type = 's'
        c_py = ws.cell(row=idx, column=8, value=py); c_py.data_type = 's'
        ws.merge_cells(start_row=idx, start_column=9, end_row=idx, end_column=10)
        ws.cell(row=idx, column=9, value=live_frm)
        ws.merge_cells(start_row=idx, start_column=11, end_row=idx, end_column=12)
        ws.cell(row=idx, column=11, value=lvl)

        bg = make_fill('FFFFFF' if idx % 2 == 1 else palette['stripe'])
        style_range(ws, 1, idx, 12, idx, fill=bg, font=make_font(7.6, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True),
                    border=make_border(all_color='E2E8F0'))
        ws.cell(row=idx, column=1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=idx, column=2).font = make_font(7.9, bold=True, color=palette['primary'])
        ws.cell(row=idx, column=3).font = XLFont(name='Consolas', size=7.2, color='7C2D12')
        ws.cell(row=idx, column=6).font = XLFont(name='Consolas', size=7.0, color='0F2A44')
        ws.cell(row=idx, column=7).font = XLFont(name='Consolas', size=7.0, color='78350F')
        ws.cell(row=idx, column=8).font = XLFont(name='Consolas', size=7.0, color='14532D')
        lc = ws.cell(row=idx, column=9)
        lc.font = make_font(8, bold=True, color='0F766E')
        lc.alignment = Alignment(horizontal='center', vertical='center')
        lc.number_format = live_fmt
        ws.cell(row=idx, column=11).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[idx].height = 31

    add_status_cf(ws, 'K21:L36', green_words=('Core',), amber_words=('Intermediate',), red_words=('Advanced',))

    # Page break before Deep Dive & Lab Exercises
    ws.row_breaks.append(Break(id=37))
    ws.row_dimensions[37].height = 7

    # Section 3: Hidden _Search_Engine Deep Dive (Rows 38..45)
    add_section_header(ws, 38, 1, 12, "  3. UNDER THE HOOD — HOW THE UNIVERSAL SEARCH, SORT & FILTER ENGINE (_Search_Engine) WORKS WITHOUT MACROS", palette, '2563EB')
    ws.merge_cells('A39:B39'); ws.cell(row=39, column=1, value='Engine Column(s)')
    ws.merge_cells('C39:E39'); ws.cell(row=39, column=3, value='Stage / Logic')
    ws.merge_cells('F39:J39'); ws.cell(row=39, column=6, value='Exact Formula Concept & Why It Never Throws #NAME?')
    ws.merge_cells('K39:L39'); ws.cell(row=39, column=11, value='How to Extend')
    style_range(ws, 1, 39, 12, 39, fill=make_fill(palette['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[39].height = 19

    eng_steps = [
        ('Cols A : N', '1. Live Union Stack', 'Direct cell links (e.g. =Sales!A11) stack EVERY row across all operational tabs into one unified table — just like SQL UNION ALL!', 'Unhide _Search_Engine → drag formulas down when adding new rows.'),
        ('Col O', '2. SearchText Concat', 'UPPER(A2&" | "&B2&" | "&D2&" | ...&N2) merges every searchable field into a single uppercase text haystack for one-pass scanning.', 'Add extra columns into the & concatenation if you want them searchable.'),
        ('Col P', '3. PassFilter Flag (1/0)', 'IF(AND(DocID<>"", ModuleMatch, StatusMatch, ScopeMatch, OR(Keyword="", ISNUMBER(SEARCH(Keyword,O2)))), 1, 0) — pure boolean gate!', 'Change criteria cleanly via Search_Filter dropdowns (C5/F5/I5/L5).'),
        ('Cols Q : S', '4. Typed Sort Keys', 'Q = UPPER(text) for alphabetical sorting; R = N(value) for pure numeric/date sorting; S = RowID tie-breaker to guarantee unique ranks.', 'Notice why separating Q (text) & R (num) prevents mixed-type sort bugs!'),
        ('Cols T : V', '5. Non-Array Rank', 'COUNTIFS(Pass=1, Key<Current) + COUNTIFS(Pass=1, Key=Current, RowID<Current) + 1 — NO CSE arrays, NO _xlfn.SORT, 100% classic Excel!', 'Works in Excel 2010–365, Google Sheets, LibreOffice, and Excel Mobile.'),
        ('Search_Filter', '6. INDEX / MATCH Pull', 'Rows 1..45 pull matched records directly via IFERROR(INDEX(_Search_Engine!Col, MATCH($A12, FinalRank, 0)), "") — instant zero-macro dashboard!', 'To show top 100 rows instead of 45, just drag rows down to #100.'),
    ]
    for ri, (cols, stg, desc, ext) in enumerate(eng_steps, start=40):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=2); ws.cell(row=ri, column=1, value=cols)
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=5); ws.cell(row=ri, column=3, value=stg)
        ws.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=10); ws.cell(row=ri, column=6, value=desc)
        ws.merge_cells(start_row=ri, start_column=11, end_row=ri, end_column=12); ws.cell(row=ri, column=11, value=ext)
        bg = make_fill('FFFFFF' if ri % 2 == 0 else palette['stripe'])
        style_range(ws, 1, ri, 12, ri, fill=bg, font=make_font(8, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True),
                    border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=1).font = XLFont(name='Consolas', size=8, bold=True, color='1E40AF')
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=3).font = make_font(8, bold=True, color=palette['primary'])
        ws.row_dimensions[ri].height = 31

    # Section 4: 10 Hands-On Lab Challenges (Hdr row 46, Col headers 47, Labs 48..57)
    add_section_header(ws, 46, 1, 12, "  4. SELF-LEARNING HANDS-ON LAB — 10 PRACTICAL CHALLENGES (Try on a BACKUP copy first!)", palette, '6D28D9')
    for c1, c2, h in [(1, 1, 'Lab #'), (2, 2, 'Level'), (3, 6, 'Challenge Task'), (7, 10, 'Expected Outcome / Verification'), (11, 11, 'Skill'), (12, 12, 'Done?')]:
        if c2 > c1:
            ws.merge_cells(start_row=47, start_column=c1, end_row=47, end_column=c2)
        ws.cell(row=47, column=c1, value=h)
        style_range(ws, c1, 47, c2, 47, fill=make_fill(palette['primary']), font=make_font(8, bold=True, color='FFFFFF'),
                    alignment=Alignment(horizontal='center', vertical='center'), border=make_border(all_color='475569'))
    ws.row_dimensions[47].height = 19

    for ri, (lid, lvl, task, out, skill, done) in enumerate(cfg['labs'], start=48):
        ws.cell(row=ri, column=1, value=lid)
        ws.cell(row=ri, column=2, value=lvl)
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=6); ws.cell(row=ri, column=3, value=task)
        ws.merge_cells(start_row=ri, start_column=7, end_row=ri, end_column=10); ws.cell(row=ri, column=7, value=out)
        ws.cell(row=ri, column=11, value=skill)
        ws.cell(row=ri, column=12, value=done)
        bg = make_fill('FFFFFF' if ri % 2 == 0 else palette['stripe'])
        style_range(ws, 1, ri, 12, ri, fill=bg, font=make_font(7.9, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True),
                    border=make_border(all_color='E2E8F0'))
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=1).font = make_font(8, bold=True, color=palette['primary'])
        ws.cell(row=ri, column=2).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=11).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(row=ri, column=12).fill = make_fill(SEMANTIC['input_bg'])
        ws.cell(row=ri, column=12).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[ri].height = 25

    add_dropdown(ws, 'L48:L57', '"Done,Pending"')
    add_status_cf(ws, 'L48:L57', green_words=('Done',), amber_words=('Pending',))
    add_status_cf(ws, 'B48:B57', green_words=('Beginner',), amber_words=('Intermediate',), red_words=('Advanced',))

    # Section 5: Interview STAR Talking Points & Spreadsheet Golden Rules (Rows 59..64)
    ws.row_dimensions[58].height = 7
    add_section_header(ws, 59, 1, 12, "  5. INTERVIEW TALKING POINTS (STAR FORMAT) & GOLD-STANDARD SPREADSHEET RULES", palette, palette['accent'])
    for ri, (tag, txt) in enumerate(cfg['star_points'], start=60):
        ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=2)
        ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=12)
        ws.cell(row=ri, column=1, value=tag)
        ws.cell(row=ri, column=3, value=txt)
        style_range(ws, 1, ri, 2, ri, fill=make_fill(palette['tint_bg']),
                    font=make_font(8, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1),
                    border=make_border(all_color=palette['border']))
        style_range(ws, 3, ri, 12, ri, fill=make_fill('FFFFFF'),
                    font=make_font(7.9, color=palette['text']),
                    alignment=Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1),
                    border=make_border(all_color=palette['border']))
        ws.row_dimensions[ri].height = 26

    ws.freeze_panes = 'A4'
