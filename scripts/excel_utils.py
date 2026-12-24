"""
Shared Excel styling, formatting, table, chart, data-validation,
conditional-formatting, and universal Search/Filter engine helpers
for Interior Tomorrow & Semblance Accounting Workbooks.
"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule, ColorScaleRule
from openpyxl.chart import BarChart, LineChart, DoughnutChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint

# ---------------------------------------------------------------------------
# Indian Currency & Common Number Formats
# ---------------------------------------------------------------------------
FMT_INR = '#,##0.00'  # fallback
# Proper Indian numbering system (Lakhs / Crores) with ₹ symbol
FMT_INR_CUR = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"#,##0'
FMT_INR_CUR_DEC = '[>=10000000]"₹"##\\,##\\,##\\,##0.00;[>=100000]"₹"##\\,##\\,##0.00;"₹"#,##0.00'
FMT_INR_NUM = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;#,##0'
FMT_INR_NUM_DEC = '[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;#,##0.00'
FMT_PCT = '0.0%'
FMT_PCT_0 = '0%'
FMT_INT = '#,##0'
FMT_DATE = 'dd-mmm-yyyy'
FMT_MONTH = 'mmm-yy'

# ---------------------------------------------------------------------------
# Semantic Status Colors (consistent across both workbooks)
# ---------------------------------------------------------------------------
SEMANTIC = {
    'green_bg': 'DCFCE7', 'green_fg': '166534', 'green_bd': '86EFAC',
    'amber_bg': 'FEF3C7', 'amber_fg': '92400E', 'amber_bd': 'FCD34D',
    'red_bg':   'FEE2E2', 'red_fg':   '991B1B', 'red_bd':   'FCA5A5',
    'blue_bg':  'DBEAFE', 'blue_fg':  '1E40AF', 'blue_bd':  '93C5FD',
    'purple_bg':'EDE9FE', 'purple_fg':'5B21B6', 'purple_bd':'C4B5FD',
    'gray_bg':  'F1F5F9', 'gray_fg':  '475569', 'gray_bd':  'CBD5E1',
    'gold_bg':  'FEF08A', 'gold_fg':  '713F12',
    'input_bg': 'FFFBEB', 'input_bd': 'D97706',
}

# Brand Palettes
PALETTE_IT = {
    'name': 'Interior Tomorrow',
    'primary': '1F2937',        # Deep Architectural Slate
    'primary_light': '374151',
    'accent': 'B45309',         # Warm Terracotta Bronze
    'accent_light': 'D97706',
    'soft_bg': 'FEF3C7',        # Warm Sand
    'tint_bg': 'F8FAFC',        # Cool Stone Light
    'stripe': 'F9FAFB',
    'kpi_bg': 'FFFFFF',
    'border': 'CBD5E1',
    'border_dark': '94A3B8',
    'text': '111827',
    'muted': '64748B',
    'chart_palette': ['1F2937', 'B45309', '0F766E', 'D97706', '64748B', 'DC2626', '2563EB'],
    'table_style': 'TableStyleLight1',
}

PALETTE_SM = {
    'name': 'Semblance',
    'primary': '0F2A44',        # Deep Showroom Navy
    'primary_light': '1E3A5F',
    'accent': '0E7490',         # Sleek Glass Teal
    'accent_light': '0891B2',
    'soft_bg': 'ECFEFF',        # Glass Mist
    'tint_bg': 'F0F9FF',        # Ice Blue Light
    'stripe': 'F8FAFC',
    'kpi_bg': 'FFFFFF',
    'border': 'CBD5E1',
    'border_dark': '94A3B8',
    'text': '0F172A',
    'muted': '64748B',
    'chart_palette': ['0F2A44', '0E7490', '059669', 'D97706', '6366F1', 'DC2626', '475569'],
    'table_style': 'TableStyleLight1',
}

FONT_FAMILY = 'Calibri'


def thin_side(color='CBD5E1'):
    return Side(border_style='thin', color=color)


def med_side(color='1F2937'):
    return Side(border_style='medium', color=color)


def double_side(color='1F2937'):
    return Side(border_style='double', color=color)


def make_border(left=None, right=None, top=None, bottom=None, all_color=None):
    if all_color:
        s = thin_side(all_color)
        return Border(left=s, right=s, top=s, bottom=s)
    return Border(left=left, right=right, top=top, bottom=bottom)


def make_fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type='solid')


def make_font(size=9.5, bold=False, italic=False, color='111827', underline=None):
    return Font(name=FONT_FAMILY, size=size, bold=bold, italic=italic, color=color, underline=underline)


def style_range(ws, min_col, min_row, max_col, max_row, fill=None, font=None,
                alignment=None, border=None, num_format=None):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if fill is not None:
                cell.fill = fill
            if font is not None:
                cell.font = font
            if alignment is not None:
                cell.alignment = alignment
            if border is not None:
                cell.border = border
            if num_format is not None:
                cell.number_format = num_format


def setup_sheet(ws, palette, tab_color=None, show_grid=True, landscape=True,
                fit_height=0, margin_lr=0.35, margin_tb=0.45):
    ws.views.sheetView[0].showGridLines = show_grid
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = margin_lr
    ws.page_margins.right = margin_lr
    ws.page_margins.top = margin_tb
    ws.page_margins.bottom = margin_tb
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2
    ws.oddFooter.left.text = f"{palette['name']} | Accounting & MIS Suite"
    ws.oddFooter.right.text = "Page &P of &N"


def add_banner(ws, palette, max_col, title, subtitle, as_of_formula=None, back_to_dash=True):
    """Adds a crisp 2-row executive header banner across cols 1..max_col."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col - (2 if (as_of_formula or back_to_dash) else 0))
    c_title = ws.cell(row=1, column=1, value=title)
    style_range(ws, 1, 1, max_col, 1,
                fill=make_fill(palette['primary']),
                font=make_font(15, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1))
    ws.row_dimensions[1].height = 31

    if as_of_formula or back_to_dash:
        right_col = max_col - 1
        ws.merge_cells(start_row=1, start_column=right_col, end_row=1, end_column=max_col)
        rc = ws.cell(row=1, column=right_col)
        if back_to_dash:
            rc.value = "← Back to Dashboard"
            rc.hyperlink = "#'Dashboard'!A1"
            rc.font = make_font(9.5, bold=True, color='FDE68A', underline='single')
            rc.alignment = Alignment(horizontal='right', vertical='center', indent=1)
        elif as_of_formula:
            rc.value = as_of_formula
            rc.font = make_font(9.5, bold=True, color='FDE68A')
            rc.alignment = Alignment(horizontal='right', vertical='center', indent=1)

    # Subtitle bar with accent bottom border
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    sub = ws.cell(row=2, column=1, value=subtitle)
    style_range(ws, 1, 2, max_col, 2,
                fill=make_fill(palette['accent']),
                font=make_font(9, italic=True, color='FFFFFF'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=Border(bottom=med_side(palette['primary'])))
    ws.row_dimensions[2].height = 19
    ws.row_dimensions[3].height = 7


def add_section_header(ws, row, start_col, end_col, text, palette, fill_hex=None):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    cell = ws.cell(row=row, column=start_col, value=text)
    bg = fill_hex or palette['primary_light']
    style_range(ws, start_col, row, end_col, row,
                fill=make_fill(bg),
                font=make_font(9.5, bold=True, color='FFFFFF'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1))
    ws.row_dimensions[row].height = 20


def add_kpi_card(ws, row, col_start, col_end, label, formula, palette,
                 num_format=FMT_INR_CUR, sub_formula=None, accent_color=None, label_bg=None):
    """Creates a clean 2- or 3-row KPI card spanning col_start..col_end."""
    ac = accent_color or palette['accent']
    top_bd = med_side(ac)
    side_bd = thin_side(palette['border'])
    bot_bd = thin_side(palette['border'])

    # Label row
    if col_end > col_start:
        ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    lbl = ws.cell(row=row, column=col_start, value=label.upper())
    style_range(ws, col_start, row, col_end, row,
                fill=make_fill(label_bg or 'F8FAFC'),
                font=make_font(7.5, bold=True, color=palette['muted']),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=Border(top=top_bd, left=side_bd, right=side_bd))

    # Value row
    if col_end > col_start:
        ws.merge_cells(start_row=row + 1, start_column=col_start, end_row=row + 1, end_column=col_end)
    val = ws.cell(row=row + 1, column=col_start, value=formula)
    has_sub = sub_formula is not None
    style_range(ws, col_start, row + 1, col_end, row + 1,
                fill=make_fill('FFFFFF'),
                font=make_font(14, bold=True, color=palette['primary']),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=Border(left=side_bd, right=side_bd, bottom=(None if has_sub else bot_bd)),
                num_format=num_format)

    if has_sub:
        if col_end > col_start:
            ws.merge_cells(start_row=row + 2, start_column=col_start, end_row=row + 2, end_column=col_end)
        sub = ws.cell(row=row + 2, column=col_start, value=sub_formula)
        style_range(ws, col_start, row + 2, col_end, row + 2,
                    fill=make_fill('FFFFFF'),
                    font=make_font(8, italic=True, color=palette['muted']),
                    alignment=Alignment(horizontal='left', vertical='center', indent=1),
                    border=Border(left=side_bd, right=side_bd, bottom=bot_bd))


def add_inline_search_bar(ws, row, input_col, end_col, table_first_data_row, table_last_row,
                          search_concat_cols, id_col_letter, sum_col_letter=None, palette=None,
                          label_text="QUICK SEARCH (highlights rows live):"):
    """
    Adds a cream/gold search input box that highlights matching rows in the table
    AND displays live Match Count (+ optional Filtered Sum).
    """
    palette = palette or PALETTE_IT
    # Label merged 1..input_col-1
    if input_col > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=input_col - 1)
        ws.cell(row=row, column=1, value="QUICK SEARCH:")
        style_range(ws, 1, row, input_col - 1, row,
                    fill=make_fill(palette['tint_bg']),
                    font=make_font(8.5, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='right', vertical='center', indent=1),
                    border=make_border(all_color=palette['border']))

    # Input cell (merge 2 cols for comfort if room)
    inp_end = min(input_col + 1, end_col - 2) if (end_col - input_col) >= 4 else input_col
    if inp_end > input_col:
        ws.merge_cells(start_row=row, start_column=input_col, end_row=row, end_column=inp_end)
    inp = ws.cell(row=row, column=input_col, value="")
    style_range(ws, input_col, row, inp_end, row,
                fill=make_fill(SEMANTIC['input_bg']),
                font=make_font(9.5, bold=True, color='92400E'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=Border(top=med_side(SEMANTIC['input_bd']), bottom=med_side(SEMANTIC['input_bd']),
                              left=med_side(SEMANTIC['input_bd']), right=med_side(SEMANTIC['input_bd'])))
    inp_ref = f"${get_column_letter(input_col)}${row}"

    # Build concatenated expression for match counting
    r1, r2 = table_first_data_row, table_last_row
    rng_parts = [f"{cl}{r1}:{cl}{r2}" for cl in search_concat_cols]
    concat_rng = '&" "&'.join(rng_parts)
    row_parts = [f"${cl}{r1}" for cl in search_concat_cols]
    concat_row = '&" "&'.join(row_parts)

    stat_col = inp_end + 1
    ws.cell(row=row, column=stat_col, value="Matches:")
    style_range(ws, stat_col, row, stat_col, row,
                fill=make_fill(palette['tint_bg']),
                font=make_font(8.5, bold=True, color=palette['muted']),
                alignment=Alignment(horizontal='right', vertical='center'),
                border=make_border(all_color=palette['border']))

    cnt_col = stat_col + 1
    cnt_cell = ws.cell(
        row=row, column=cnt_col,
        value=f'=IF({inp_ref}="",COUNTA({id_col_letter}{r1}:{id_col_letter}{r2}),SUMPRODUCT(--ISNUMBER(SEARCH({inp_ref},{concat_rng}))))'
    )
    style_range(ws, cnt_col, row, cnt_col, row,
                fill=make_fill('FFFFFF'),
                font=make_font(9.5, bold=True, color=palette['accent']),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color=palette['border']),
                num_format=FMT_INT)

    if sum_col_letter and cnt_col + 2 <= end_col:
        ws.cell(row=row, column=cnt_col + 1, value="Match Amt:")
        style_range(ws, cnt_col + 1, row, cnt_col + 1, row,
                    fill=make_fill(palette['tint_bg']),
                    font=make_font(8.5, bold=True, color=palette['muted']),
                    alignment=Alignment(horizontal='right', vertical='center'),
                    border=make_border(all_color=palette['border']))
        sum_end = min(cnt_col + 2, end_col)
        sc = ws.cell(
            row=row, column=sum_end,
            value=f'=IF({inp_ref}="",SUBTOTAL(109,{sum_col_letter}{r1}:{sum_col_letter}{r2}),SUMPRODUCT(--ISNUMBER(SEARCH({inp_ref},{concat_rng})),{sum_col_letter}{r1}:{sum_col_letter}{r2}))'
        )
        style_range(ws, sum_end, row, sum_end, row,
                    fill=make_fill('FFFFFF'),
                    font=make_font(9, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='right', vertical='center'),
                    border=make_border(all_color=palette['border']),
                    num_format=FMT_INR_CUR)
        tip_start = sum_end + 1
    else:
        tip_start = cnt_col + 1

    if tip_start <= end_col:
        ws.merge_cells(start_row=row, start_column=tip_start, end_row=row, end_column=end_col)
        ws.cell(row=row, column=tip_start, value="Use header ▼ arrows to Sort / Filter | Clear box to reset")
        style_range(ws, tip_start, row, end_col, row,
                    fill=make_fill(palette['tint_bg']),
                    font=make_font(8, italic=True, color=palette['muted']),
                    alignment=Alignment(horizontal='center', vertical='center'),
                    border=make_border(all_color=palette['border']))

    ws.row_dimensions[row].height = 22

    # Apply gold row-highlight conditional formatting on the full table width!
    last_cl = get_column_letter(end_col)
    cf_formula = f'AND({inp_ref}<>"",ISNUMBER(SEARCH({inp_ref},{concat_row})))'
    ws.conditional_formatting.add(
        f'A{r1}:{last_cl}{r2}',
        FormulaRule(formula=[cf_formula],
                    fill=make_fill(SEMANTIC['gold_bg']),
                    font=make_font(9.5, bold=True, color=SEMANTIC['gold_fg']))
    )
    return inp_ref


def add_excel_table(ws, table_name, ref, header_row, headers, palette,
                    col_alignments=None, col_widths=None, data_font_size=9):
    """Formats header row and attaches a true Excel ListObject Table with AutoFilter (Sort & Filter)."""
    # Style header row explicitly
    hdr_fill = make_fill(palette['primary'])
    hdr_font = make_font(8.5, bold=True, color='FFFFFF')
    hdr_bd = Border(top=med_side(palette['primary']), bottom=med_side(palette['accent']),
                    left=thin_side('475569'), right=thin_side('475569'))
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=i, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = hdr_bd
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[header_row].height = 29

    tbl = Table(displayName=table_name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name=palette['table_style'],
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    ws.add_table(tbl)

    if col_widths:
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


def add_status_cf(ws, cell_range, green_words=(), amber_words=(), red_words=(), blue_words=()):
    """Applies clean semantic conditional formatting based on exact/contains cell text."""
    for w in green_words:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator='equal', formula=[f'"{w}"'],
                       fill=make_fill(SEMANTIC['green_bg']),
                       font=make_font(8.5, bold=True, color=SEMANTIC['green_fg']))
        )
    for w in amber_words:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator='equal', formula=[f'"{w}"'],
                       fill=make_fill(SEMANTIC['amber_bg']),
                       font=make_font(8.5, bold=True, color=SEMANTIC['amber_fg']))
        )
    for w in red_words:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator='equal', formula=[f'"{w}"'],
                       fill=make_fill(SEMANTIC['red_bg']),
                       font=make_font(8.5, bold=True, color=SEMANTIC['red_fg']))
        )
    for w in blue_words:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator='equal', formula=[f'"{w}"'],
                       fill=make_fill(SEMANTIC['blue_bg']),
                       font=make_font(8.5, bold=True, color=SEMANTIC['blue_fg']))
        )


def add_dropdown(ws, sqref, formula_str, allow_blank=True, title=None, prompt=None):
    dv = DataValidation(type='list', formula1=formula_str, allow_blank=allow_blank)
    dv.error = 'Please choose a valid option from the dropdown list.'
    dv.errorTitle = 'Invalid Selection'
    if title and prompt:
        dv.promptTitle = title
        dv.prompt = prompt
    ws.add_data_validation(dv)
    dv.add(sqref)


def style_bar_chart(title, ws_data, min_col, max_col, min_row, max_row, cat_col,
                    palette, chart_type='col', grouping='clustered', width=16, height=8.5,
                    legend_pos='t', colors=None, y_title=None, show_labels=False):
    chart = BarChart()
    chart.type = chart_type
    chart.grouping = grouping
    chart.title = title
    chart.style = 10
    chart.y_axis.title = y_title
    chart.y_axis.majorGridlines = None if chart_type == 'bar' else chart.y_axis.majorGridlines
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    if max_col > min_col:
        chart.legend.position = 'b'
        chart.legend.overlay = False
    else:
        chart.legend = None
    data = Reference(ws_data, min_col=min_col, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws_data, min_col=cat_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width = width
    chart.height = height
    cp = colors or palette['chart_palette']
    for i, s in enumerate(chart.series):
        s.graphicalProperties.solidFill = cp[i % len(cp)]
        s.graphicalProperties.line.solidFill = cp[i % len(cp)]
    if show_labels:
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
        chart.dataLabels.numFmt = '#,##0'
    return chart


def style_line_chart(title, ws_data, min_col, max_col, min_row, max_row, cat_col,
                     palette, width=16, height=8.5, colors=None):
    chart = LineChart()
    chart.title = title
    chart.style = 10
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    if max_col > min_col:
        chart.legend.position = 't'
        chart.legend.overlay = False
    else:
        chart.legend = None
    data = Reference(ws_data, min_col=min_col, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws_data, min_col=cat_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width = width
    chart.height = height
    cp = colors or palette['chart_palette']
    for i, s in enumerate(chart.series):
        s.graphicalProperties.line.solidFill = cp[i % len(cp)]
        s.graphicalProperties.line.width = 28000
        s.marker.symbol = 'circle'
        s.marker.size = 6
        s.marker.graphicalProperties.solidFill = cp[i % len(cp)]
        s.marker.graphicalProperties.line.solidFill = cp[i % len(cp)]
        s.smooth = False
    return chart


def style_doughnut_chart(title, ws_data, val_col, min_row, max_row, cat_col,
                         palette, width=12, height=8.5, colors=None):
    chart = DoughnutChart()
    chart.title = title
    chart.style = 10
    chart.holeSize = 52
    chart.legend.position = 'b'
    chart.legend.overlay = False
    data = Reference(ws_data, min_col=val_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws_data, min_col=cat_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width = width
    chart.height = height
    cp = colors or palette['chart_palette']
    if chart.series:
        pts = []
        count = max_row - min_row
        for idx in range(count):
            pt = DataPoint(idx=idx)
            pt.graphicalProperties.solidFill = cp[idx % len(cp)]
            pt.graphicalProperties.line.solidFill = 'FFFFFF'
            pts.append(pt)
        chart.series[0].dPt = pts
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showPercent = True
    chart.dataLabels.showVal = False
    chart.dataLabels.showCatName = False
    chart.dataLabels.showSerName = False
    return chart


def build_universal_search_tab(wb, palette, title_prefix, modules, statuses, scope_label,
                               scope_values, records_spec, sort_options=('Date', 'Amount', 'Party', 'Status', 'Module'),
                               max_display_rows=45):
    """
    Creates BOTH:
      - Visible 'Search_Filter' tab (executive interactive Search Bar + Dropdowns + Sort + Live Results)
      - Hidden '_Search_Engine' tab (stacks all live table references + classic universal formula filter/sort)

    records_spec: list of dicts, each representing a LIVE row reference in the source sheet:
      {
        'module': 'Sales & RA Bills',
        'doc_id': "='Sales_RA_Bills'!A11",
        'date':   "='Sales_RA_Bills'!B11",
        'party':  "='Sales_RA_Bills'!D11",
        'scope':  "='Sales_RA_Bills'!C11",   # Project ID (IT) or Brand (SM)
        'cat':    "='Sales_RA_Bills'!G11",
        'desc':   "='Sales_RA_Bills'!H11",
        'base':   "='Sales_RA_Bills'!L11",
        'gst':    "='Sales_RA_Bills'!P11",
        'total':  "='Sales_RA_Bills'!Q11",
        'paid':   "='Sales_RA_Bills'!R11",
        'bal':    "='Sales_RA_Bills'!S11",
        'status': "='Sales_RA_Bills'!V11",
        'ref':    "='Sales_RA_Bills'!W11",
      }
    """
    ws = wb['Search_Filter']
    eng = wb['_Search_Engine']
    eng.sheet_state = 'hidden'
    setup_sheet(ws, palette, tab_color='2563EB', show_grid=False, landscape=True, fit_height=0)

    # Engine Headers (Cols A..V)
    eng_headers = [
        'Module', 'Doc ID', 'Date', 'Party / Name', scope_label, 'Category',
        'Description / Particulars', 'Taxable / Base', 'GST', 'Total Amt',
        'Paid / Settled', 'Balance', 'Status', 'Ref / GST / E-Way',
        'SearchText', 'PassFilter', 'SortTextKey', 'SortNumKey', 'RowID',
        'RankText', 'RankNum', 'FinalRank'
    ]
    for ci, h in enumerate(eng_headers, 1):
        eng.cell(row=1, column=ci, value=h)

    n = len(records_spec)
    last_eng_row = n + 1

    # Control cell references on Search_Filter:
    # Keyword: C5, Module: F5, Status: I5, Scope(Project/Brand): L5, SortBy: F6, SortOrder: I6
    kw_ref = "'Search_Filter'!$C$5"
    mod_ref = "'Search_Filter'!$F$5"
    sts_ref = "'Search_Filter'!$I$5"
    scp_ref = "'Search_Filter'!$L$5"
    sort_ref = "'Search_Filter'!$F$6"
    ord_ref = "'Search_Filter'!$I$6"

    for idx, rec in enumerate(records_spec, start=2):
        eng.cell(row=idx, column=1, value=rec['module'])
        eng.cell(row=idx, column=2, value=rec['doc_id'])
        eng.cell(row=idx, column=3, value=rec['date'])
        eng.cell(row=idx, column=4, value=rec['party'])
        eng.cell(row=idx, column=5, value=rec['scope'])
        eng.cell(row=idx, column=6, value=rec['cat'])
        eng.cell(row=idx, column=7, value=rec['desc'])
        eng.cell(row=idx, column=8, value=rec['base'])
        eng.cell(row=idx, column=9, value=rec['gst'])
        eng.cell(row=idx, column=10, value=rec['total'])
        eng.cell(row=idx, column=11, value=rec['paid'])
        eng.cell(row=idx, column=12, value=rec['bal'])
        eng.cell(row=idx, column=13, value=rec['status'])
        eng.cell(row=idx, column=14, value=rec['ref'])
        # O: SearchText (concat all searchable fields cleanly)
        eng.cell(row=idx, column=15, value=f'=UPPER(A{idx}&" | "&B{idx}&" | "&D{idx}&" | "&E{idx}&" | "&F{idx}&" | "&G{idx}&" | "&M{idx}&" | "&N{idx})')
        # P: PassFilter (1 if matches keyword + module + status + scope and non-blank Doc ID)
        eng.cell(
            row=idx, column=16,
            value=(
                f'=IF(AND(B{idx}<>"",'
                f'OR({mod_ref}="ALL",{mod_ref}="",A{idx}={mod_ref}),'
                f'OR({sts_ref}="ALL",{sts_ref}="",UPPER(M{idx})=UPPER({sts_ref})),'
                f'OR({scp_ref}="ALL",{scp_ref}="",UPPER(E{idx})=UPPER({scp_ref})),'
                f'OR({kw_ref}="",ISNUMBER(SEARCH({kw_ref},O{idx})))),1,0)'
            )
        )
        # Q: SortTextKey (always uppercase text for alphabetical sorting)
        eng.cell(
            row=idx, column=17,
            value=f'=UPPER(IF({sort_ref}="Party",D{idx}&"",IF({sort_ref}="Status",M{idx}&"",IF({sort_ref}="Module",A{idx}&"",B{idx}&""))))'
        )
        # R: SortNumKey (always numeric for Date/Amount sorting)
        eng.cell(
            row=idx, column=18,
            value=f'=IF({sort_ref}="Amount",N(J{idx}),IF({sort_ref}="Balance",N(L{idx}),N(C{idx})))'
        )
        # S: RowID
        eng.cell(row=idx, column=19, value=idx - 1)
        # T: RankText (COUNTIFS ascending/descending with deterministic RowID tie-breaker)
        eng.cell(
            row=idx, column=20,
            value=(
                f'=IF(P{idx}=1,'
                f'IF({ord_ref}="Asc",'
                f'COUNTIFS($P$2:$P${last_eng_row},1,$Q$2:$Q${last_eng_row},"<"&Q{idx}),'
                f'COUNTIFS($P$2:$P${last_eng_row},1,$Q$2:$Q${last_eng_row},">"&Q{idx}))'
                f'+COUNTIFS($P$2:$P${last_eng_row},1,$Q$2:$Q${last_eng_row},Q{idx},$S$2:$S${last_eng_row},"<"&S{idx})+1,"")'
            )
        )
        # U: RankNum (numeric COUNTIFS ascending/descending with deterministic RowID tie-breaker)
        eng.cell(
            row=idx, column=21,
            value=(
                f'=IF(P{idx}=1,'
                f'IF({ord_ref}="Asc",'
                f'COUNTIFS($P$2:$P${last_eng_row},1,$R$2:$R${last_eng_row},"<"&R{idx}),'
                f'COUNTIFS($P$2:$P${last_eng_row},1,$R$2:$R${last_eng_row},">"&R{idx}))'
                f'+COUNTIFS($P$2:$P${last_eng_row},1,$R$2:$R${last_eng_row},R{idx},$S$2:$S${last_eng_row},"<"&S{idx})+1,"")'
            )
        )
        # V: FinalRank
        eng.cell(
            row=idx, column=22,
            value=f'=IF(OR({sort_ref}="Date",{sort_ref}="Amount",{sort_ref}="Balance"),U{idx},T{idx})'
        )

    # --- Build Visual Search_Filter Console ---
    max_col = 14
    add_banner(
        ws, palette, max_col,
        f"{title_prefix} — UNIVERSAL SEARCH, SORT & MULTI-FILTER CONSOLE",
        "Search across ALL modules live (Invoices, Purchases, Sub-Contractors/Orders, Expenses, Cash & Bank, Claims) • Classic 100% Excel-compatible formulas (zero macros needed)",
        back_to_dash=True
    )

    add_section_header(ws, 4, 1, max_col, "  SEARCH BAR & FILTER CONTROLS  (Edit amber cells — results & totals update instantaneously)", palette)

    # Row 5: Keyword (A5:B5 label, C5:D5 input) | Module (E5 lbl, F5:G5) | Status (H5 lbl, I5:J5) | Scope (K5 lbl, L5:M5) | Tip (N5)
    ws.row_dimensions[5].height = 24
    ws.merge_cells('A5:B5')
    ws.cell(row=5, column=1, value="Keyword Search:")
    style_range(ws, 1, 5, 2, 5, fill=make_fill(palette['tint_bg']),
                font=make_font(9, bold=True, color=palette['primary']),
                alignment=Alignment(horizontal='right', vertical='center', indent=1),
                border=make_border(all_color=palette['border']))
    ws.merge_cells('C5:D5')
    ws['C5'] = ""
    style_range(ws, 3, 5, 4, 5, fill=make_fill(SEMANTIC['input_bg']),
                font=make_font(10, bold=True, color='92400E'),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=Border(top=med_side(SEMANTIC['input_bd']), bottom=med_side(SEMANTIC['input_bd']),
                              left=med_side(SEMANTIC['input_bd']), right=med_side(SEMANTIC['input_bd'])))

    def _filter_pair(col_lbl, col_val_start, col_val_end, lbl, default_val, row=5):
        ws.cell(row=row, column=col_lbl, value=lbl)
        style_range(ws, col_lbl, row, col_lbl, row, fill=make_fill(palette['tint_bg']),
                    font=make_font(9, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='right', vertical='center'),
                    border=make_border(all_color=palette['border']))
        if col_val_end > col_val_start:
            ws.merge_cells(start_row=row, start_column=col_val_start, end_row=row, end_column=col_val_end)
        ws.cell(row=row, column=col_val_start, value=default_val)
        style_range(ws, col_val_start, row, col_val_end, row, fill=make_fill(SEMANTIC['input_bg']),
                    font=make_font(9.5, bold=True, color=palette['primary']),
                    alignment=Alignment(horizontal='center', vertical='center'),
                    border=Border(top=med_side(SEMANTIC['input_bd']), bottom=med_side(SEMANTIC['input_bd']),
                                  left=med_side(SEMANTIC['input_bd']), right=med_side(SEMANTIC['input_bd'])))

    _filter_pair(5, 6, 7, "Module:", "ALL", row=5)
    _filter_pair(8, 9, 10, "Status:", "ALL", row=5)
    _filter_pair(11, 12, 13, f"{scope_label}:", "ALL", row=5)
    ws['N5'] = "Blank / ALL = All"
    style_range(ws, 14, 5, 14, 5, fill=make_fill(palette['tint_bg']),
                font=make_font(7.8, italic=True, color=palette['muted']),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color=palette['border']))

    # Row 6: Hint (A6:D6) | Sort By (E6 lbl, F6:G6) | Sort Order (H6 lbl, I6:J6) | Showing info (K6:N6)
    ws.row_dimensions[6].height = 22
    ws.merge_cells('A6:D6')
    ws['A6'] = "Matches partial text in ID, Party, Category, Desc, Status & Ref"
    style_range(ws, 1, 6, 4, 6, fill=make_fill('FFFFFF'),
                font=make_font(8, italic=True, color=palette['muted']),
                alignment=Alignment(horizontal='left', vertical='center', indent=1),
                border=make_border(all_color=palette['border']))
    _filter_pair(5, 6, 7, "Sort By:", "Date", row=6)
    _filter_pair(8, 9, 10, "Sort Order:", "Desc", row=6)
    ws.merge_cells('K6:N6')
    ws['K6'] = f'="Showing "&MIN({max_display_rows},SUM(\'_Search_Engine\'!$P$2:$P${last_eng_row}))&" of "&SUM(\'_Search_Engine\'!$P$2:$P${last_eng_row})&" matches ("&COUNTA(\'_Search_Engine\'!$B$2:$B${last_eng_row})&" indexed)"'
    style_range(ws, 11, 6, 14, 6, fill=make_fill(palette['soft_bg']),
                font=make_font(8.8, bold=True, color=palette['primary']),
                alignment=Alignment(horizontal='center', vertical='center'),
                border=make_border(all_color=palette['border']))

    # Dropdown Validations — write list source into column Z (hidden clean helper zone on Search_Filter or Settings!)
    helper_col = 26  # Column Z on hidden _Search_Engine
    eng.cell(row=1, column=helper_col, value='Modules')
    for i, v in enumerate(['ALL'] + list(modules), start=2):
        eng.cell(row=i, column=helper_col, value=v)
    eng.cell(row=1, column=helper_col + 1, value='Statuses')
    for i, v in enumerate(['ALL'] + list(statuses), start=2):
        eng.cell(row=i, column=helper_col + 1, value=v)
    eng.cell(row=1, column=helper_col + 2, value='Scopes')
    for i, v in enumerate(['ALL'] + list(scope_values), start=2):
        eng.cell(row=i, column=helper_col + 2, value=v)
    eng.cell(row=1, column=helper_col + 3, value='SortBy')
    for i, v in enumerate(sort_options, start=2):
        eng.cell(row=i, column=helper_col + 3, value=v)
    eng.cell(row=1, column=helper_col + 4, value='SortOrder')
    eng.cell(row=2, column=helper_col + 4, value='Desc')
    eng.cell(row=3, column=helper_col + 4, value='Asc')

    add_dropdown(ws, 'F5', f"='_Search_Engine'!$Z$2:$Z${1 + len(modules) + 1}")
    add_dropdown(ws, 'I5', f"='_Search_Engine'!$AA$2:$AA${1 + len(statuses) + 1}")
    add_dropdown(ws, 'L5', f"='_Search_Engine'!$AB$2:$AB${1 + len(scope_values) + 1}")
    add_dropdown(ws, 'F6', f"='_Search_Engine'!$AC$2:$AC${1 + len(sort_options)}")
    add_dropdown(ws, 'I6', "='_Search_Engine'!$AD$2:$AD$3")

    # KPI Summary Strip (Rows 8-9)
    ws.row_dimensions[7].height = 7
    ws.row_dimensions[8].height = 15
    ws.row_dimensions[9].height = 24
    add_kpi_card(ws, 8, 1, 2, "Matching Records", f"=SUM('_Search_Engine'!$P$2:$P${last_eng_row})", palette, FMT_INT, accent_color='2563EB')
    add_kpi_card(ws, 8, 3, 5, "Total Taxable / Base", f"=SUMIFS('_Search_Engine'!$H$2:$H${last_eng_row},'_Search_Engine'!$P$2:$P${last_eng_row},1)", palette, FMT_INR_CUR)
    add_kpi_card(ws, 8, 6, 8, "Total GST Component", f"=SUMIFS('_Search_Engine'!$I$2:$I${last_eng_row},'_Search_Engine'!$P$2:$P${last_eng_row},1)", palette, FMT_INR_CUR)
    add_kpi_card(ws, 8, 9, 10, "Gross Total Amt", f"=SUMIFS('_Search_Engine'!$J$2:$J${last_eng_row},'_Search_Engine'!$P$2:$P${last_eng_row},1)", palette, FMT_INR_CUR)
    add_kpi_card(ws, 8, 11, 12, "Total Paid / Settled", f"=SUMIFS('_Search_Engine'!$K$2:$K${last_eng_row},'_Search_Engine'!$P$2:$P${last_eng_row},1)", palette, FMT_INR_CUR, accent_color='166534')
    add_kpi_card(ws, 8, 13, 14, "Total Balance Pending", f"=SUMIFS('_Search_Engine'!$L$2:$L${last_eng_row},'_Search_Engine'!$P$2:$P${last_eng_row},1)", palette, FMT_INR_CUR, accent_color='DC2626')
    ws.row_dimensions[10].height = 7

    # Results Headers (Row 11)
    hdr_row = 11
    headers = ['#', 'Module', 'Doc ID', 'Date', 'Party / Name', scope_label,
               'Category', 'Description', 'Base Amt (₹)', 'GST (₹)', 'Total Amt (₹)',
               'Paid (₹)', 'Balance (₹)', 'Status']
    widths = [4.5, 16, 13, 11.5, 22, 13, 15, 26, 13, 11, 13.5, 13, 13, 13]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=hdr_row, column=ci, value=h)
        c.fill = make_fill(palette['primary'])
        c.font = make_font(8.5, bold=True, color='FFFFFF')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = Border(top=med_side(palette['primary']), bottom=med_side(palette['accent']),
                          left=thin_side('475569'), right=thin_side('475569'))
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[hdr_row].height = 26

    # Results Data Rows (12 .. 12+max_display_rows-1)
    # Eng cols: 1=Mod, 2=ID, 3=Date, 4=Party, 5=Scope, 6=Cat, 7=Desc, 8=Base, 9=GST, 10=Total, 11=Paid, 12=Bal, 13=Status, 22=FinalRank
    eng_map = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]
    for k in range(1, max_display_rows + 1):
        rr = hdr_row + k
        ws.row_dimensions[rr].height = 18
        bg = make_fill(palette['stripe'] if k % 2 == 0 else 'FFFFFF')
        bd = make_border(all_color='E2E8F0')
        ws.cell(row=rr, column=1, value=k)
        style_range(ws, 1, rr, 1, rr, fill=bg, font=make_font(8.5, bold=True, color=palette['muted']),
                    alignment=Alignment(horizontal='center', vertical='center'), border=bd)
        for col_offset, eng_col in enumerate(eng_map, start=2):
            ec = get_column_letter(eng_col)
            cell = ws.cell(
                row=rr, column=col_offset,
                value=f'=IFERROR(INDEX(\'_Search_Engine\'!${ec}$2:${ec}${last_eng_row},MATCH($A{rr},\'_Search_Engine\'!$V$2:$V${last_eng_row},0)),"")'
            )
            cell.fill = bg
            cell.border = bd
            cell.font = make_font(8.5, bold=(col_offset in (3, 14)), color=palette['text'])
            if col_offset == 4:
                cell.number_format = FMT_DATE
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif col_offset in (9, 10, 11, 12, 13):
                cell.number_format = FMT_INR_NUM
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif col_offset in (2, 3, 6, 14):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)

    # Note: Apply semantic CF on Status col (N)
    add_status_cf(
        ws, f'N12:N{hdr_row + max_display_rows}',
        green_words=('Paid', 'Reconciled', 'Verified', 'VERIFIED', 'Closed', 'CLOSED - RECONCILED', 'Cleared', 'RECONCILED', 'Approved'),
        amber_words=('Partial', 'Pending', 'Pending Clearance', 'Watch', 'PENDING CLAIM', 'PARTIAL', 'INSTALL PENDING', 'Due'),
        red_words=('Overdue', 'HOLD', 'Hold', 'Variance', 'VARIANCE', 'Mismatch', 'HOLD - PAYMENT PENDING', 'HOLD - Missing Doc', 'DISPATCH HOLD', 'BALANCE DUE'),
        blue_words=('In Transit', 'Retention Hold', 'CLEARED FOR DISPATCH', 'HOLD - CLIENT UNPAID')
    )
    # Hide row numbers beyond matches? Keep blank clean rows via formatting (white text if Doc ID blank)
    ws.conditional_formatting.add(
        f'A12:A{hdr_row + max_display_rows}',
        FormulaRule(formula=['$C12=""'], font=make_font(8.5, color='FFFFFF'))
    )

    ws.freeze_panes = 'A12'
    ws.print_title_rows = '1:11'
