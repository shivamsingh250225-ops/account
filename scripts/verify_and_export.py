"""
Opens both generated workbooks in real Microsoft Excel (COM),
recalculates all formulas, audits EVERY cell for Excel errors,
stress-tests the Universal Search & Filter console + inline search bars,
saves recalculated cached values, and exports PDF previews for visual inspection.
"""
import os
import win32com.client as win32

BASE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'workbooks')
PDF_DIR = os.path.join(os.path.dirname(BASE), 'docs')
os.makedirs(PDF_DIR, exist_ok=True)

EXCEL_ERR_CODES = {
    -2146826281: '#DIV/0!',
    -2146826246: '#N/A',
    -2146826259: '#NAME?',
    -2146826288: '#NULL!',
    -2146826252: '#NUM!',
    -2146826265: '#REF!',
    -2146826273: '#VALUE!',
}

def audit_workbook(xl, fname, test_kw, test_mod, inline_sheet, inline_cell, inline_kw, inline_cnt_cell, pdf_sheets):
    path = os.path.join(BASE, fname)
    print("\n" + "=" * 72)
    print(f"AUDITING: {fname}")
    print("=" * 72)
    wb = xl.Workbooks.Open(path)
    try:
        xl.CalculateFullRebuild()
        total_errors = 0
        for sh in wb.Worksheets:
            ur = sh.UsedRange
            vals = ur.Value
            if vals is None:
                continue
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            elif vals and not isinstance(vals[0], tuple):
                vals = (vals,)
            r0 = ur.Row
            c0 = ur.Column
            sh_errs = []
            for ri, row in enumerate(vals):
                for ci, v in enumerate(row):
                    if isinstance(v, int) and v in EXCEL_ERR_CODES:
                        sh_errs.append((f"{sh.Cells(r0+ri, c0+ci).Address}", EXCEL_ERR_CODES[v], sh.Cells(r0+ri, c0+ci).Formula))
                    elif isinstance(v, str) and (v.startswith('#REF!') or v.startswith('#DIV/0!') or v.startswith('#VALUE!') or v.startswith('#NAME?') or v.startswith('#NUM!') or v == '#N/A'):
                        sh_errs.append((f"{sh.Cells(r0+ri, c0+ci).Address}", v, sh.Cells(r0+ri, c0+ci).Formula))
            if sh_errs:
                total_errors += len(sh_errs)
                print(f"  [ERROR] Sheet '{sh.Name}': {len(sh_errs)} errors")
                for addr, err, frm in sh_errs[:10]:
                    print(f"     {addr} = {err}  | Formula: {frm}")
            else:
                print(f"  [OK] Sheet '{sh.Name}' (0 formula errors)")

        # Check negative inventory closing qty
        inv = wb.Worksheets('Inventory')
        neg_inv = []
        for r in range(11, 27 if 'Interior' in fname else 23):
            q = inv.Cells(r, 9).Value
            if q is not None and q < 0:
                neg_inv.append((inv.Cells(r, 1).Value, q))
        print(f"  Negative Inventory Check: {neg_inv if neg_inv else 'NONE (all >= 0)'}")

        # Print key Dashboard KPIs
        dash = wb.Worksheets('Dashboard')
        print("  Dashboard KPIs:")
        for lbl_cell, val_cell in [('A4','A5'), ('E4','E5'), ('I4','I5'), ('M4','M5'),
                                   ('A8','A9'), ('E8','E9'), ('I8','I9'), ('M8','M9')]:
            print(f"    {dash.Range(lbl_cell).Value}: {dash.Range(val_cell).Text}")

        # BRS Check
        cb = wb.Worksheets('Cash_Bank')
        print(f"  BRS Consolidated: Book={cb.Range('J9').Text} | BankStmt={cb.Range('N9').Text} | Diff={cb.Range('P9' if 'Interior' in fname else 'O9').Text} | Status={cb.Range('Q9' if 'Interior' in fname else 'P9').Text}")

        # Stress test Universal Search Bar
        sf = wb.Worksheets('Search_Filter')
        print("  Search_Filter Tests:")
        print(f"    Default ALL (Date Desc): Matches={sf.Range('A9').Value} | Row1={sf.Range('B12').Value} / {sf.Range('C12').Value} / {sf.Range('E12').Value} / Amt={sf.Range('K12').Text}")
        sf.Range('C5').Value = test_kw
        sf.Range('F6').Value = 'Amount'
        sf.Range('I6').Value = 'Desc'
        xl.Calculate()
        print(f"    Keyword='{test_kw}' (Amount Desc): Matches={sf.Range('A9').Value} | Row1={sf.Range('C12').Value} / {sf.Range('E12').Value} / Amt={sf.Range('K12').Text}")
        sf.Range('C5').Value = ''
        sf.Range('F5').Value = test_mod
        sf.Range('F6').Value = 'Party'
        sf.Range('I6').Value = 'Asc'
        xl.Calculate()
        print(f"    Module='{test_mod}' (Party Asc): Matches={sf.Range('A9').Value} | Row1={sf.Range('C12').Value} / {sf.Range('E12').Value} / Row2={sf.Range('E13').Value}")
        # Reset cleanly
        sf.Range('C5').Value = ''
        sf.Range('F5').Value = 'ALL'
        sf.Range('I5').Value = 'ALL'
        sf.Range('L5').Value = 'ALL'
        sf.Range('F6').Value = 'Date'
        sf.Range('I6').Value = 'Desc'
        xl.Calculate()

        # Stress test Inline Search Bar
        ins = wb.Worksheets(inline_sheet)
        ins.Range(inline_cell).Value = inline_kw
        xl.Calculate()
        print(f"  Inline Search '{inline_sheet}' ({inline_kw}): Matches={ins.Range(inline_cnt_cell).Value}")
        ins.Range(inline_cell).Value = ''
        xl.Calculate()

        # Verify 20% missing PAN TDS check
        if 'Interior' in fname:
            sc = wb.Worksheets('SubContractors')
            print(f"  Missing-PAN 20% TDS Check (SC-016 Suresh Plumbing): PAN={sc.Range('N26').Value}, Rate={sc.Range('O26').Text}, TDS={sc.Range('P26').Text}")
            pur = wb.Worksheets('Purchases')
            print(f"  3-Way Match Hold Check: PUR-019={pur.Range('W29').Value}, PUR-023={pur.Range('W33').Value}")
        else:
            ac = wb.Worksheets('Architect_Comm')
            print(f"  Missing-PAN 20% TDS Check (CM-008 Kabir Verma): PAN={ac.Range('F18').Value}, Gross={ac.Range('L18').Text}, TDS={ac.Range('N18').Text}")
            od = wb.Worksheets('Orders_Dispatch')
            print(f"  Pre-Dispatch Gate Check: ORD-115={od.Range('Q25').Value}, ORD-116={od.Range('Q26').Value}, ORD-117={od.Range('Q27').Value}")

        # Excel COM chart layout polish (eliminates title/legend overlap natively!)
        for sh in wb.Worksheets:
            for ch_obj in sh.ChartObjects():
                ch = ch_obj.Chart
                ch.HasTitle = True
                try:
                    ch.ChartTitle.IncludeInLayout = True
                except Exception:
                    pass
                if ch.HasLegend:
                    ch.Legend.Position = -4107  # xlLegendPositionBottom
                    ch.Legend.IncludeInLayout = True
                    ch.Legend.Font.Size = 8
                try:
                    ch.Axes(1).TickLabels.Font.Size = 7.5
                    ch.Axes(2).TickLabels.Font.Size = 7.5
                except Exception:
                    pass
        # Tighten Dashboard chart row heights so ALL 5 charts fit strictly on Page 1!
        dash_sh = wb.Worksheets('Dashboard')
        brk_row = 57 if 'Interior' in fname else 56
        for rr in range(25, brk_row):
            dash_sh.Rows(rr).RowHeight = 11.2
        dash_sh.ResetAllPageBreaks()
        dash_sh.HPageBreaks.Add(dash_sh.Rows(brk_row))
        for ch_obj in dash_sh.ChartObjects():
            bottom_y = ch_obj.Top + ch_obj.Height
            limit_y = dash_sh.Rows(brk_row).Top - 4
            if bottom_y > limit_y:
                ch_obj.Height = max(120, limit_y - ch_obj.Top)
        dash_sh.PageSetup.FitToPagesWide = 1
        dash_sh.PageSetup.FitToPagesTall = 2

        # Print check KPIs from new Future_Role_Roadmap & Build_Learning_Guide tabs
        fr = wb.Worksheets('Future_Role_Roadmap')
        bg_sh = wb.Worksheets('Build_Learning_Guide')
        print(f"  Future_Role_Roadmap KPIs: Projects={fr.Range('A5').Text} | AvgProg={fr.Range('D5').Text} | SkillReady={fr.Range('G5').Text}")
        print(f"  Build_Learning_Guide KPIs: Steps={bg_sh.Range('A5').Text} | Formulas={bg_sh.Range('D5').Text} | Labs={bg_sh.Range('G5').Text} | Mastery={bg_sh.Range('J5').Text}")

        # Save recalculated cached values
        wb.Save()

        # Export selected sheets as PDF for visual inspection
        prefix = 'IT' if 'Interior' in fname else 'SM'
        for sname in pdf_sheets:
            sh = wb.Worksheets(sname)
            pdf_out = os.path.join(PDF_DIR, f"{prefix}_{sname}.pdf")
            sh.ExportAsFixedFormat(0, pdf_out)  # 0 = xlTypePDF
            print(f"  Exported PDF: {pdf_out}")

        print(f"  TOTAL ERRORS IN {fname}: {total_errors}")
        return total_errors
    finally:
        wb.Close(SaveChanges=False)


def main():
    xl = win32.DispatchEx('Excel.Application')
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    try:
        e1 = audit_workbook(
            xl,
            'Interior_Tomorrow_Accounting_Suite.xlsx',
            test_kw='Overdue', test_mod='Purchases',
            inline_sheet='Purchases', inline_cell='C7', inline_kw='Avadh', inline_cnt_cell='F7',
            pdf_sheets=['Dashboard', 'Future_Role_Roadmap', 'Build_Learning_Guide']
        )
        e2 = audit_workbook(
            xl,
            'Semblance_Showroom_Accounting_Suite.xlsx',
            test_kw='Sleek', test_mod='Orders & Dispatch',
            inline_sheet='Orders_Dispatch', inline_cell='C7', inline_kw='Fenesta', inline_cnt_cell='F7',
            pdf_sheets=['Dashboard', 'Future_Role_Roadmap', 'Build_Learning_Guide']
        )
        print(f"\n=== AUDIT COMPLETE | IT Errors={e1} | SM Errors={e2} ===")
    finally:
        xl.Quit()

if __name__ == '__main__':
    main()
