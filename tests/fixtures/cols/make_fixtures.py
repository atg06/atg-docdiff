"""Fake-data fixtures for OZ-047 (tests/test_oz047_cols.py). Run in a scratch dir with an `in/` folder:
   python3 make_fixtures.py && cd in && soffice --headless --convert-to xlsx --outdir ../out *.xlsx
The LibreOffice re-save adds cached values. openpyxl is needed only to regenerate."""
import openpyxl
from openpyxl.utils import get_column_letter as L

items = [("Rent", 1200, 1200, 1200), ("Food", 400, 420, 390), ("Travel", 150, 90, 210), ("Fun", 80, 120, 60), ("Misc", 50, 40, 70)]

def budget(ins_col=None, del_col=None, ins_row=None):
    """Budget sheet (A=item, B..D months, E=total) + Summary sheet pointing into it."""
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Budget"
    sm = wb.create_sheet("Summary")
    months = ["Jan", "Feb", "Mar"]
    cols = [("Item", None)] + [(m, i) for i, m in enumerate(months)] + [("Total", None)]
    # logical layout then apply the structural edit on column numbers
    first, last = 2, 4           # month columns
    if ins_col == 2:             # new column B (fake "Dec" carry-over)
        first, last = 3, 5
    if del_col == 3:             # month Feb removed
        first, last = 2, 3
    rows = list(range(2, 7))
    r0 = lambda r: r + (1 if ins_row and r >= ins_row else 0)
    tot_col = last + 1
    ws.cell(1, 1, "Item")
    c = 2
    mcols = []
    if ins_col == 2:
        ws.cell(1, c, "Dec"); mcols.append(("Dec", c)); c += 1
    for i, m in enumerate(months):
        if del_col == 3 and m == "Feb":
            continue
        ws.cell(1, c, m); mcols.append((m, c)); c += 1
    ws.cell(1, c, "Total"); tcol = c
    for k, (name, *vals) in enumerate(items):
        r = r0(2 + k)
        ws.cell(r, 1, name)
        for m, cc in mcols:
            if m == "Dec":
                ws.cell(r, cc, 100 + 10 * k)
            else:
                ws.cell(r, cc, vals[months.index(m)])
        ws.cell(r, tcol, f"=SUM({L(first)}{r}:{L(last)}{r})")
    if ins_row:
        ws.cell(ins_row, 1, "Gym")
        for m, cc in mcols:
            ws.cell(ins_row, cc, 30)
        ws.cell(ins_row, tcol, f"=SUM({L(first)}{ins_row}:{L(last)}{ins_row})")
    tr = r0(7)
    top, bot = 2, tr - 1
    ws.cell(tr, 1, "Total")
    for cc in [x[1] for x in mcols] + [tcol]:
        ws.cell(tr, cc, f"=SUM({L(cc)}{top}:{L(cc)}{bot})")
    ws.cell(tr + 1, 1, "Average")
    ws.cell(tr + 1, tcol, f"=AVERAGE({L(first)}{tr}:{L(last)}{tr})")
    ws.cell(tr + 2, 1, "Share of rent")
    ws.cell(tr + 2, tcol, f"={L(tcol)}2/{L(tcol)}{tr}")
    # Summary: cross-sheet references
    sm["A1"] = "Grand total"; sm["B1"] = f"=Budget!{L(tcol)}{tr}"
    sm["A2"] = "Months sum"; sm["B2"] = f"=SUM(Budget!{L(first)}{tr}:{L(last)}{tr})"
    sm["A3"] = "Whole total column"; sm["B3"] = f"=SUM(Budget!{L(tcol)}:{L(tcol)})"
    sm["A4"] = "Doubled"; sm["B4"] = f"=B1*2"
    return wb

budget().save("in/budget.xlsx")
budget(ins_col=2).save("in/budget_inscol.xlsx")
budget(del_col=3).save("in/budget_delcol.xlsx")
budget(ins_col=2, ins_row=4).save("in/budget_both.xlsx")

# a broken-reference case: Summary points straight at the column that is deleted
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Data"; sm = wb.create_sheet("Report")
for r in range(1, 6):
    ws.cell(r, 1, f"r{r}"); ws.cell(r, 2, r); ws.cell(r, 3, r * 10); ws.cell(r, 4, r * 100)
ws["E1"] = "=B1+C1+D1"
sm["A1"] = "=Data!C3"; sm["A2"] = "=Data!B3+Data!D3"
wb.save("in/ref.xlsx")
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Data"; sm = wb.create_sheet("Report")
for r in range(1, 6):
    ws.cell(r, 1, f"r{r}"); ws.cell(r, 2, r); ws.cell(r, 3, r * 100)
ws["D1"] = "=B1+#REF!+C1"
sm["A1"] = "=#REF!"; sm["A2"] = "=Data!B3+Data!C3"
wb.save("in/ref_del.xlsx")
