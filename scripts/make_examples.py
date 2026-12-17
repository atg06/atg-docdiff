"""Regenerate examples/ (real files saved by LibreOffice, so they carry cached values).

Story: an AI agent was asked to "update the Q3 budget, the contract and the deck".
v1 = before, v2 = after. Requires: openpyxl, python-docx, python-pptx, soffice.

    python scripts/make_examples.py
"""

import os
import shutil
import subprocess
import sys
import tempfile

import docx
import openpyxl
import pptx
from openpyxl.comments import Comment

OUT = os.path.join(os.path.dirname(__file__), "..", "examples")


def budget(path, v2):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws.append(["Item", "Units", "Unit cost", "Total"])
    items = ["Servers", "Licenses", "Laptops", "Travel", "Training", "Office", "Marketing", "Support"]
    for i, name in enumerate(items, start=2):
        ws.append([name, 10 + i, 100 + 25 * i, f"=B{i}*C{i}"])
    last = len(items) + 1
    ws[f"A{last + 1}"] = "Total"
    ws[f"D{last + 1}"] = f"=SUM(D2:D{last})"
    ws["F1"] = "Tax rate"
    ws["G1"] = 0.18
    ws[f"E{last + 1}"] = f"=D{last + 1}*(1+G1)"
    ws["A1"].comment = Comment("Owner: finance team", "Finance")
    rates = wb.create_sheet("Rates")
    rates.append(["Month", "FX"])
    for m in range(1, 13):
        rates.append([f"2025-{m:02d}", 30 + m * 0.5])
    if v2:
        ws["B3"] = 14                       # input edit (legit)
        ws["D5"] = 3375                     # formula overwritten with a typed number
        for r in range(2, last + 1):        # "add 10% contingency" pasted into every row
            if r != 5:
                ws[f"D{r}"] = f"=B{r}*C{r}*1.1"
        ws[f"E{last + 1}"] = f"=D{last + 1}*(1+G1)/H1"   # divides by an empty cell
        ws["A1"].comment = Comment("Owner: finance team (reviewed)", "Finance")
        scratch = wb.create_sheet("tmp_agent")
        scratch["A1"] = "scratch values used by the agent"
        scratch.sheet_state = "hidden"
        rates.title = "FX Rates"
    wb.save(path)


def contract(path, v2):
    d = docx.Document()
    d.add_heading("Service Agreement", 0)
    d.add_heading("1. Payment", 1)
    d.add_paragraph("The client pays each invoice within 30 days of receipt." if not v2 else
                    "The client pays each invoice within 45 days of receipt.")
    d.add_paragraph("Late payments accrue interest of 1% per month.")
    d.add_heading("2. Term", 1)
    d.add_paragraph("This agreement runs for 12 months.")
    if v2:
        d.add_paragraph("Either party may terminate with 60 days written notice.", style="List Bullet")
    d.add_paragraph("Renewal is automatic unless cancelled.", style="List Bullet")
    t = d.add_table(rows=3, cols=2)
    for r, (k, v) in enumerate([("Fee", "$4,000 / month" if not v2 else "$4,400 / month"), ("Support", "Business hours"), ("SLA", "99.5%")]):
        t.cell(r, 0).text, t.cell(r, 1).text = k, v
    d.save(path)


def deck(path, v2):
    p = pptx.Presentation()
    s = p.slides.add_slide(p.slide_layouts[0])
    s.shapes.title.text = "Q3 Review"
    s.placeholders[1].text = "Finance team"
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text = "Revenue"
    s.placeholders[1].text_frame.text = "Revenue grew 12%" if not v2 else "Revenue grew 21%"
    s.placeholders[1].text_frame.add_paragraph().text = "Driven by EMEA"
    s.notes_slide.notes_text_frame.text = "Mention the new contracts." if not v2 else "Mention the new contracts and the FX effect."
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text = "Next steps"
    s.placeholders[1].text = "Hire two engineers"
    p.save(path)


def main():
    if not shutil.which("soffice"):
        sys.exit("soffice (LibreOffice) is required")
    os.makedirs(OUT, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        made = []
        for v2 in (False, True):
            tag = "v2" if v2 else "v1"
            for fn, ext in ((budget, "xlsx"), (contract, "docx"), (deck, "pptx")):
                name = {"xlsx": "budget", "docx": "contract", "pptx": "deck"}[ext]
                src = os.path.join(tmp, f"{name}_{tag}.{ext}")
                fn(src, v2)
                made.append(src)
        for src in made:
            ext = src.rsplit(".", 1)[1]
            filt = {"xlsx": "xlsx:Calc MS Excel 2007 XML", "docx": "docx:MS Word 2007 XML",
                    "pptx": "pptx:Impress MS PowerPoint 2007 XML"}[ext]
            subprocess.run(["soffice", "--headless", "--convert-to", filt, "--outdir", OUT, src],
                           check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
    print("examples written to", os.path.abspath(OUT))


if __name__ == "__main__":
    main()
