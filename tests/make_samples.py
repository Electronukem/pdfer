"""Build sample PDFs for testing: write a .docx with python-docx, export it to PDF with Word."""
import os
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "samples")


def report_doc(path):
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)

    t = d.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("Quarterly Operations Report")
    r.bold = True
    r.font.size = Pt(20)
    d.add_paragraph("Prepared for the operations committee, Q3 2026").alignment = WD_ALIGN_PARAGRAPH.CENTER

    h = d.add_paragraph()
    hr = h.add_run("1. Summary")
    hr.bold = True
    hr.font.size = Pt(14)
    hr.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

    p = d.add_paragraph(
        "Throughput across all three sites rose for the second consecutive quarter. "
        "The Denver facility recovered from the July outage faster than planned, and the new "
        "scheduling system cut idle time on the night shift by roughly a fifth. "
    )
    p.add_run("Overall output was 12% above target").bold = True
    p.add_run(", while unit costs held flat. ")
    p.add_run("Freight costs remain the main risk").italic = True
    p.add_run(" going into the fourth quarter.")

    for item in [
        "Denver back to full capacity by August 14.",
        "Night-shift idle time down from 3.1 to 2.5 hours per shift.",
        "Two supplier contracts renewed at unchanged rates.",
    ]:
        d.add_paragraph(item, style="List Bullet")

    h = d.add_paragraph()
    hr = h.add_run("2. Site figures")
    hr.bold = True
    hr.font.size = Pt(14)
    hr.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

    rows = [
        ("Site", "Units", "Target", "Variance"),
        ("Denver", "48,200", "45,000", "+7.1%"),
        ("Tulsa", "39,850", "36,000", "+10.7%"),
        ("Reno", "27,400", "23,500", "+16.6%"),
        ("Total", "115,450", "104,500", "+10.5%"),
    ]
    tbl = d.add_table(rows=len(rows), cols=4)
    tbl.style = "Table Grid"
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            c.text = val
            if i == 0 or i == len(rows) - 1:
                c.paragraphs[0].runs[0].bold = True
            if j > 0:
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    d.add_paragraph()
    d.add_paragraph(
        "Figures are preliminary and will be restated once the September freight invoices "
        "are reconciled. Variance is measured against the targets approved in June."
    )

    d.add_page_break()
    h = d.add_paragraph()
    hr = h.add_run("3. Outlook")
    hr.bold = True
    hr.font.size = Pt(14)
    hr.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    for _ in range(3):
        d.add_paragraph(
            "We expect demand to soften slightly in November before the usual December rise. "
            "The committee should weigh whether to bring the Reno expansion forward, given that "
            "the site beat its target by the widest margin and has floor space available. A "
            "decision by the end of October would let us hire before the holiday period."
        )
    d.save(path)


def to_pdf(docx_path, pdf_path):
    import win32com.client

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
        doc.SaveAs2(os.path.abspath(pdf_path), FileFormat=17)
        doc.Close(False)
    finally:
        word.Quit()


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    src = os.path.join(OUT, "report_src.docx")
    report_doc(src)
    to_pdf(src, os.path.join(OUT, "report.pdf"))
    print("wrote", os.path.join(OUT, "report.pdf"))
