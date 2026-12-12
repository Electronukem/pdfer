"""Two-column sample made in Word: one-column title and abstract, a two-column body, a closing note."""
import os
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from make_samples import OUT, to_pdf  # noqa: E402

TEXT = (
    "Soil moisture was logged every fifteen minutes at twelve stations along the ridge, and the readings "
    "were checked weekly against hand samples dried in the lab. Two stations drifted after heavy rain and "
    "were recalibrated; their readings from the affected weeks are marked in the data set rather than removed."
)


def set_cols(section, n, space_pt=18):
    sp = section._sectPr
    for e in sp.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cols"):
        sp.remove(e)
    sp.append(parse_xml(f'<w:cols {nsdecls("w")} w:num="{n}" w:space="{int(space_pt * 20)}"/>'))


def build(path):
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.0
    t = d.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("Ridge Soil Moisture Through the 2026 Wet Season")
    r.bold = True
    r.font.size = Pt(16)
    a = d.add_paragraph()
    a.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    a.add_run("Abstract. ").bold = True
    a.add_run("We report fifteen-minute soil moisture readings from twelve ridge stations between October "
              "and March, describe the calibration checks, and compare wet-season recharge with the dry-year "
              "record from 2024.")
    sec = d.add_section(WD_SECTION.CONTINUOUS)
    set_cols(sec, 2)
    for h in ["1. Site and stations", "2. Calibration", "3. Recharge"]:
        p = d.add_paragraph()
        rr = p.add_run(h)
        rr.bold = True
        for _ in range(2):
            q = d.add_paragraph(TEXT)
            q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    sec2 = d.add_section(WD_SECTION.CONTINUOUS)
    set_cols(sec2, 1)
    n = d.add_paragraph("Data and station logs are available from the field office on request.")
    n.alignment = WD_ALIGN_PARAGRAPH.CENTER
    n.runs[0].italic = True
    from pdfer.writer import _compat15   # save as current Word does (not Word 2010 compatibility mode)
    _compat15(d)
    d.save(path)


if __name__ == "__main__":
    src = os.path.join(OUT, "columns_src.docx")
    build(src)
    to_pdf(src, os.path.join(OUT, "columns.pdf"))
    print("wrote", os.path.join(OUT, "columns.pdf"))
