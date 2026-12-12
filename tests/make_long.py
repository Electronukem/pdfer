"""A harder sample made in Word: running header, page-number footer, justified Cambria text that flows
across pages, numbered list, hyperlink, picture, table with merged and shaded cells."""
import io
import os
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_samples import OUT, to_pdf  # noqa: E402

LOREM = (
    "Field crews logged every culvert along the northern route between March and June, noting the "
    "material, diameter, inlet condition and any sign of scour at the outlet. Where a culvert could not be "
    "reached safely the crew recorded it as uninspected rather than estimating its state, and those sites are "
    "listed separately in the appendix. The survey found that most failures begin at the outlet, where "
    "undercutting removes the bedding that supports the pipe, so the repair plan gives priority to outlet "
    "protection over full replacement wherever the barrel itself is sound."
)


def add_field(par, instr):
    r = par.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {instr} "
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2)


def hyperlink(par, url, text):
    rid = par.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                             is_external=True)
    h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid)
    r = OxmlElement("w:r"); rpr = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), "0563C1"); rpr.append(c)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
    r.append(rpr); t = OxmlElement("w:t"); t.text = text; r.append(t); h.append(r)
    par._p.append(h)


def build(path):
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Cambria"
    st.font.size = Pt(11)
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.line_spacing = 1.15
    sec = d.sections[0]
    sec.left_margin = sec.right_margin = Inches(1)
    hp = sec.header.paragraphs[0]
    hp.text = "Northern Route Culvert Survey"
    hp.runs[0].font.size = Pt(9)
    hp.runs[0].font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = fp.add_run("Page ")
    r.font.size = Pt(9)
    add_field(fp, "PAGE")

    t = d.add_paragraph()
    rr = t.add_run("Culvert Condition Survey")
    rr.bold = True; rr.font.size = Pt(22); rr.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    d.add_paragraph("District 4 maintenance program, 2026 field season").runs[0].italic = True

    def heading(text):
        p = d.add_paragraph()
        r = p.add_run(text); r.bold = True; r.font.size = Pt(14); r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.keep_with_next = True

    heading("Background")
    for i in range(2):
        p = d.add_paragraph(LOREM); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p = d.add_paragraph("The full inspection protocol is published at ")
    hyperlink(p, "https://example.org/culvert-protocol", "example.org/culvert-protocol")
    p.add_run(" and was unchanged from last year.")

    heading("Method")
    for item in ["Locate each structure from the asset register and confirm its coordinates.",
                 "Photograph inlet and outlet from a fixed position so seasons can be compared.",
                 "Grade condition from 1 (as new) to 5 (failed) using the district rubric.",
                 "Flag any site graded 4 or worse for an engineer's visit within thirty days."]:
        d.add_paragraph(item, style="List Number")

    img = Image.new("RGB", (900, 360), (245, 248, 252))
    dr = ImageDraw.Draw(img)
    vals = [12, 31, 44, 19, 7]
    for i, v in enumerate(vals):
        x = 90 + i * 160
        dr.rectangle([x, 330 - v * 6, x + 90, 330], fill=(46, 117, 182))
        dr.text((x + 35, 335 - v * 6 - 18), str(v), fill=(20, 20, 20))
    dr.line([60, 330, 860, 330], fill=(80, 80, 80), width=2)
    buf = io.BytesIO(); img.save(buf, "PNG"); buf.seek(0)
    pp = d.add_paragraph(); pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.add_run().add_picture(buf, width=Inches(4.5))
    cap = d.add_paragraph("Figure 1. Structures by condition grade (1 to 5).")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)

    heading("Results by segment")
    rows = [("Segment", "Structures", "Grade 4-5", "Share"),
            ("North A", "42", "6", "14%"), ("North B", "38", "9", "24%"),
            ("North C", "33", "3", "9%"), ("All segments", "113", "18", "16%")]
    tb = d.add_table(rows=len(rows) + 1, cols=4)
    tb.style = "Table Grid"
    top = tb.cell(0, 0).merge(tb.cell(0, 3))
    top.text = "Northern route summary"
    top.paragraphs[0].runs[0].bold = True
    top.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for c in range(4):
        tc = tb.cell(1, c)._tc.get_or_add_tcPr()
        tc.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="DEEAF6"/>'))
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cell = tb.cell(i + 1, j)
            cell.text = v
            if i == 0:
                cell.paragraphs[0].runs[0].bold = True
            if j > 0:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    d.add_paragraph()
    heading("Discussion")
    for i in range(5):
        p = d.add_paragraph(LOREM); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    d.save(path)


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    src = os.path.join(OUT, "long_src.docx")
    build(src)
    to_pdf(src, os.path.join(OUT, "long.pdf"))
    print("wrote", os.path.join(OUT, "long.pdf"))
