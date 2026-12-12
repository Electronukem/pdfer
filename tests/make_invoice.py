"""A second sample drawn directly with PyMuPDF: two-column header, shaded table, mixed fonts."""
import os

import fitz

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "samples", "invoice.pdf")

doc = fitz.open()
page = doc.new_page(width=612, height=792)

page.insert_text((54, 72), "Harbor Supply Co.", fontname="hebo", fontsize=18)
page.insert_text((54, 90), "214 Wharf Street, Portland, ME 04101", fontname="helv", fontsize=9)
page.insert_text((400, 72), "INVOICE", fontname="hebo", fontsize=18, color=(0.12, 0.23, 0.37))
page.insert_text((400, 90), "No. 2026-0418", fontname="helv", fontsize=10)
page.insert_text((400, 104), "Date: 11 December 2026", fontname="helv", fontsize=10)

page.draw_line((54, 120), (558, 120), color=(0.6, 0.6, 0.6), width=0.75)

page.insert_text((54, 145), "Bill to", fontname="hebo", fontsize=10)
for i, line in enumerate(["Northfield Bakery", "88 Mill Road", "Brunswick, ME 04011"]):
    page.insert_text((54, 160 + i * 13), line, fontname="helv", fontsize=10)

# table
x = [54, 300, 380, 470, 558]
y0 = 220
rows = [
    ("Description", "Qty", "Unit price", "Amount"),
    ("Stainless mixing bowls, 20 qt", "4", "$86.00", "$344.00"),
    ("Proofing baskets, oval", "12", "$14.50", "$174.00"),
    ("Bench scraper set", "6", "$9.25", "$55.50"),
    ("Delivery", "1", "$40.00", "$40.00"),
]
rh = 22
page.draw_rect(fitz.Rect(x[0], y0, x[-1], y0 + rh), color=None, fill=(0.88, 0.91, 0.95))
for r, row in enumerate(rows):
    yy = y0 + r * rh
    page.draw_line((x[0], yy + rh), (x[-1], yy + rh), color=(0.75, 0.75, 0.75), width=0.5)
    for c, val in enumerate(row):
        font = "hebo" if r == 0 else "helv"
        if c == 0:
            page.insert_text((x[c] + 4, yy + 15), val, fontname=font, fontsize=10)
        else:
            w = fitz.get_text_length(val, fontname=font, fontsize=10)
            page.insert_text((x[c + 1] - 4 - w, yy + 15), val, fontname=font, fontsize=10)

ty = y0 + len(rows) * rh + 24
for i, (k, v) in enumerate([("Subtotal", "$613.50"), ("Tax (5.5%)", "$33.74"), ("Total due", "$647.24")]):
    font = "hebo" if k == "Total due" else "helv"
    page.insert_text((380, ty + i * 16), k, fontname=font, fontsize=10)
    w = fitz.get_text_length(v, fontname=font, fontsize=10)
    page.insert_text((554 - w, ty + i * 16), v, fontname=font, fontsize=10)

note = (
    "Payment is due within 30 days. Please make checks payable to Harbor Supply Co. or pay by bank "
    "transfer using the invoice number as the reference. Thank you for your business."
)
page.insert_textbox(fitz.Rect(54, ty + 70, 558, ty + 130), note, fontname="tiro", fontsize=10)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
doc.save(OUT)
print("wrote", OUT)
