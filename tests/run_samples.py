r"""Regression check: convert every sample PDF and print a fidelity table.

    .venv\Scripts\python tests\run_samples.py            # convert existing samples
    .venv\Scripts\python tests\run_samples.py --rebuild  # regenerate the sample PDFs first (needs Word)
"""
import glob
import os
import subprocess
import sys
import warnings

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from pdfer.pipeline import convert  # noqa: E402

if "--rebuild" in sys.argv:
    for script in ("make_samples.py", "make_invoice.py", "make_long.py", "make_columns.py"):
        subprocess.run([sys.executable, os.path.join(HERE, script)], check=True)

out_dir = os.path.join(ROOT, "examples")
os.makedirs(out_dir, exist_ok=True)
rows = []
for pdf in sorted(glob.glob(os.path.join(HERE, "samples", "*.pdf"))):
    name = os.path.splitext(os.path.basename(pdf))[0]
    s = convert(pdf, os.path.join(out_dir, name + ".docx"), report_dir=os.path.join(out_dir, name + "_check"),
                log=lambda m: None)
    rows.append((name, s["score"], s["placement_pct"], s["pixel_pct"], s["text_match_pct"],
                 f"{s['pages_word']}/{s['pages_source']}", s["passes"], s["seconds"]))
print(f"{'sample':12} {'score':>6} {'placed%':>8} {'pixel%':>7} {'text%':>6} {'pages':>6} {'passes':>6} {'sec':>5}")
for r in rows:
    print(f"{r[0]:12} {r[1]:6.1f} {r[2]:8.1f} {r[3]:7.1f} {r[4]:6.1f} {r[5]:>6} {r[6]:6} {r[7]:5.0f}")
