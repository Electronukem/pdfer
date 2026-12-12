"""Command line: python -m pdfer input.pdf [more.pdf ...] [-o output.docx] [--report DIR]"""
from __future__ import annotations

import argparse
import glob
import os
import sys
import warnings

warnings.filterwarnings("ignore")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="pdfer", description="Convert PDF to an editable Word document that matches "
                                 "the PDF's layout, verified by rendering it in Word and comparing.")
    ap.add_argument("inputs", nargs="+", help="PDF files or folders")
    ap.add_argument("-o", "--output", help="output .docx (single input) or folder")
    ap.add_argument("--report", action="store_true", help="write a visual comparison report next to the output")
    ap.add_argument("--no-verify", action="store_true", help="skip the Word rendering check (faster, less exact)")
    ap.add_argument("--passes", type=int, default=6, help="maximum correction passes per layout (default 6)")
    ap.add_argument("--password", help="password for an encrypted PDF")
    ap.add_argument("--engine", choices=["auto", "pdf2docx", "rebuild"], default="auto",
                    help="auto (default): pdf2docx, with PDFER's rebuild engine tried as well when the "
                         "check scores below 95; the better-scoring file is kept")
    a = ap.parse_args(argv)

    import pymupdf
    pymupdf.TOOLS.mupdf_display_errors(False)
    from .extract import PdfError
    from .pipeline import convert

    files = []
    for x in a.inputs:
        if os.path.isdir(x):
            files += sorted(glob.glob(os.path.join(x, "*.pdf")))
        else:
            files += glob.glob(x) or [x]
    if not files:
        ap.error("no PDF files found")
    if a.output and len(files) > 1 and not os.path.isdir(a.output):
        os.makedirs(a.output, exist_ok=True)
    status = 0
    for f in files:
        base = os.path.splitext(os.path.basename(f))[0]
        if a.output and (len(files) > 1 or os.path.isdir(a.output)):
            out = os.path.join(a.output, base + ".docx")
        elif a.output:
            out = a.output
        else:
            out = os.path.splitext(f)[0] + ".docx"
        report = os.path.splitext(out)[0] + "_check" if a.report else None
        try:
            s = convert(f, out, report_dir=report, max_iter=a.passes, verify=not a.no_verify, password=a.password,
                        engine=a.engine)
            if report:
                print(f"  report: {os.path.join(report, 'report.html')}")
        except PdfError as e:
            status = 1
            print(f"FAILED {f}: {e}", file=sys.stderr)
        except Exception as e:  # keep going through a batch
            status = 1
            print(f"FAILED {f}: {e}", file=sys.stderr)
            if len(files) == 1:
                raise
    return status


if __name__ == "__main__":
    sys.exit(main())
