"""Render a .docx to PDF with Microsoft Word itself, so verification sees exactly what Word shows."""
from __future__ import annotations

import os


class WordRenderer:
    def __init__(self):
        self.word = None

    def __enter__(self):
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0
        return self

    def to_pdf(self, docx_path: str, pdf_path: str) -> str:
        docx_path, pdf_path = os.path.abspath(docx_path), os.path.abspath(pdf_path)
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
        doc = self.word.Documents.Open(docx_path, ConfirmConversions=False, ReadOnly=True,
                                       AddToRecentFiles=False, Visible=False)
        try:
            doc.ExportAsFixedFormat(pdf_path, 17)
        finally:
            doc.Close(0)
        return pdf_path

    def __exit__(self, *exc):
        try:
            if self.word is not None:
                self.word.Quit()
        finally:
            import pythoncom
            pythoncom.CoUninitialize()


def word_available() -> bool:
    try:
        import win32com.client

        w = win32com.client.DispatchEx("Word.Application")
        w.Quit()
        return True
    except Exception:
        return False
