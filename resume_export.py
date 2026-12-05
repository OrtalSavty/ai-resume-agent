"""Fit resumes using Word's actual pagination, then export the same layout to PDF."""

import shutil
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml.ns import qn


def _scaled_copy(source, destination, scale):
    document = Document(source)
    # Include style defaults, hyperlinks, and complex-script sizes used by Hebrew.
    for root in (document.element, document.styles.element):
        for size in root.xpath('.//w:sz | .//w:szCs'):
            original = int(size.get(qn('w:val')))
            size.set(qn('w:val'), str(max(1, round(original * scale))))
    document.save(destination)


def export_one_page(docx_path, pdf_path):
    """Shrink fonts only when needed. Publish files only after fitting succeeds.

    Word supports half-point font sizes. Try body sizes from 10 down to 0.5
    points, retaining the relative sizes of headings and body text. The bounded
    loop raises if even the smallest size cannot fit; it never truncates content.
    """
    import pythoncom
    import win32com.client

    docx_path = Path(docx_path).resolve()
    pdf_path = Path(pdf_path).resolve()
    pythoncom.CoInitialize()
    word = None
    try:
        # A dedicated instance avoids closing the user's open Word documents.
        word = win32com.client.DispatchEx('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        with TemporaryDirectory() as directory:
            candidate = Path(directory) / 'resume.docx'
            candidate_pdf = Path(directory) / 'resume.pdf'
            for half_points in range(20, 0, -1):
                scale = half_points / 20
                _scaled_copy(docx_path, candidate, scale)
                document = word.Documents.Open(str(candidate), ReadOnly=True,
                                               AddToRecentFiles=False)
                try:
                    document.Repaginate()
                    if document.ComputeStatistics(2) != 1:  # wdStatisticPages
                        continue
                    document.ExportAsFixedFormat(str(candidate_pdf), 17)  # PDF
                finally:
                    document.Close(False)
                # Both outputs use the exact layout measured above.
                shutil.copyfile(candidate, docx_path)
                shutil.copyfile(candidate_pdf, pdf_path)
                return 10 * scale
        raise RuntimeError('לא ניתן להתאים את המסמך לעמוד אחד גם בגודל הכתב המזערי; התוכן לא קוצר.')
    finally:
        try:
            if word is not None:
                word.Quit()
        finally:
            pythoncom.CoUninitialize()
