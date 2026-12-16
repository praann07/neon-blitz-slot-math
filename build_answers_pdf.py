"""Build submission/Answers.pdf from the recalculated Answers tab of submission/neon_blitz.xlsx.

Reading the cached formula results guarantees the PDF text matches the workbook exactly.
Run build_neon_blitz.py first (it recalculates the workbook with LibreOffice).
"""
import os
import sys
from xml.sax.saxutils import escape

import openpyxl
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(HERE, "submission", "neon_blitz.xlsx")
PDF = os.path.join(HERE, "submission", "Answers.pdf")


def main():
    ws = openpyxl.load_workbook(XLSX, data_only=True)["Answers"]
    items = []
    for r in range(3, 6):
        q, a = ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value
        if not a or str(a).startswith("#") or "Err:" in str(a):
            sys.exit(f"Answers!B{r} has no valid cached value: {a!r}")
        items.append((q, a))

    styles = getSampleStyleSheet()
    title = ParagraphStyle("T", parent=styles["Heading1"], fontSize=18, spaceAfter=24, alignment=1)
    qs = ParagraphStyle("Q", parent=styles["Heading2"], fontSize=12, spaceBefore=16, spaceAfter=6)
    ans = ParagraphStyle("A", parent=styles["Normal"], fontSize=11, leading=15, spaceAfter=12)

    story = [Paragraph("Neon Blitz Slot Math - Answers", title)]
    for q, a in items:
        story.append(Paragraph(escape(q), qs))
        story.append(Paragraph(escape(a), ans))
        story.append(Spacer(1, 8))
    SimpleDocTemplate(PDF, pagesize=letter, leftMargin=72, rightMargin=72, topMargin=72, bottomMargin=72,
                      title="Neon Blitz Slot Math - Answers").build(story)
    print("wrote", PDF)


if __name__ == "__main__":
    main()
