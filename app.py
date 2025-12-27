import pdfplumber
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

PDF_PATH = "input/django_assignment.pdf"
OUTPUT_DOCX = "output/output.docx"

def create_doc_from_pdf(pdf_path, output_path):
    document = Document()

    # Page margins (match legal form style)
    section = document.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            lines = text.split("\n")

            for line in lines:
                p = document.add_paragraph()
                run = p.add_run(line.strip())

                # Font styling
                run.font.name = "Times New Roman"
                run.font.size = Pt(12)

                # Alignment logic
                if line.strip().isupper():
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run.bold = True
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                # Line spacing
                p.paragraph_format.space_after = Pt(6)

    # ✅ CREATE OUTPUT FOLDER IF NOT EXISTS
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    document.save(output_path)
    print("✅ Word document created successfully!")

if __name__ == "__main__":
    create_doc_from_pdf(PDF_PATH, OUTPUT_DOCX)
