import pdfplumber
from docx import Document

def extract_text_from_pdf(pdf_path):
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text += page.extract_text() + "\n"
    return text


def write_text_to_file(text):
    with open("output.txt", "w", encoding="utf-8") as f:
        f.write(text)

def save_text_to_word(text, output_path="output.docx"):
    doc = Document()
    for line in text.split("\n"):
        doc.add_paragraph(line)
    doc.save(output_path)

def pdf_to_word(pdf_path, output_path="output.docx"):
    extracted_text = extract_text_from_pdf(pdf_path)
    save_text_to_word(extracted_text, output_path)