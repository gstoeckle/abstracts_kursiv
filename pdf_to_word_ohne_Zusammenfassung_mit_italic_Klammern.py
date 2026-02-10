from docx.shared import RGBColor
import fitz  # PyMuPDF
from docx import Document
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
pdf_file = os.path.join(BASE_DIR, "084B_479507_Bhatti.pdf")
output_file = os.path.join(BASE_DIR, "Bhatti_extracted_italic.docx")
stop_word = "Zusammenfassung"

def is_italic(fontname):
    fontname = fontname.lower()
    return "italic" in fontname or "oblique" in fontname

doc = fitz.open(pdf_file)
word_doc = Document()
word_doc.add_heading(os.path.basename(pdf_file), level=1)

stop_found = False
for page_num, page in enumerate(doc, start=1):
    blocks = page.get_text("dict")["blocks"]
    for block in blocks:
        if block["type"] != 0:
            continue
        paragraph = word_doc.add_paragraph()
        for line in block["lines"]:
            for span in line["spans"]:
                text = span["text"]
                if stop_word in text:
                    text = text.split(stop_word)[0]
                    stop_found = True
                if is_italic(span["font"]):
                    # Rotes <i> und </i> + kursiv
                    run = paragraph.add_run("<i>" + text + "</i>")
                    run.italic = True
                    run.font.color.rgb = RGBColor(255, 0, 0)
                else:
                    paragraph.add_run(text)
        if stop_found:
            break
    if stop_found:
        break

doc.close()
word_doc.save(output_file)
print(f"✅ Fertig. Word-Datei mit rot markierten <i>…</i> gespeichert: {output_file}")
