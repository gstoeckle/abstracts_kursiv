import pdfplumber
from docx import Document
from docx.shared import RGBColor

pdf_path = r"nhm_pdf_test\125B_045081_van_den_Elzen.pdf"
docx_path = r"nhm_pdf_test\125B_045081_van_den_Elzen_clean_final.docx"

doc = Document()

with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
        chars = page.chars
        paragraph = doc.add_paragraph()
        last_y = None

        buffer_text = ""
        buffer_italic = False  # ist der aktuelle Puffer kursiv?

        for c in chars:
            font = c.get("fontname", "")
            text = c.get("text", "")
            top = c.get("top", 0)

            # Neue Zeile / Absatz erkennen
            if last_y is not None and abs(top - last_y) > 5:
                if buffer_text:
                    run = paragraph.add_run(buffer_text)
                    if buffer_italic:
                        run.font.color.rgb = RGBColor(255, 0, 0)
                        run.text = f"<i>{run.text}</i>"
                    buffer_text = ""
                    buffer_italic = False
                paragraph = doc.add_paragraph()
            last_y = top

            # Prüfen, ob Zeichen kursiv ist
            is_italic = "Italic" in font or "Oblique" in font

            # Wenn Kursivstatus wechselt, Puffer flushen
            if buffer_italic != is_italic and buffer_text:
                run = paragraph.add_run(buffer_text)
                if buffer_italic:
                    run.font.color.rgb = RGBColor(255, 0, 0)
                    run.text = f"<i>{run.text}</i>"
                buffer_text = ""
            buffer_text += text
            buffer_italic = is_italic

        # Letzten Puffer flushen
        if buffer_text:
            run = paragraph.add_run(buffer_text)
            if buffer_italic:
                run.font.color.rgb = RGBColor(255, 0, 0)
                run.text = f"<i>{run.text}</i>"

doc.save(docx_path)
print(f"FERTIG: Word-Datei erstellt: {docx_path}")
