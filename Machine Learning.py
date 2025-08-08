from PIL import Image
import pytesseract
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT


image_path = "136b0ca3-9bb7-42f6-851c-5f1fefe0e550.png"  
image = Image.open(image_path)

text = pytesseract.image_to_string(image)

lines = [line.strip() for line in text.split('\n') if line.strip()]
headings = [line for line in lines if len(line.split()) <= 5]  
doc = Document()

if headings:
    heading1 = doc.add_paragraph()
    run1 = heading1.add_run(headings[0])
    run1.bold = True
    run1.font.size = Pt(14)
    heading1.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

    if len(headings) > 1:
        heading2 = doc.add_paragraph()
        run2 = heading2.add_run(headings[1])
        run2.bold = True
        run2.font.size = Pt(12)

doc.save("Filtered_Machine_Learning_Headings.docx")
