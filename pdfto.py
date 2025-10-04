import os
from pdf2image import convert_from_path
import pytesseract
from docx import Document
from docx.shared import Inches

# ---- CONFIG ----
PDF_PATH = "Papa_bruce.pdf"   # put your input file here
DOCX_PATH = "Complex_Analysis_Converted.docx"
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"  

if os.name == "nt":
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH

# Convert PDF to images
print("Converting PDF pages to images...")
POPPLER_PATH = r"C:\Users\nzabe\OneDrive\Desktop\Gisele\App\izere\poppler-25.07.0\Library\bin"

pages = convert_from_path(PDF_PATH, dpi=200, poppler_path=POPPLER_PATH)
# pages = convert_from_path(PDF_PATH, dpi=200)

# Create Word doc
doc = Document()

for i, page in enumerate(pages, start=1):
    print(f"Processing page {i}/{len(pages)}...")
    
    # OCR: Extract text
    text = pytesseract.image_to_string(page, config="--oem 1 --psm 6")
    
    if text.strip():
        # Add recognized text
        doc.add_paragraph(text)
    else:
        # If no text, save page as image and insert
        img_path = f"page_{i}.png"
        page.save(img_path, "PNG")
        doc.add_picture(img_path, width=Inches(5))
        os.remove(img_path)

# Save DOCX
doc.save(DOCX_PATH)
print(f"✅ Conversion complete! Saved as {DOCX_PATH}")
