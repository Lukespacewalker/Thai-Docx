from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import re

def set_thai_run(run, font_name="TH Sarabun New"):
    """
    Applies Thai font and language properties to a python-docx Run object.
    This ensures Word handles Thai text correctly for spell-check and word wrapping.
    """
    # 1. Set the standard font name
    run.font.name = font_name
    
    # Access the run properties (rPr)
    rPr = run._element.get_or_add_rPr()
    
    # 2. Set Complex Script Font (w:cs)
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:cs'), font_name)
    
    # 3. Set Language to Thai (th-TH)
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'th-TH')   # Primary language
    lang.set(qn('w:bidi'), 'th-TH')  # Complex script language
    rPr.append(lang)

def add_mixed_text(paragraph, text, font_name="TH Sarabun New"):
    """
    Splits a string containing both Thai and non-Thai (e.g. English) text,
    adding them as separate runs to the paragraph.
    This ensures Microsoft Word spell-checks both languages correctly using their respective dictionaries.
    """
    # Split the text by Thai character blocks
    # This regex matches one or more Thai characters and keeps them as separate items in the list
    chunks = re.split(r'([\u0E00-\u0E7F]+)', text)
    
    for chunk in chunks:
        if not chunk:
            continue
            
        run = paragraph.add_run(chunk)
        run.font.name = font_name
        
        # If the chunk contains any Thai characters, apply the Thai language properties
        if re.search(r'[\u0E00-\u0E7F]', chunk):
            set_thai_run(run, font_name)
        # Otherwise, it stays as the default language (e.g., en-US) for standard text

if __name__ == "__main__":
    # Example usage:
    doc = Document()
    
    # Add a normal paragraph without complex script settings (will likely show spelling errors in Word)
    p1 = doc.add_paragraph("ตัวอย่างข้อความภาษาไทยที่ไม่ได้ตั้งค่า Complex Script (อาจขึ้นเส้นใต้สีแดง และตัดคำผิดพลาด)")
    p1.runs[0].font.name = "TH Sarabun New"
    
    # Add a paragraph WITH complex script settings
    run2 = doc.add_paragraph().add_run("ตัวอย่างข้อความภาษาไทยที่ตั้งค่า Complex Script ถูกต้องแล้ว (Word จะตรวจสอบการสะกดและตัดคำได้อย่างถูกต้อง)")
    set_thai_run(run2, font_name="TH Sarabun New")
    
    # Add a paragraph with MIXED text
    p3 = doc.add_paragraph()
    add_mixed_text(p3, "นี่คือข้อความภาษาไทย mixed with English text เพื่อทดสอบ Spell Check ทั้งสองภาษา")
    
    output_filename = "demo_thai_complex_script.docx"
    doc.save(output_filename)
    print(f"Created '{output_filename}' successfully. Please open it in Microsoft Word to see the difference.")
