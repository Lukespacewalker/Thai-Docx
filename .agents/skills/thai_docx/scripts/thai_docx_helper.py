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
    chunks = re.split(r'([\u0E00-\u0E7F]+)', text)
    
    for chunk in chunks:
        if not chunk:
            continue
            
        run = paragraph.add_run(chunk)
        run.font.name = font_name
        
        # If the chunk contains any Thai characters, apply the Thai language properties
        if re.search(r'[\u0E00-\u0E7F]', chunk):
            set_thai_run(run, font_name)
