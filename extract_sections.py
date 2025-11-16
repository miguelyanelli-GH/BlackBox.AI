#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re

def extract_pdf_text(pdf_path):
    """Extract text from PDF file"""
    reader = PdfReader(pdf_path)
    text = ""
    for page in reader.pages:
        text += page.extract_text() + "\n"
    return text

def find_section(text, section_number):
    """Find a specific section in the text"""
    # Pattern to match section headers like "1.", "1.1", "1.2"
    if section_number == "1":
        # Find section 1 (but not 1.1, 1.2, etc.)
        pattern = r'(?:^|\n)\s*1\.\s+([^\n]+?)(?:\n|$)(.*?)(?=\n\s*1\.\d+|\n\s*2\.|$)'
    else:
        # Find subsections like 1.1, 1.2
        pattern = rf'(?:^|\n)\s*{re.escape(section_number)}\s+([^\n]+?)(?:\n|$)(.*?)(?=\n\s*\d+\.\d*\s+[A-Z]|\n\s*{re.escape(section_number[0])}\.\d+\s+|\n\s*2\.|$)'
    
    match = re.search(pattern, text, re.DOTALL | re.MULTILINE)
    if match:
        title = match.group(1).strip()
        content = match.group(2).strip()
        return title, content
    return None, None

def create_word_document(title, content, filename):
    """Create a Word document with the given title and content"""
    doc = Document()
    
    # Add title
    title_para = doc.add_heading(title, level=1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add content
    paragraphs = content.split('\n\n')
    for para_text in paragraphs:
        if para_text.strip():
            # Check if it's a subsection header
            if re.match(r'^\d+\.\d+\.?\d*\s+[A-Z]', para_text):
                doc.add_heading(para_text.strip(), level=2)
            else:
                para = doc.add_paragraph(para_text.strip())
                para.style.font.size = Pt(11)
    
    doc.save(filename)
    print(f"Created: {filename}")

def main():
    pdf_path = "/vercel/sandbox/uploads/DiseñoCurricular2022-1-51.pdf"
    
    # Extract text from PDF
    print("Extracting text from PDF...")
    text = extract_pdf_text(pdf_path)
    
    # Extract and save section 1
    print("\nExtracting Section 1...")
    title1, content1 = find_section(text, "1")
    if title1 and content1:
        create_word_document(f"1. {title1}", content1, "/vercel/sandbox/Punto_1_Fundamentacion.docx")
    else:
        print("Section 1 not found")
    
    # Extract and save section 1.1
    print("\nExtracting Section 1.1...")
    title11, content11 = find_section(text, "1.1")
    if title11 and content11:
        create_word_document(f"1.1 {title11}", content11, "/vercel/sandbox/Punto_1.1_Marco_Normativo.docx")
    else:
        print("Section 1.1 not found")
    
    # Extract and save section 1.2
    print("\nExtracting Section 1.2...")
    title12, content12 = find_section(text, "1.2")
    if title12 and content12:
        create_word_document(f"1.2 {title12}", content12, "/vercel/sandbox/Punto_1.2_Perfil_Profesional.docx")
    else:
        print("Section 1.2 not found")
    
    print("\n✓ All documents created successfully!")

if __name__ == "__main__":
    main()
