#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re

def extract_full_pdf_text(pdf_path):
    """Extract complete text from PDF file"""
    reader = PdfReader(pdf_path)
    text = ""
    for page in reader.pages:
        text += page.extract_text() + "\n"
    return text

def find_section_content(text, section_title_pattern, next_section_pattern=None):
    """Find content between section markers"""
    # Create regex pattern
    if next_section_pattern:
        pattern = rf'{section_title_pattern}(.*?){next_section_pattern}'
    else:
        pattern = rf'{section_title_pattern}(.*?)(?=\n\s*\d+\.\s+[A-ZÁÉÍÓÚÑ]|$)'
    
    match = re.search(pattern, text, re.DOTALL | re.IGNORECASE)
    if match:
        return match.group(1).strip()
    return None

def clean_text(text):
    """Clean extracted text"""
    # Remove excessive whitespace
    text = re.sub(r'\n\s*\n\s*\n+', '\n\n', text)
    # Remove page numbers and headers that might be repeated
    text = re.sub(r'\n\d+\n', '\n', text)
    return text.strip()

def create_word_doc(title, content, filename):
    """Create formatted Word document"""
    doc = Document()
    
    # Add title
    title_para = doc.add_heading(title, level=1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Split content into paragraphs
    paragraphs = content.split('\n')
    current_para = ""
    
    for line in paragraphs:
        line = line.strip()
        if not line:
            if current_para:
                doc.add_paragraph(current_para)
                current_para = ""
        else:
            # Check if it's a heading (starts with number or is all caps)
            if re.match(r'^\d+\.?\d*\.?\d*\s+', line) or (len(line) > 5 and line.isupper()):
                if current_para:
                    doc.add_paragraph(current_para)
                    current_para = ""
                doc.add_heading(line, level=2)
            else:
                if current_para:
                    current_para += " " + line
                else:
                    current_para = line
    
    if current_para:
        doc.add_paragraph(current_para)
    
    doc.save(filename)
    print(f"✓ Created: {filename}")

def main():
    pdf_path = "/vercel/sandbox/uploads/DiseñoCurricular2022-1-51.pdf"
    
    print("Extracting complete PDF text...")
    full_text = extract_full_pdf_text(pdf_path)
    
    # Save full text for debugging
    with open('/vercel/sandbox/full_pdf_text.txt', 'w', encoding='utf-8') as f:
        f.write(full_text)
    print("Full text saved to full_pdf_text.txt")
    
    # Search for section markers
    print("\nSearching for sections...")
    
    # Look for "1. " followed by a title (Fundamentación or similar)
    section1_match = re.search(r'(?:^|\n)\s*1\.\s+([^\n]+)', full_text, re.MULTILINE)
    if section1_match:
        print(f"Found Section 1: {section1_match.group(1)}")
    
    # Look for "1.1 " 
    section11_match = re.search(r'(?:^|\n)\s*1\.1\.?\s+([^\n]+)', full_text, re.MULTILINE)
    if section11_match:
        print(f"Found Section 1.1: {section11_match.group(1)}")
    
    # Look for "1.2 "
    section12_match = re.search(r'(?:^|\n)\s*1\.2\.?\s+([^\n]+)', full_text, re.MULTILINE)
    if section12_match:
        print(f"Found Section 1.2: {section12_match.group(1)}")
    
    # Extract Section 1 (from "1." to "1.1" or "2.")
    print("\n--- Extracting Section 1 ---")
    content1 = find_section_content(
        full_text,
        r'(?:^|\n)\s*1\.\s+([^\n]+)',
        r'(?:\n\s*1\.1\s+|\n\s*2\.\s+)'
    )
    if content1:
        title1 = section1_match.group(1) if section1_match else "Fundamentación"
        content1 = clean_text(content1)
        create_word_doc(f"1. {title1}", content1, "/vercel/sandbox/Punto_1_Fundamentacion.docx")
    else:
        print("Could not extract Section 1 content")
    
    # Extract Section 1.1 (from "1.1" to "1.2" or "2.")
    print("\n--- Extracting Section 1.1 ---")
    content11 = find_section_content(
        full_text,
        r'(?:^|\n)\s*1\.1\.?\s+([^\n]+)',
        r'(?:\n\s*1\.2\s+|\n\s*2\.\s+)'
    )
    if content11:
        title11 = section11_match.group(1) if section11_match else "Marco Normativo"
        content11 = clean_text(content11)
        create_word_doc(f"1.1 {title11}", content11, "/vercel/sandbox/Punto_1.1_Marco_Normativo.docx")
    else:
        print("Could not extract Section 1.1 content")
    
    # Extract Section 1.2 (from "1.2" to "2." or next major section)
    print("\n--- Extracting Section 1.2 ---")
    content12 = find_section_content(
        full_text,
        r'(?:^|\n)\s*1\.2\.?\s+([^\n]+)',
        r'(?:\n\s*1\.3\s+|\n\s*2\.\s+)'
    )
    if content12:
        title12 = section12_match.group(1) if section12_match else "Perfil Profesional"
        content12 = clean_text(content12)
        create_word_doc(f"1.2 {title12}", content12, "/vercel/sandbox/Punto_1.2_Perfil_Profesional.docx")
    else:
        print("Could not extract Section 1.2 content")
    
    print("\n✅ Process completed!")

if __name__ == "__main__":
    main()
