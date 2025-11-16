#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from PyPDF2 import PdfReader
import re

def analyze_pdf_structure(pdf_path):
    """Analyze the structure of the PDF to find section patterns"""
    reader = PdfReader(pdf_path)
    text = ""
    for i, page in enumerate(reader.pages[:10]):  # First 10 pages
        page_text = page.extract_text()
        text += f"\n--- PAGE {i+1} ---\n{page_text}"
    
    # Find all section-like patterns
    patterns = re.findall(r'(?:^|\n)\s*(\d+\.?\d*\.?\d*)\s+([A-ZÁÉÍÓÚÑ][^\n]{10,80})', text, re.MULTILINE)
    
    print("Found section patterns:")
    for num, title in patterns[:20]:  # Show first 20
        print(f"  {num} - {title[:60]}")
    
    # Save full text for inspection
    with open('/vercel/sandbox/pdf_text_sample.txt', 'w', encoding='utf-8') as f:
        f.write(text)
    print("\nFull text sample saved to pdf_text_sample.txt")

if __name__ == "__main__":
    analyze_pdf_structure("/vercel/sandbox/uploads/DiseñoCurricular2022-1-51.pdf")
