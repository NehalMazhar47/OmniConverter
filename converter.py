import os
import subprocess
import tempfile
import csv
import zipfile
import xml.etree.ElementTree as ET
from PIL import Image
import pandas as pd
import fitz  # PyMuPDF
import docx
from pdf2docx import Converter

# Core text-to-pdf rendering function using fitz
def txt_to_pdf(txt_path, pdf_path):
    doc = fitz.open()
    page = doc.new_page()
    margin = 50
    y = 50
    line_height = 15
    height = page.rect.height
    
    with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
        text = f.read()
    
    lines = text.split("\n")
    for line in lines:
        # Wrap long lines if they exceed page margin
        chars_per_line = 85
        wrapped_lines = [line[i:i+chars_per_line] for i in range(0, len(line), chars_per_line)] if line else [""]
        for wl in wrapped_lines:
            if y > height - margin:
                page = doc.new_page()
                y = 50
            page.insert_text((margin, y), wl, fontsize=10)
            y += line_height
            
    doc.save(pdf_path)
    doc.close()

# docx to pdf with a pure-text fallback if Word/docx2pdf fails
def docx_to_pdf(docx_path, pdf_path):
    try:
        from docx2pdf import convert
        convert(docx_path, pdf_path)
    except Exception:
        # Fallback to paragraph extraction & pdf generation
        doc = docx.Document(docx_path)
        text = "\n".join([para.text for para in doc.paragraphs])
        
        fd, temp_txt = tempfile.mkstemp(suffix=".txt")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(text)
            txt_to_pdf(temp_txt, pdf_path)
        finally:
            if os.path.exists(temp_txt):
                os.remove(temp_txt)

# docx to txt
def docx_to_txt(docx_path, txt_path):
    doc = docx.Document(docx_path)
    text = "\n".join([para.text for para in doc.paragraphs])
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(text)

# docx to simple html paragraphs
def docx_to_html(docx_path, html_path):
    doc = docx.Document(docx_path)
    html = "<html><head><meta charset='utf-8'><title>Converted Document</title></head><body>"
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            if para.style.name.startswith("Heading"):
                level = para.style.name[-1]
                if level.isdigit():
                    html += f"<h{level}>{text}</h{level}>"
                else:
                    html += f"<h1>{text}</h1>"
            else:
                html += f"<p>{text}</p>"
        else:
            html += "<br>"
    html += "</body></html>"
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)

# pdf to docx
def pdf_to_docx(pdf_path, docx_path):
    cv = Converter(pdf_path)
    cv.convert(docx_path, start=0, end=None)
    cv.close()

# pdf to txt
def pdf_to_txt(pdf_path, txt_path):
    doc = fitz.open(pdf_path)
    text = ""
    for page in doc:
        text += page.get_text()
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(text)
    doc.close()

# pdf to html
def pdf_to_html(pdf_path, html_path):
    doc = fitz.open(pdf_path)
    html = "<html><head><meta charset='utf-8'><title>Converted PDF</title></head><body>"
    for page in doc:
        html += page.get_text("html")
    html += "</body></html>"
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    doc.close()

# txt to docx
def txt_to_docx(txt_path, docx_path):
    doc = docx.Document()
    with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
        text = f.read()
    for line in text.split("\n"):
        doc.add_paragraph(line)
    doc.save(docx_path)

# Excel xlsx to csv
def xlsx_to_csv(xlsx_path, csv_path):
    df = pd.read_excel(xlsx_path)
    df.to_csv(csv_path, index=False)

# CSV to Excel xlsx
def csv_to_xlsx(csv_path, xlsx_path):
    df = pd.read_csv(csv_path)
    df.to_excel(xlsx_path, index=False)

# CSV to PDF rendering
def csv_to_pdf(csv_path, pdf_path):
    doc = fitz.open()
    page = doc.new_page()
    margin = 40
    y = 50
    line_height = 18
    height = page.rect.height
    
    with open(csv_path, mode='r', encoding='utf-8', errors='ignore') as f:
        reader = csv.reader(f)
        for row in reader:
            if y > height - margin:
                page = doc.new_page()
                y = 50
            row_str = " | ".join(row)
            chars_per_line = 95
            wrapped_lines = [row_str[i:i+chars_per_line] for i in range(0, len(row_str), chars_per_line)] if row_str else [""]
            for wl in wrapped_lines:
                page.insert_text((margin, y), wl, fontsize=9)
                y += line_height
    doc.save(pdf_path)
    doc.close()

# Excel xlsx to PDF
def xlsx_to_pdf(xlsx_path, pdf_path):
    fd, temp_csv = tempfile.mkstemp(suffix=".csv")
    try:
        xlsx_to_csv(xlsx_path, temp_csv)
        csv_to_pdf(temp_csv, pdf_path)
    finally:
        if os.path.exists(temp_csv):
            os.remove(temp_csv)

# PowerPoint pptx text extraction to PDF
def pptx_to_pdf(pptx_path, pdf_path):
    text_runs = []
    with zipfile.ZipFile(pptx_path, 'r') as zip_ref:
        slide_files = sorted([f for f in zip_ref.namelist() if f.startswith('ppt/slides/slide') and f.endswith('.xml')])
        for slide_file in slide_files:
            slide_xml = zip_ref.read(slide_file)
            root = ET.fromstring(slide_xml)
            slide_text = []
            for elem in root.iter():
                if elem.tag.endswith('}t'):
                    if elem.text:
                        slide_text.append(elem.text)
            text_runs.append(" ".join(slide_text))
    
    extracted_text = "\n\n--- Slide ---\n\n".join(text_runs)
    
    fd, temp_txt = tempfile.mkstemp(suffix=".txt")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(extracted_text)
        txt_to_pdf(temp_txt, pdf_path)
    finally:
        if os.path.exists(temp_txt):
            os.remove(temp_txt)

# HTML stripping tags helper
from html.parser import HTMLParser
class MLStripper(HTMLParser):
    def __init__(self):
        super().__init__()
        self.reset()
        self.convert_charrefs = True
        self.text = []
    def handle_data(self, d):
        self.text.append(d)
    def get_data(self):
        return ''.join(self.text)

def strip_tags(html_content):
    s = MLStripper()
    s.feed(html_content)
    return s.get_data()

# HTML to PDF
def html_to_pdf(html_path, pdf_path):
    with open(html_path, "r", encoding="utf-8", errors="ignore") as f:
        html_content = f.read()
    text = strip_tags(html_content)
    
    fd, temp_txt = tempfile.mkstemp(suffix=".txt")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
        txt_to_pdf(temp_txt, pdf_path)
    finally:
        if os.path.exists(temp_txt):
            os.remove(temp_txt)

# HTML to DOCX
def html_to_docx(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8", errors="ignore") as f:
        html_content = f.read()
    text = strip_tags(html_content)
    
    fd, temp_txt = tempfile.mkstemp(suffix=".txt")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
        txt_to_docx(temp_txt, docx_path)
    finally:
        if os.path.exists(temp_txt):
            os.remove(temp_txt)

# Image conversions using Pillow
def convert_image(input_path, output_path, target_ext):
    img = Image.open(input_path)
    if target_ext.lower() in ['jpg', 'jpeg', 'bmp'] and img.mode in ('RGBA', 'LA'):
        img = img.convert('RGB')
    
    if target_ext.lower() == 'pdf':
        if img.mode in ('RGBA', 'LA'):
            img = img.convert('RGB')
        img.save(output_path, 'PDF')
    else:
        fmt = target_ext.upper()
        if fmt == 'JPG':
            fmt = 'JPEG'
        img.save(output_path, format=fmt)

# Audio and Video conversions using FFmpeg CLI
def convert_media(input_path, output_path):
    # Verify ffmpeg is installed
    try:
        subprocess.run(['ffmpeg', '-version'], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    except FileNotFoundError:
        raise RuntimeError("FFmpeg converter is not installed on this system. Please check setup.")
    
    cmd = ['ffmpeg', '-y', '-i', input_path, output_path]
    res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    if res.returncode != 0:
        raise RuntimeError(f"FFmpeg error: {res.stderr.decode('utf-8', errors='ignore')}")

# Dispatch conversion request to correct handler
def convert_file(input_path, output_path, from_ext, to_ext):
    from_ext = from_ext.lower()
    to_ext = to_ext.lower()
    
    # Image to image / PDF
    if from_ext in ['png', 'jpg', 'jpeg', 'webp', 'bmp']:
        convert_image(input_path, output_path, to_ext)
        return
        
    # Audio/Video
    media_exts = ['mp4', 'mov', 'avi', 'mp3', 'wav', 'aac', 'flac']
    if from_ext in media_exts and to_ext in media_exts:
        convert_media(input_path, output_path)
        return
        
    # Documents
    if from_ext == 'pdf':
        if to_ext == 'docx':
            pdf_to_docx(input_path, output_path)
        elif to_ext == 'txt':
            pdf_to_txt(input_path, output_path)
        elif to_ext == 'html':
            pdf_to_html(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: PDF to {to_ext}")
            
    elif from_ext == 'docx':
        if to_ext == 'pdf':
            docx_to_pdf(input_path, output_path)
        elif to_ext == 'txt':
            docx_to_txt(input_path, output_path)
        elif to_ext == 'html':
            docx_to_html(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: DOCX to {to_ext}")
            
    elif from_ext == 'txt':
        if to_ext == 'pdf':
            txt_to_pdf(input_path, output_path)
        elif to_ext == 'docx':
            txt_to_docx(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: TXT to {to_ext}")
            
    elif from_ext == 'xlsx':
        if to_ext == 'csv':
            xlsx_to_csv(input_path, output_path)
        elif to_ext == 'pdf':
            xlsx_to_pdf(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: XLSX to {to_ext}")
            
    elif from_ext == 'csv':
        if to_ext == 'xlsx':
            csv_to_xlsx(input_path, output_path)
        elif to_ext == 'pdf':
            csv_to_pdf(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: CSV to {to_ext}")
            
    elif from_ext == 'pptx':
        if to_ext == 'pdf':
            pptx_to_pdf(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: PPTX to {to_ext}")
            
    elif from_ext == 'html':
        if to_ext == 'pdf':
            html_to_pdf(input_path, output_path)
        elif to_ext == 'docx':
            html_to_docx(input_path, output_path)
        else:
            raise ValueError(f"Unsupported conversion: HTML to {to_ext}")
            
    else:
        raise ValueError(f"Unsupported source format: {from_ext}")
