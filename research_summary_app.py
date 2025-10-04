"""
Research Paper Summary App
Scans a folder for PDF/DOCX research papers, extracts metadata, summarizes, checks similarity, and generates a PDF report.

Requirements: pdfplumber, python-docx, reportlab, rapidfuzz, tkinter, re, collections
"""
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
from docx import Document
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from rapidfuzz import fuzz
from collections import Counter

# --- Helper Functions ---
def extract_text_pdf(filepath):
    text = ""
    try:
        with pdfplumber.open(filepath) as pdf:
            for page in pdf.pages:
                text += page.extract_text() or ""
    except Exception as e:
        text = f"[Error extracting PDF: {e}]"
    return text

def extract_text_docx(filepath):
    text = ""
    try:
        doc = Document(filepath)
        for para in doc.paragraphs:
            text += para.text + "\n"
    except Exception as e:
        text = f"[Error extracting DOCX: {e}]"
    return text

def detect_title(text):
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    return lines[0] if lines else "Not Found"

def detect_authors(text):
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    if len(lines) > 1:
        second = lines[1]
        if re.search(r"@|,|\band\b|\b[A-Z][a-z]+\b", second):
            return second
    return "Not Found"

def detect_keywords(text):
    match = re.search(r"Keywords[:]?\s*(.*)", text, re.IGNORECASE)
    if match:
        kw = match.group(1)
        return [k.strip() for k in re.split(r",|;", kw) if k.strip()]
    # Fallback: top 5 nouns
    words = re.findall(r"\b\w+\b", text.lower())
    stopwords = set(["the","and","of","in","to","a","is","for","on","with","by","an","as","at","from","that","this","are","be","was","were","it","or","which","has","have","but","not","can","will","we","our","their","they","these","those","may","also","such","using","used","use"])
    freq = Counter(w for w in words if w not in stopwords and len(w) > 2)
    return [w for w,_ in freq.most_common(5)]

def summarize_text(text, max_sentences=5):
    # Simple frequency-based extractive summary
    sentences = re.split(r"(?<=[.!?])\s+", text)
    words = re.findall(r"\w+", text.lower())
    freq = Counter(words)
    scored = [(sum(freq[w.lower()] for w in re.findall(r"\w+", s)), s) for s in sentences]
    top = sorted(scored, reverse=True)[:max_sentences]
    return " ".join(s for _,s in top)

def detect_category(keywords):
    cats = {
        "AI/ML": ["ai","machine learning","deep learning","neural","ml","artificial intelligence"],
        "Blockchain": ["blockchain","crypto","distributed ledger"],
        "Healthcare": ["health","medical","medicine","clinical","patient"],
        "Physics": ["physics","quantum","particle","energy","relativity"],
        "NLP": ["nlp","language","text","linguistics","natural language"]
    }
    for cat, keys in cats.items():
        for k in keywords:
            if any(kw in k.lower() for kw in keys):
                return cat
    return "Not Found"

def similarity_score(a, b):
    return fuzz.ratio(a, b)

# --- Main App Logic ---
def main():
    root = tk.Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title="Select Folder of Research Papers")
    if not folder:
        messagebox.showerror("Error", "No folder selected.")
        return
    files = [f for f in os.listdir(folder) if f.lower().endswith((".pdf",".docx"))]
    if not files:
        messagebox.showerror("Error", "No PDF or DOCX files found.")
        return
    papers = []
    for fname in files:
        fpath = os.path.join(folder, fname)
        if fname.lower().endswith(".pdf"):
            text = extract_text_pdf(fpath)
        else:
            text = extract_text_docx(fpath)
        title = detect_title(text)
        authors = detect_authors(text)
        keywords = detect_keywords(text)
        summary = summarize_text(text)
        category = detect_category(keywords)
        papers.append({
            "file": fname,
            "title": title,
            "authors": authors,
            "keywords": keywords,
            "summary": summary,
            "category": category,
            "text": text
        })
    # Similarity check
    for i, p1 in enumerate(papers):
        sims = []
        for j, p2 in enumerate(papers):
            if i != j:
                score = similarity_score(p1["title"] + p1["summary"], p2["title"] + p2["summary"])
                if score >= 70:
                    sims.append((p2["file"], score))
        p1["similar"] = sims
    # Generate PDF report
    report_path = os.path.join(folder, "summary_report.pdf")
    try:
        doc = SimpleDocTemplate(report_path, pagesize=letter, 
                              leftMargin=72, rightMargin=72, 
                              topMargin=72, bottomMargin=72)
        styles = getSampleStyleSheet()
        
        # Create custom styles to avoid font issues
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=18,
            spaceAfter=30,
            alignment=TA_CENTER
        )
        
        heading_style = ParagraphStyle(
            'CustomHeading',
            parent=styles['Heading2'],
            fontSize=14,
            spaceAfter=12,
            spaceBefore=20
        )
        
        normal_style = ParagraphStyle(
            'CustomNormal',
            parent=styles['Normal'],
            fontSize=10,
            spaceAfter=6
        )
        
        story = []
        story.append(Paragraph("Research Papers Summary Report", title_style))
        story.append(Spacer(1, 20))
        
        for i, p in enumerate(papers):
            # Escape special characters for XML/HTML parsing
            file_name = p['file'].replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            title = p['title'].replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            authors = p['authors'].replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            category = p['category'].replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            keywords = ', '.join(p['keywords']).replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            summary = p['summary'].replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
            
            story.append(Paragraph(f"<b>File:</b> {file_name}", heading_style))
            story.append(Paragraph(f"<b>Title:</b> {title}", normal_style))
            story.append(Paragraph(f"<b>Authors:</b> {authors}", normal_style))
            story.append(Paragraph(f"<b>Category:</b> {category}", normal_style))
            story.append(Paragraph(f"<b>Keywords:</b> {keywords}", normal_style))
            story.append(Paragraph(f"<b>Summary:</b> {summary}", normal_style))
            
            if p["similar"]:
                story.append(Paragraph("<b>Similar Papers:</b>", normal_style))
                for sim_file, sim_score in p["similar"]:
                    escaped_file = sim_file.replace('<', '&lt;').replace('>', '&gt;').replace('&', '&amp;')
                    story.append(Paragraph(f"• {escaped_file} ({sim_score}% similar)", normal_style))
            
            # Add page break between papers (except for the last one)
            if i < len(papers) - 1:
                story.append(PageBreak())
        
        doc.build(story)
    except Exception as e:
        # Fallback: Create a simple text-based PDF if ReportLab fails
        from reportlab.pdfgen import canvas
        c = canvas.Canvas(report_path, pagesize=letter)
        width, height = letter
        y = height - 50
        
        c.setFont("Helvetica-Bold", 16)
        c.drawString(50, y, "Research Papers Summary Report")
        y -= 40
        
        for p in papers:
            if y < 100:  # Start new page if near bottom
                c.showPage()
                y = height - 50
            
            c.setFont("Helvetica-Bold", 12)
            c.drawString(50, y, f"File: {p['file']}")
            y -= 20
            
            c.setFont("Helvetica", 10)
            c.drawString(50, y, f"Title: {p['title'][:80]}...")
            y -= 15
            c.drawString(50, y, f"Authors: {p['authors'][:80]}...")
            y -= 15
            c.drawString(50, y, f"Category: {p['category']}")
            y -= 15
            c.drawString(50, y, f"Keywords: {', '.join(p['keywords'])[:80]}...")
            y -= 25
        
        c.save()
    messagebox.showinfo("Done", f"Summary report generated: {report_path}")

if __name__ == "__main__":
    main()

"""
Instructions:

pip install pdfplumber python-docx reportlab rapidfuzz
pip install pyinstaller
pyinstaller --onefile research_summary_app.py

This will create dist/research_summary_app.exe, which you can double-click to run.
"""