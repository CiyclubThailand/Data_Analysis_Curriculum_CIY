#!/usr/bin/env python3
"""Build Data Analysis curriculum PDF from the DOCX (CIY style)."""

from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT

def build_pdf_from_docx(docx_path, pdf_path):
    doc = Document(docx_path)
    story = []
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        name='CIYTitle',
        parent=styles['Heading1'],
        fontSize=16,
        spaceAfter=12,
        alignment=TA_CENTER,
    )
    heading1 = ParagraphStyle(
        name='CIYH1',
        parent=styles['Heading1'],
        fontSize=14,
        spaceAfter=8,
    )
    heading2 = ParagraphStyle(
        name='CIYH2',
        parent=styles['Heading2'],
        fontSize=12,
        spaceAfter=6,
    )
    body = ParagraphStyle(
        name='CIYBody',
        parent=styles['Normal'],
        fontSize=10,
        spaceAfter=6,
    )
    bullet = ParagraphStyle(
        name='CIYBullet',
        parent=styles['Normal'],
        fontSize=10,
        leftIndent=20,
        spaceAfter=4,
        bulletIndent=10,
    )

    pdf = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        leftMargin=1.5*cm,
        rightMargin=1.5*cm,
        topMargin=1.5*cm,
        bottomMargin=1.5*cm,
    )

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            story.append(Spacer(1, 6))
            continue
        # Escape XML for ReportLab
        text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        if para.style and 'Heading' in para.style.name:
            if para.style.name == 'Title' or (para.runs and para.runs[0].bold and len(text) < 80):
                try:
                    story.append(Paragraph(text, title_style if len(text) < 60 else heading1))
                except Exception:
                    story.append(Paragraph(text, body))
            else:
                story.append(Paragraph(text, heading2))
        else:
            is_bullet = any(r.text.strip().startswith('●') or r.text.strip().startswith('○') for r in para.runs) or (para.style and 'List' in str(para.style.name))
            if is_bullet or (text.startswith('●') or text.startswith('○') or text.startswith('-')):
                if text.startswith('●') or text.startswith('○'):
                    text = '• ' + text[1:].strip()
                elif text.startswith('-'):
                    text = '• ' + text[1:].strip()
                story.append(Paragraph(text, bullet))
            else:
                story.append(Paragraph(text, body))

    # Add table for Evaluation Criteria (from our known structure)
    story.append(Spacer(1, 12))
    story.append(Paragraph("Evaluation Criteria (Project & Sessions)", heading1))
    story.append(Paragraph("Coaches can use these categories when assessing deliverables and project presentation:", body))
    story.append(Spacer(1, 6))
    data = [
        ['Category', 'Description'],
        ['Data handling', 'Correct load, clean, and merge; appropriate use of types and missing values'],
        ['Analysis', 'Relevant statistics and groupings; correct use of groupby, pivot, merge'],
        ['Visualization', 'Charts match data type; clear labels, title; readable and honest representation'],
        ['Storytelling', 'Clear question, logical flow, and short written/oral summary'],
        ['Completeness & effort', 'Deliverables submitted on time; code and steps documented where required'],
    ]
    t = Table(data, colWidths=[4*cm, 12*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
    ]))
    story.append(t)

    pdf.build(story)
    print("PDF saved:", pdf_path)

if __name__ == "__main__":
    build_pdf_from_docx(
        "/Users/ciy_th/Desktop/cur/Data_Analysis_Curriculum_CIY.docx",
        "/Users/ciy_th/Desktop/cur/Data_Analysis_Curriculum_CIY.pdf",
    )
