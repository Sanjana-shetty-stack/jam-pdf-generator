import streamlit as st
import re
import io
from datetime import date
from xml.sax.saxutils import escape

from docx import Document

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import mm

from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
    HRFlowable,
    KeepTogether,
)

# ==========================================
# IIT JAM PDF GENERATOR
# ==========================================

st.set_page_config(
    page_title="IIT JAM PDF Generator",
    page_icon="📘",
    layout="wide",
)

NAVY = colors.HexColor("#18324B")
BLUE = colors.HexColor("#245B83")
GOLD = colors.HexColor("#C18B35")
LIGHT = colors.HexColor("#F1F5F8")
INK = colors.HexColor("#263442")


# ==========================================
# FILE READER
# ==========================================

def read_file(uploaded_file):
    if uploaded_file is None:
        return ""

    filename = uploaded_file.name.lower()
    data = uploaded_file.getvalue()

    if filename.endswith(".txt"):
        return data.decode("utf-8-sig")

    elif filename.endswith(".docx"):
        document = Document(io.BytesIO(data))
        return "\n".join(p.text for p in document.paragraphs)

    else:
        raise ValueError("Upload TXT or DOCX files only.")


# ==========================================
# TEXT CLEANING
# ==========================================

def safe_text(text):
    return escape(str(text)).replace("\n", "<br/>")


# ==========================================
# PDF STYLES
# ==========================================

def create_styles():
    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        name="Cover",
        fontName="Helvetica-Bold",
        fontSize=26,
        leading=32,
        alignment=TA_CENTER,
        textColor=NAVY,
        spaceAfter=15,
    ))

    styles.add(ParagraphStyle(
        name="CoverSubtitle",
        fontSize=11,
        alignment=TA_CENTER,
        textColor=BLUE,
        spaceAfter=12,
    ))

    styles.add(ParagraphStyle(
        name="Chapter",
        fontName="Helvetica-Bold",
        fontSize=19,
        leading=24,
        textColor=NAVY,
        spaceBefore=12,
        spaceAfter=10,
        keepWithNext=True,
    ))

    styles.add(ParagraphStyle(
        name="Section",
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=17,
        textColor=BLUE,
        spaceBefore=12,
        spaceAfter=7,
        keepWithNext=True,
    ))

    styles.add(ParagraphStyle(
        name="BodyCustom",
        fontSize=9.5,
        leading=15,
        textColor=INK,
        spaceAfter=7,
    ))

    styles.add(ParagraphStyle(
        name="Question",
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=15,
        textColor=NAVY,
        spaceAfter=5,
    ))

    styles.add(ParagraphStyle(
        name="Option",
        fontSize=9.5,
        leading=14,
        leftIndent=12,
        spaceAfter=3,
    ))

    styles.add(ParagraphStyle(
        name="Answer",
        fontName="Helvetica-Bold",
        fontSize=9.5,
        textColor=BLUE,
        spaceBefore=5,
        spaceAfter=5,
    ))

    # Named "BulletCustom" because "Bullet" already exists in the sample stylesheet
    styles.add(ParagraphStyle(
        name="BulletCustom",
        fontSize=9.5,
        leading=14,
        leftIndent=14,
        firstLineIndent=-9,
        spaceAfter=5,
    ))

    return styles


# ==========================================
# HEADER AND FOOTER
# ==========================================

def page_design(canvas, doc):
    canvas.saveState()

    width, height = A4

    canvas.setStrokeColor(GOLD)
    canvas.setLineWidth(1)
    canvas.line(18 * mm, height - 15 * mm, width - 18 * mm, height - 15 * mm)

    canvas.setStrokeColor(colors.lightgrey)
    canvas.line(18 * mm, 15 * mm, width - 18 * mm, 15 * mm)

    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.grey)

    canvas.drawString(18 * mm, 10 * mm, "IIT JAM STUDY MATERIAL")
    canvas.drawRightString(width - 18 * mm, 10 * mm, f"Page {doc.page}")

    canvas.restoreState()


# ==========================================
# DOCUMENT PARSER
# ==========================================

def parse_text(text):
    chapter = "IIT JAM Study Notes"
    sections = []

    current_heading = "Notes"
    current_content = []

    for raw in text.splitlines():
        line = raw.strip()

        if not line:
            continue

        if line.startswith("# "):
            if current_content:
                sections.append((current_heading, current_content))
            chapter = line[2:].strip()
            current_content = []

        elif line.startswith("## "):
            if current_content:
                sections.append((current_heading, current_content))
            current_heading = line[3:].strip()
            current_content = []

        else:
            current_content.append(line)

    if current_content:
        sections.append((current_heading, current_content))

    return chapter, sections


# ==========================================
# MCQ FORMATTER
# ==========================================

def format_mcqs(lines, styles, show_answers):
    result = []
    questions = []
    current = None

    for line in lines:
        match = re.match(r"^(Q\d+[\).:]?)\s*(.*)$", line, re.IGNORECASE)

        if match:
            if current:
                questions.append(current)

            current = {
                "question": match.group(1) + " " + match.group(2),
                "options": [],
                "answer": "",
                "solution": [],
            }
            continue

        if current is None:
            current = {
                "question": line,
                "options": [],
                "answer": "",
                "solution": [],
            }
            continue

        option = re.match(r"^([A-D])[\).]\s*(.*)$", line, re.IGNORECASE)

        if option:
            current["options"].append((option.group(1).upper(), option.group(2)))

        elif line.lower().startswith("answer:"):
            current["answer"] = line.split(":", 1)[1].strip()

        elif line.lower().startswith("solution:"):
            current["solution"].append(line.split(":", 1)[1].strip())

        elif current["solution"]:
            current["solution"].append(line)

        else:
            current["question"] += "\n" + line

    if current:
        questions.append(current)

    for q in questions:
        content = [Paragraph(safe_text(q["question"]), styles["Question"])]

        for letter, option in q["options"]:
            content.append(
                Paragraph(f"{letter}. {safe_text(option)}", styles["Option"])
            )

        if show_answers and q["answer"]:
            content.append(
                Paragraph("Answer: " + safe_text(q["answer"]), styles["Answer"])
            )

        if show_answers and q["solution"]:
            content.append(
                Paragraph(
                    "<b>Solution:</b> " + safe_text("\n".join(q["solution"])),
                    styles["BodyCustom"],
                )
            )

        panel = Table([[content]], colWidths=[170 * mm])

        panel.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.7, colors.lightgrey),
            ("LINEBEFORE", (0, 0), (0, 0), 2, GOLD),
            ("LEFTPADDING", (0, 0), (-1, -1), 10),
            ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ("TOPPADDING", (0, 0), (-1, -1), 8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ]))

        result.append(KeepTogether([panel, Spacer(1, 8)]))

    return result


# ==========================================
# PDF CREATION
# ==========================================

def generate_pdf(subject, chapter_title, text, show_answers=True):
    styles = create_styles()

    chapter, sections = parse_text(text)

    if chapter_title.strip():
        chapter = chapter_title.strip()

    buffer = io.BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=23 * mm,
        bottomMargin=22 * mm,
        title=chapter,
        author="IIT JAM Study Generator",
    )

    story = []

    # COVER PAGE
    story.append(Spacer(1, 30 * mm))
    story.append(Paragraph("IIT JAM", styles["CoverSubtitle"]))
    story.append(Paragraph(safe_text(chapter), styles["Cover"]))
    story.append(HRFlowable(width="45%", thickness=2, color=GOLD, hAlign="CENTER"))
    story.append(Spacer(1, 15))
    story.append(Paragraph(safe_text(subject) + " STUDY MATERIAL", styles["CoverSubtitle"]))
    story.append(Paragraph("NOTES | FORMULAS | MCQs | SOLUTIONS", styles["CoverSubtitle"]))
    story.append(Spacer(1, 15 * mm))

    cover_data = [
        ["Subject", subject],
        ["Chapter", chapter],
        ["Prepared on", date.today().strftime("%d %B %Y")],
    ]

    cover_table = Table(cover_data, colWidths=[40 * mm, 100 * mm])
    cover_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.lightgrey),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
    ]))

    story.append(cover_table)
    story.append(PageBreak())

    # CONTENTS
    story.append(Paragraph("CONTENTS", styles["Chapter"]))

    for heading, _ in sections:
        story.append(Paragraph("• " + safe_text(heading), styles["BodyCustom"]))

    story.append(Spacer(1, 10))

    # MAIN CONTENT
    for heading, lines in sections:
        story.append(Paragraph(safe_text(heading), styles["Section"]))

        if "mcq" in heading.lower() or "question bank" in heading.lower():
            story.extend(format_mcqs(lines, styles, show_answers))
            continue

        for line in lines:
            if re.match(r"^[-*•]\s*", line):
                clean = re.sub(r"^[-*•]\s*", "", line)
                story.append(Paragraph("• " + safe_text(clean), styles["BulletCustom"]))

            elif line.lower().startswith(("formula:", "important formula:")):
                formula_table = Table(
                    [[Paragraph(safe_text(line), styles["BodyCustom"])]],
                    colWidths=[170 * mm],
                )
                formula_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
                    ("BOX", (0, 0), (-1, -1), 0.8, BLUE),
                    ("LEFTPADDING", (0, 0), (-1, -1), 10),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                    ("TOPPADDING", (0, 0), (-1, -1), 8),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ]))
                story.append(formula_table)
                story.append(Spacer(1, 5))

            else:
                story.append(Paragraph(safe_text(line), styles["BodyCustom"]))

    pdf.build(story, onFirstPage=page_design, onLaterPages=page_design)

    buffer.seek(0)
    return buffer.getvalue()


# ==========================================
# STREAMLIT APPLICATION
# ==========================================

st.title("📘 IIT JAM Study PDF Generator")

st.write("Create professional study PDFs for Mathematics (MA) and Physics (PH).")

with st.sidebar:
    st.header("PDF Settings")

    subject = st.selectbox("Choose subject", ["Mathematics (MA)", "Physics (PH)"])

    chapter = st.text_input("Chapter name", placeholder="Example: Real Analysis")

    show_answers = st.checkbox("Include MCQ answers and solutions", value=True)

tab1, tab2, tab3 = st.tabs(["Paste Text", "Upload File", "Instructions"])

with tab1:
    pasted_text = st.text_area(
        "Paste your study material",
        height=350,
        placeholder="""# Real Analysis

## Notes
Write your notes here.

## Formulas
- Formula: a^2 + b^2 = c^2

## MCQs
Q1. What is 2 + 2?
A. 2
B. 3
C. 4
D. 5
Answer: C
Solution: 2 + 2 = 4.
""",
    )

with tab2:
    uploaded_file = st.file_uploader("Upload TXT or DOCX", type=["txt", "docx"])

    uploaded_text = ""

    if uploaded_file:
        try:
            uploaded_text = read_file(uploaded_file)
            st.success("File uploaded successfully.")
            st.text_area(
                "Uploaded content preview",
                uploaded_text,
                height=200,
                disabled=True,
            )
        except Exception as error:
            st.error(str(error))

with tab3:
    st.markdown("""
    ## Recommended text format

    ```text
    # Chapter Name

    ## Notes
    Write your explanations.

    ## Formulas
    - Formula: x^2 + y^2 = z^2

    ## MCQs
    Q1. What is the value of 2+2?
    A. 2
    B. 3
    C. 4
    D. 5
    Answer: C
    Solution: 2+2 equals 4.

    ## Revision Points
    - Important point 1
    - Important point 2
    ```

    Use `#` for the chapter title and `##` for sections.
    """)

# Pasted text takes priority if both are supplied.
source_text = pasted_text.strip() or uploaded_text.strip()

st.divider()

if st.button(
    "Generate Professional PDF",
    type="primary",
    disabled=not bool(source_text),
):
    try:
        with st.spinner("Creating your PDF..."):
            pdf_data = generate_pdf(subject, chapter, source_text, show_answers)

        code = "MA" if subject.startswith("Mathematics") else "PH"

        safe_chapter = re.sub(
            r"[^A-Za-z0-9_-]+", "_", chapter or "Study_Notes"
        ).strip("_")

        filename = f"IIT_JAM_{code}_{safe_chapter}.pdf"

        st.success("Your PDF is ready!")

        st.download_button(
            "⬇ Download PDF",
            data=pdf_data,
            file_name=filename,
            mime="application/pdf",
            type="primary",
        )

        st.info(
            "Please review equations, scientific details "
            "and MCQ answer keys before using the document."
        )

    except Exception as error:
        st.error(f"PDF generation failed: {error}")
