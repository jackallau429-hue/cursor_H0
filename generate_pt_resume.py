#!/usr/bin/env python3
"""Part-time cafe / customer service resume for Herman Mok."""

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, black, white
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle, KeepTogether
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import shutil
import os

FONT_REG = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FONT_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
pdfmetrics.registerFont(TTFont("Body", FONT_REG))
pdfmetrics.registerFont(TTFont("BodyBold", FONT_BOLD))

ACCENT = HexColor("#1A5F4A")
MUTED = HexColor("#555555")
LINE = HexColor("#C8D5CF")

PDF_OUT = "/workspace/Herman_Mok_PartTime_Service_Resume.pdf"
DOCX_OUT = "/workspace/Herman_Mok_PartTime_Service_Resume.docx"


def S(name, font, size, leading, **kw):
    kw.setdefault("textColor", black)
    return ParagraphStyle(
        name, fontName=font, fontSize=size, leading=leading, **kw
    )


def styles():
    return {
        "name": S("name", "BodyBold", 18, 22, alignment=TA_CENTER, spaceAfter=2),
        "tag": S("tag", "Body", 10, 13, alignment=TA_CENTER, textColor=ACCENT, spaceAfter=4),
        "contact": S("contact", "Body", 8.5, 11, alignment=TA_CENTER, textColor=MUTED, spaceAfter=8),
        "section": S("section", "BodyBold", 10.5, 13, textColor=ACCENT, spaceBefore=8, spaceAfter=2),
        "body": S("body", "Body", 9, 12, spaceAfter=3),
        "job_title": S("job_title", "BodyBold", 9.5, 12, spaceBefore=5, spaceAfter=0),
        "job_meta": S("job_meta", "Body", 8.5, 11, textColor=MUTED, spaceAfter=2),
        "bullet": S("bullet", "Body", 9, 12, leftIndent=10, spaceAfter=1),
        "skill": S("skill", "Body", 9, 12, spaceAfter=2),
    }


def rule():
    return HRFlowable(width="100%", thickness=1, color=LINE, spaceBefore=0, spaceAfter=4)


def bullet(text, s):
    return Paragraph(f"• {text}", s["bullet"])


def build_pdf():
    s = styles()
    doc = SimpleDocTemplate(
        PDF_OUT,
        pagesize=A4,
        leftMargin=16 * mm,
        rightMargin=16 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
        title="Herman Mok — Part-time Service Resume",
        author="Mok Hoi Man (Herman)",
    )
    story = []

    story.append(Paragraph("Herman Mok (Mok Hoi Man)", s["name"]))
    story.append(Paragraph("Part-time Customer Service / Cafe / Retail", s["tag"]))
    story.append(
        Paragraph(
            "Tokyo (Koto-ku)  |  +81-80-9078-5842  |  hoimanmok@gmail.com<br/>"
            "English (fluent)  ·  Cantonese (native)  ·  Japanese (JLPT N3, learning)<br/>"
            "Visa: Dependent — available for part-time work up to 28 hrs/week with permission",
            s["contact"],
        )
    )

    story.append(Paragraph("PROFILE", s["section"]))
    story.append(rule())
    story.append(
        Paragraph(
            "Friendly, reliable customer-facing professional with guest service, retail, sales, "
            "and event support experience in Hong Kong and Australia. Comfortable with visitors, "
            "cash handling, explaining products/experiences, and staying calm with busy queues. "
            "Currently living in Tokyo and looking for part-time cafe, customer service, or retail roles "
            "to stay active while exploring full-time opportunities.",
            s["body"],
        )
    )

    story.append(Paragraph("EXPERIENCE", s["section"]))
    story.append(rule())

    # Australia WH
    story.append(Paragraph("Working Holiday — Australia", s["job_title"]))
    story.append(Paragraph("Sales Associate / Retail Staff / Escape Room Game Master  |  ~2015 – 2016", s["job_meta"]))
    story.append(bullet("Worked across customer-facing roles during a one-year working holiday after university.", s))
    story.append(bullet("<b>Sales:</b> Helped customers, explained products, and supported daily store targets in a sales environment.", s))
    story.append(bullet("<b>Dollar shop retail staff:</b> Served customers, handled checkout, restocked shelves, and kept the shop tidy during busy periods.", s))
    story.append(bullet("<b>Escape room Game Master:</b> Briefed guests on rules, monitored games, gave hints when needed, and ensured a fun, safe experience from start to finish.", s))

    # Ngong Ping 360
    story.append(Paragraph("Ngong Ping 360 — Hong Kong", s["job_title"]))
    story.append(Paragraph("Guest Service Staff (part-time / long-term during university)  |  ~2012 – 2015", s["job_meta"]))
    story.append(bullet("Provided guest service at a major tourism attraction for international and local visitors.", s))
    story.append(bullet("Answered questions, gave directions, supported queue and visitor flow, and handled guest enquiries politely under pressure.", s))
    story.append(bullet("Built strong habits around punctuality, teamwork, and clear communication with diverse guests.", s))

    # Adecco
    story.append(Paragraph("Adecco — Hong Kong (casual / event assignments)", s["job_title"]))
    story.append(Paragraph("Event Helper  |  ~2013 – 2015 (casual)", s["job_meta"]))
    story.append(bullet("Supported events on a casual basis: setup, guest guidance, crowd support, and on-the-day task coordination.", s))
    story.append(bullet("Adapted quickly to different venues, teams, and short-notice instructions.", s))

    story.append(Paragraph("SKILLS", s["section"]))
    story.append(rule())
    story.append(
        Paragraph(
            "<b>Customer service:</b> Guest greeting, enquiry handling, queue support, complaint escalation awareness<br/>"
            "<b>Retail / cafe-ready:</b> Cashier support, product explanation, store upkeep, shift teamwork<br/>"
            "<b>Events:</b> Setup support, visitor guidance, flexible ad-hoc tasks<br/>"
            "<b>Languages:</b> English (fluent), Cantonese (native), Japanese (JLPT N3 — reading OK, conversation in progress)<br/>"
            "<b>Soft skills:</b> Reliable, calm under pressure, friendly with guests, quick to learn new SOPs",
            s["skill"],
        )
    )

    story.append(Paragraph("EDUCATION", s["section"]))
    story.append(rule())
    story.append(
        Paragraph(
            "<b>The Hong Kong Polytechnic University</b> — BSc (Hons) Computing (Minor: Accountancy), 2011 – 2015",
            s["body"],
        )
    )

    story.append(Paragraph("AVAILABILITY", s["section"]))
    story.append(rule())
    story.append(
        Paragraph(
            "Seeking part-time roles in Tokyo (cafe / customer service / retail / guest service). "
            "Open to weekday and weekend shifts. Exact hours flexible within Dependent-visa part-time limits.",
            s["body"],
        )
    )

    story.append(Spacer(1, 6))
    story.append(
        Paragraph(
            "<i>Note: Exact month ranges for part-time/casual roles are approximate. Happy to clarify details in interview.</i>",
            S("note", "Body", 7.5, 10, textColor=MUTED),
        )
    )

    doc.build(story)
    print("Wrote", PDF_OUT)


def set_run_font(run, size=10, bold=False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color
    r = run._element.get_or_add_rPr()
    rFonts = r.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")


def build_docx():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(1.4)
        sec.bottom_margin = Cm(1.4)
        sec.left_margin = Cm(1.8)
        sec.right_margin = Cm(1.8)

    green = RGBColor(0x1A, 0x5F, 0x4A)
    muted = RGBColor(0x55, 0x55, 0x55)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Herman Mok (Mok Hoi Man)")
    set_run_font(r, 18, True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Part-time Customer Service / Cafe / Retail")
    set_run_font(r, 11, False, green)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(
        "Tokyo (Koto-ku)  |  +81-80-9078-5842  |  hoimanmok@gmail.com\n"
        "English (fluent) · Cantonese (native) · Japanese (JLPT N3, learning)\n"
        "Visa: Dependent — available for part-time work up to 28 hrs/week with permission"
    )
    set_run_font(r, 9, False, muted)

    def heading(text):
        p = doc.add_paragraph()
        r = p.add_run(text)
        set_run_font(r, 11, True, green)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(2)

    def body(text, size=10):
        p = doc.add_paragraph()
        r = p.add_run(text)
        set_run_font(r, size)
        p.paragraph_format.space_after = Pt(2)
        return p

    def job(title, meta):
        p = doc.add_paragraph()
        r = p.add_run(title)
        set_run_font(r, 10, True)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(0)
        p = doc.add_paragraph()
        r = p.add_run(meta)
        set_run_font(r, 9, False, muted)
        p.paragraph_format.space_after = Pt(2)

    def bul(text):
        p = doc.add_paragraph(style="List Bullet")
        p.clear()
        r = p.add_run(text)
        set_run_font(r, 10)
        p.paragraph_format.space_after = Pt(1)

    heading("PROFILE")
    body(
        "Friendly, reliable customer-facing professional with guest service, retail, sales, "
        "and event support experience in Hong Kong and Australia. Comfortable with visitors, "
        "cash handling, explaining products/experiences, and staying calm with busy queues. "
        "Currently living in Tokyo and looking for part-time cafe, customer service, or retail roles "
        "to stay active while exploring full-time opportunities."
    )

    heading("EXPERIENCE")

    job("Working Holiday — Australia", "Sales Associate / Retail Staff / Escape Room Game Master  |  ~2015 – 2016")
    bul("Worked across customer-facing roles during a one-year working holiday after university.")
    bul("Sales: Helped customers, explained products, and supported daily store targets.")
    bul("Dollar shop retail staff: Served customers, handled checkout, restocked shelves, and kept the shop tidy.")
    bul("Escape room Game Master: Briefed guests, monitored games, gave hints, and ensured a fun, safe experience.")

    job("Ngong Ping 360 — Hong Kong", "Guest Service Staff (part-time / long-term during university)  |  ~2012 – 2015")
    bul("Provided guest service at a major tourism attraction for international and local visitors.")
    bul("Answered questions, gave directions, supported queue flow, and handled guest enquiries under pressure.")
    bul("Built strong habits around punctuality, teamwork, and clear communication with diverse guests.")

    job("Adecco — Hong Kong (casual / event assignments)", "Event Helper  |  ~2013 – 2015 (casual)")
    bul("Supported events: setup, guest guidance, crowd support, and on-the-day task coordination.")
    bul("Adapted quickly to different venues, teams, and short-notice instructions.")

    heading("SKILLS")
    body(
        "Customer service: Guest greeting, enquiry handling, queue support\n"
        "Retail / cafe-ready: Cashier support, product explanation, store upkeep, shift teamwork\n"
        "Events: Setup support, visitor guidance, flexible ad-hoc tasks\n"
        "Languages: English (fluent), Cantonese (native), Japanese (JLPT N3)\n"
        "Soft skills: Reliable, calm under pressure, friendly with guests, quick to learn SOPs"
    )

    heading("EDUCATION")
    body("The Hong Kong Polytechnic University — BSc (Hons) Computing (Minor: Accountancy), 2011 – 2015")

    heading("AVAILABILITY")
    body(
        "Seeking part-time roles in Tokyo (cafe / customer service / retail / guest service). "
        "Open to weekday and weekend shifts within Dependent-visa part-time limits."
    )

    p = doc.add_paragraph()
    r = p.add_run("Note: Exact month ranges for part-time/casual roles are approximate.")
    set_run_font(r, 8, False, muted)

    doc.save(DOCX_OUT)
    print("Wrote", DOCX_OUT)


if __name__ == "__main__":
    build_pdf()
    build_docx()
    os.makedirs("/opt/cursor/artifacts", exist_ok=True)
    os.makedirs("/agent/repos/cursor_H0", exist_ok=True)
    for src in (PDF_OUT, DOCX_OUT):
        dst = f"/opt/cursor/artifacts/{os.path.basename(src)}"
        shutil.copy(src, dst)
        print("Copied", dst)
        # repo path may be same mount as /workspace
        repo_dst = f"/agent/repos/cursor_H0/{os.path.basename(src)}"
        if os.path.realpath(src) != os.path.realpath(repo_dst):
            shutil.copy(src, repo_dst)
            print("Copied", repo_dst)
