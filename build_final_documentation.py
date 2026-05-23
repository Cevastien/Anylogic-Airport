import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from datetime import datetime
from statistics import mean

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

try:
    from openpyxl import load_workbook
except Exception:
    load_workbook = None


ROOT = os.path.abspath(os.path.dirname(__file__))
OUT_DIR = os.path.join(ROOT, "outputs")
DOCX_PATH = os.path.join(OUT_DIR, "CSE10_A320_Boarding_Final_Documentation.docx")
ALP_PATH = os.path.join(ROOT, "Airport_Road.alp")
FINAL_RUNS_PATH = r"C:\Users\username\Downloads\AirportBoarding_Final - Version 1 - Completed runs.xlsx"
AIRPORT_ROAD_RUNS_PATH = r"C:\Users\username\Downloads\Airport_Road - Version 3 - Completed runs.xlsx"
FLOWCHART_IMG = os.path.join(ROOT, "ppt_audit", "slide_previews", "slide_05.png")
LAYOUT_IMG = os.path.join(ROOT, "ppt_audit", "slide_previews", "slide_07.png")
HERO_IMG = os.path.join(ROOT, "Screenshot 2026-05-11 161959.png")


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(25, 25, 25)
MUTED = RGBColor(90, 90, 90)
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
BORDER = "D9E2EC"


TOC_ENTRIES = [
    ("Document Checklist", "Document Checklist"),
    ("1. Introduction", "1. Introduction"),
    ("2. Problem Description", "2. Problem Description"),
    ("3. Objectives", "3. Objectives"),
    ("4. System Description", "4. System Description"),
    ("5. Model Design", "5. Model Design"),
    ("6. Assumptions", "6. Assumptions"),
    ("7. Simulation Setup", "7. Simulation Setup"),
    ("8. Results and Analysis", "8. Results and Analysis"),
    ("9. Recommendations", "9. Recommendations"),
    ("10. Conclusion", "10. Conclusion"),
    ("Appendix A. Simulation Codes", "Appendix A. Simulation Codes"),
    ("Appendix B. Replication Samples", "Appendix B. Replication Samples"),
]

DEFAULT_PAGE_MAP = {
    "Document Checklist": "3",
    "1. Introduction": "4",
    "2. Problem Description": "5",
    "3. Objectives": "6",
    "4. System Description": "7",
    "5. Model Design": "8",
    "6. Assumptions": "9",
    "7. Simulation Setup": "10",
    "8. Results and Analysis": "11",
    "9. Recommendations": "12",
    "10. Conclusion": "13",
    "Appendix A. Simulation Codes": "14",
    "Appendix B. Replication Samples": "22",
}


def page_map_from_arg():
    if len(sys.argv) < 2:
        return DEFAULT_PAGE_MAP
    path = sys.argv[1]
    if not os.path.exists(path):
        return DEFAULT_PAGE_MAP
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def set_run_font(run, name="Calibri", size=None, color=None, bold=None, italic=None):
    run.font.name = name
    run._element.get_or_add_rPr()
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def set_paragraph_spacing(paragraph, before=0, after=6, line=1.10):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line


def paragraph_bottom_border(paragraph, color="BFBFBF", size="8", space="4"):
    p_pr = paragraph._p.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        p_pr.append(borders)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), space)
    bottom.set(qn("w:color"), color)
    borders.append(bottom)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for name, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_width(cell, width_in):
    width = int(width_in * 1440)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width))
    tc_w.set(qn("w:type"), "dxa")


def set_table_borders(table, color=BORDER):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "6")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def add_page_field(paragraph):
    def fld_char(kind):
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), kind)
        return e

    def instr(text):
        e = OxmlElement("w:instrText")
        e.set(qn("xml:space"), "preserve")
        e.text = text
        return e

    run = paragraph.add_run()
    run._r.append(fld_char("begin"))
    run._r.append(instr(" PAGE "))
    run._r.append(fld_char("separate"))
    t = OxmlElement("w:t")
    t.text = "1"
    run._r.append(t)
    run._r.append(fld_char("end"))


def add_num_pages_field(paragraph):
    def fld_char(kind):
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), kind)
        return e

    def instr(text):
        e = OxmlElement("w:instrText")
        e.set(qn("xml:space"), "preserve")
        e.text = text
        return e

    run = paragraph.add_run()
    run._r.append(fld_char("begin"))
    run._r.append(instr(" NUMPAGES "))
    run._r.append(fld_char("separate"))
    t = OxmlElement("w:t")
    t.text = "1"
    run._r.append(t)
    run._r.append(fld_char("end"))


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(11)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    title = styles["Title"]
    title.font.name = "Calibri"
    title._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    title._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    title.font.size = Pt(24)
    title.font.bold = True
    title.font.color.rgb = RGBColor(0, 0, 0)
    title.paragraph_format.space_after = Pt(10)

    for name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 16, 8),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ]:
        st = styles[name]
        st.font.name = "Calibri"
        st._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        st._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True

    code = styles.add_style("CodeBlock", 1)
    code.font.name = "Courier New"
    code._element.rPr.rFonts.set(qn("w:ascii"), "Courier New")
    code._element.rPr.rFonts.set(qn("w:hAnsi"), "Courier New")
    code.font.size = Pt(8.5)
    code.font.color.rgb = RGBColor(35, 35, 35)
    code.paragraph_format.space_before = Pt(0)
    code.paragraph_format.space_after = Pt(0)
    code.paragraph_format.line_spacing = 1.0

    cap = styles.add_style("CaptionSmall", 1)
    cap.font.name = "Calibri"
    cap._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    cap._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    cap.font.size = Pt(9)
    cap.font.italic = True
    cap.font.color.rgb = MUTED
    cap.paragraph_format.space_before = Pt(3)
    cap.paragraph_format.space_after = Pt(9)

    header = section.header.paragraphs[0]
    header.text = "CSE10 Final Simulation Documentation"
    header.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_run_font(header.runs[0], size=9, color=MUTED)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = footer.add_run("Page ")
    set_run_font(r, size=9, color=MUTED)
    add_page_field(footer)
    r = footer.add_run(" of ")
    set_run_font(r, size=9, color=MUTED)
    add_num_pages_field(footer)


def add_para(doc, text="", style=None, bold=False, italic=False, size=None, color=None, align=None, before=0, after=6):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        set_run_font(r, size=size, color=color or INK, bold=bold, italic=italic)
    if align is not None:
        p.alignment = align
    set_paragraph_spacing(p, before=before, after=after)
    return p


def add_heading(doc, text, level=1):
    return doc.add_heading(text, level=level)


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)
        set_paragraph_spacing(p, after=4)


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)
        set_paragraph_spacing(p, after=4)


def add_data_table(doc, headers, rows, widths=None, font_size=9, header_fill=LIGHT_GRAY):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0].cells
    for idx, text in enumerate(headers):
        hdr[idx].text = str(text)
        shade_cell(hdr[idx], header_fill)
        set_cell_margins(hdr[idx])
        hdr[idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if widths:
            set_cell_width(hdr[idx], widths[idx])
        p = hdr[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            set_run_font(run, size=font_size, bold=True, color=INK)
    for row in rows:
        cells = table.add_row().cells
        for idx, val in enumerate(row):
            cells[idx].text = "" if val is None else str(val)
            set_cell_margins(cells[idx])
            cells[idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if widths:
                set_cell_width(cells[idx], widths[idx])
            p = cells[idx].paragraphs[0]
            if idx == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                set_run_font(run, size=font_size, color=INK)
    add_para(doc, "", after=4)
    return table


def add_callout(doc, label, text):
    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, color="CBD5E1")
    cell = table.cell(0, 0)
    shade_cell(cell, LIGHT_BLUE)
    set_cell_margins(cell, top=120, bottom=120, start=160, end=160)
    set_cell_width(cell, 6.35)
    p = cell.paragraphs[0]
    r = p.add_run(label + ": ")
    set_run_font(r, bold=True, size=10.5, color=DARK_BLUE)
    r = p.add_run(text)
    set_run_font(r, size=10.5, color=INK)
    set_paragraph_spacing(p, after=0)
    add_para(doc, "", after=4)


def add_picture_if_exists(doc, path, caption, width=6.25):
    if not os.path.exists(path):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(path, width=Inches(width))
    add_para(doc, caption, style="CaptionSmall", align=WD_ALIGN_PARAGRAPH.CENTER)


def add_code_block(doc, title, code_text, max_lines=None):
    add_heading(doc, title, level=3)
    if not code_text.strip():
        code_text = "Code section not found in the available model export."
    lines = code_text.strip().replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if max_lines and len(lines) > max_lines:
        lines = lines[:max_lines] + ["..."]
    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, color="D0D7DE")
    cell = table.cell(0, 0)
    shade_cell(cell, "F6F8FA")
    set_cell_margins(cell, top=100, bottom=100, start=120, end=120)
    set_cell_width(cell, 6.35)
    cell.text = ""
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.style = "CodeBlock"
        p.add_run(line.rstrip())
    add_para(doc, "", after=4)


def load_alp_context():
    context = {
        "description": "Airbus A320 boarding simulation with 30 rows, 3-3 seating, 180 passengers, aisle congestion, luggage storage, and Window-First versus Back-First strategy comparison.",
        "anylogic_version": "",
        "model_time_unit": "Minute",
        "parameters": {},
        "functions": {},
        "source_wf_code": "",
        "source_bf_code": "",
    }
    if not os.path.exists(ALP_PATH):
        return context
    tree = ET.parse(ALP_PATH)
    root = tree.getroot()
    context["anylogic_version"] = root.attrib.get("AnyLogicVersion", "")
    model = root.find("./Model")
    if model is not None:
        context["description"] = model.findtext("Description") or context["description"]
        context["model_time_unit"] = model.findtext("ModelTimeUnit") or context["model_time_unit"]
    main = None
    for aoc in root.findall("./Model/ActiveObjectClasses/ActiveObjectClass"):
        if aoc.findtext("Name") == "Main":
            main = aoc
            break
    if main is None:
        return context

    for var in main.find("Variables") or []:
        if var.attrib.get("Class") == "Parameter":
            name = var.findtext("Name") or ""
            code = ""
            cv = var.find(".//Code")
            if cv is not None and cv.text:
                code = cv.text.strip()
            context["parameters"][name] = code

    for fname in [
        "applyBoardingStrategyInput",
        "resetBoardingRunState",
        "closeBoardingIfNeeded",
        "markMissedPassenger",
        "statsSelectedBoardingTime",
        "statsSelectedBoardingEfficiency",
        "recordBoardingRunResult",
        "exportBoardingResultsToCSV",
        "statsBetterStrategy",
    ]:
        f = next((x for x in (main.find("Functions") or []) if x.findtext("Name") == fname), None)
        if f is not None:
            context["functions"][fname] = (f.findtext("Body") or "").strip()

    for obj in main.iter("EmbeddedObject"):
        nm = obj.findtext("Name")
        if nm in ("source_WF", "source_BF"):
            snippets = []
            for code in obj.iter("Code"):
                text = (code.text or "").strip()
                if "p.boardingRow" in text or "Window-First" in text or "Back-First" in text:
                    snippets.append(text)
            if nm == "source_WF":
                context["source_wf_code"] = "\n\n".join(snippets)
            else:
                context["source_bf_code"] = "\n\n".join(snippets)
    return context


def load_run_samples():
    rows = []
    final_summary_rows = [
        ["Window-First", "35.0", "180", "29.2 min", "128", "52", "71.1%", "Shorter total boarding time and slightly higher efficiency."],
        ["Back-First", "35.0", "180", "35.0 min", "127", "53", "70.6%", "Reached the cutoff with nearly the same passenger completion, but slower flow."],
    ]
    if load_workbook is None or not os.path.exists(FINAL_RUNS_PATH):
        return final_summary_rows, rows
    wb = load_workbook(FINAL_RUNS_PATH, data_only=True, read_only=True)
    ws = wb["Completed runs"]
    data = list(ws.iter_rows(values_only=True))
    if len(data) < 3:
        return final_summary_rows, rows
    headers = list(data[1])[1:]
    for raw in data[2:]:
        vals = list(raw)[1:]
        if not vals or vals[0] is None:
            continue
        d = dict(zip(headers, vals))
        rows.append([
            int(d.get("Run #") or 0),
            d.get("boardingStrategy") or d.get("strategyName") or "",
            f"{float(d.get('boardingWindowMinutes') or 0):.0f}",
            f"{float(d.get('latePassengerProbability') or 0):.2f}",
            f"{float(d.get('noShowProbability') or 0):.2f}",
            f"{float(d.get('CARRY_ON_PROBABILITY') or 0):.2f}",
            f"{float(d.get('totalBoardingTime') or 0):.1f}",
            f"{int(d.get('boardedPassengers') or 0)}",
            f"{int(d.get('missedPassengers') or 0)}",
            f"{float(d.get('boardingEfficiency') or 0):.1f}%",
            f"{int(d.get('aisleBlockingCount') or 0)}",
        ])
    return final_summary_rows, rows


def add_cover(doc):
    add_para(doc, "CSE10 Modeling and Simulation", bold=True, size=12, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    add_para(doc, "Final Simulation Documentation", bold=True, size=16, color=DARK_BLUE, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Comparing Back-First and Window-First Boarding Strategies in an Airbus A320")
    set_run_font(r, size=24, bold=True, color=RGBColor(0, 0, 0))
    set_paragraph_spacing(p, after=12, line=1.05)

    add_para(
        doc,
        "Optimizing passenger boarding efficiency through AnyLogic discrete-event and pedestrian simulation",
        size=12,
        color=MUTED,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        after=20,
    )

    if os.path.exists(HERO_IMG):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(HERO_IMG, width=Inches(6.25))
        set_paragraph_spacing(p, after=20)

    metadata = [
        ["Prepared by", "Princess Mae L. Planas"],
        ["Course", "CSE10"],
        ["Document Type", "Final defense documentation and simulation appendix"],
        ["Date", "May 2026"],
        ["Model File", "Airport_Road.alp"],
    ]
    add_data_table(doc, ["Field", "Details"], metadata, widths=[1.65, 4.65], font_size=10, header_fill=LIGHT_BLUE)
    add_para(
        doc,
        "This document includes the final cover page, table of contents, page-numbered report sections, simulation setup, result interpretations, simulation code excerpts, and replication sample outputs.",
        size=10,
        color=MUTED,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        after=0,
    )
    doc.add_page_break()


def add_toc(doc, page_map):
    add_heading(doc, "Table of Contents", level=1)
    add_para(doc, "The page references below correspond to the rendered final document.", color=MUTED, size=10, after=10)
    rows = []
    for display, key in TOC_ENTRIES:
        page = page_map.get(key, "")
        rows.append([display, page if page else "-"])
    add_data_table(doc, ["Section", "Page"], rows, widths=[5.55, 0.75], font_size=10, header_fill=LIGHT_BLUE)
    doc.add_page_break()


def add_checklist(doc):
    add_heading(doc, "Document Checklist", level=1)
    rows = [
        ["Final cover page", "Included on the first page with project title, course, author, and model file."],
        ["Table of contents", "Included with page references."],
        ["Formatted page numbers", "Included in the footer as Page X of Y."],
        ["Simulation code", "Included in Appendix A with the AnyLogic logic used for strategy selection, passenger assignment, cutoffs, and export."],
        ["Replication samples", "Included in Section 8 and Appendix B using completed-run outputs."],
        ["Interpretation of results", "Included in Sections 8, 9, and 10."],
    ]
    add_data_table(doc, ["Required item", "Where it is handled"], rows, widths=[2.05, 4.25], font_size=9.5, header_fill=LIGHT_BLUE)


def add_body_sections(doc, context, final_summary_rows, sample_rows):
    doc.add_page_break()
    add_heading(doc, "1. Introduction", level=1)
    add_para(
        doc,
        "Modeling and simulation is a method for representing a real-world system in a controlled computer environment. "
        "Instead of interrupting an actual operation, a model allows the analyst to test rules, timing, passenger behavior, "
        "resource limits, and alternative decisions before applying them in the real system.",
    )
    add_para(
        doc,
        "This project focuses on the aircraft boarding process for an Airbus A320. The study uses an AnyLogic model to compare "
        "Window-First and Back-First boarding strategies under a single-door, single-aisle cabin layout. The model is important "
        "because boarding efficiency affects turnaround time, passenger experience, gate scheduling, and airline operating cost.",
    )
    add_callout(
        doc,
        "Study focus",
        "The simulation evaluates which strategy produces better passenger flow, lower aisle congestion, and higher completion within a 35-minute boarding cutoff.",
    )

    doc.add_page_break()
    add_heading(doc, "2. Problem Description", level=1)
    add_para(
        doc,
        "Aircraft boarding is often delayed by aisle congestion, luggage storage, and seat-entry conflicts. In a narrow-body aircraft such as the A320, passengers move through one center aisle. "
        "When one passenger stops to store baggage or enter a row, the passengers behind that person must also slow down or wait.",
    )
    add_para(
        doc,
        "The problem becomes more critical when the aircraft must board within a fixed time window. If the boarding procedure is inefficient, some passengers may remain unseated by the cutoff, "
        "which can delay departure. Because testing every boarding policy directly on real flights would be expensive and disruptive, simulation is used to study the process first.",
    )
    add_bullets(doc, [
        "Crowded aisle: passengers have limited space to move, and the single aisle prevents overtaking.",
        "Passenger blocking: passengers stop while storing luggage or entering a row.",
        "Slow seating process: seat assignment order affects row-entry interference.",
        "Operational risk: inefficient boarding can increase turnaround time and create missed boarding within the model cutoff.",
    ])

    doc.add_page_break()
    add_heading(doc, "3. Objectives", level=1)
    add_para(doc, "The general objective is to compare Back-First and Window-First boarding strategies using an AnyLogic simulation model.")
    add_bullets(doc, [
        "To model the Airbus A320 aircraft cabin and passenger boarding process using discrete-event and pedestrian simulation.",
        "To assign passengers to rows and seats according to the selected boarding strategy.",
        "To measure boarding time, boarded passengers, missed passengers, boarding efficiency, aisle blocking, and luggage storage events.",
        "To compare Window-First and Back-First strategies under the same passenger load and cutoff window.",
        "To recommend the better strategy based on the simulation results and observed bottlenecks.",
    ])

    doc.add_page_break()
    add_heading(doc, "4. System Description", level=1)
    add_para(doc, "The modeled system is an Airbus A320 boarding operation. Passengers enter the boarding line, proceed through the boarding gate, move through the jetway and cabin aisle, store luggage when applicable, and take their assigned seats.")
    rows = [
        ["Entities", "Passengers and the flight being boarded."],
        ["Resources", "Single boarding door, one center aisle, seat rows, and overhead luggage space behavior."],
        ["Queues", "Boarding queue, aisle waiting, and temporary waiting caused by luggage or seat-entry blockage."],
        ["Events", "Passenger creation, strategy-based seat assignment, movement to row, luggage storage, seating, cutoff, and result export."],
        ["Outputs", "Boarding time, boarded passengers, missed passengers, efficiency, aisle blocking, luggage events, and average delays."],
    ]
    add_data_table(doc, ["System element", "Description"], rows, widths=[1.55, 4.75], font_size=9.5, header_fill=LIGHT_BLUE)
    add_picture_if_exists(doc, LAYOUT_IMG, "Figure 1. Airbus A320 cabin layout used as the boarding model reference.", width=6.25)

    doc.add_page_break()
    add_heading(doc, "5. Model Design", level=1)
    add_para(
        doc,
        "The model is built in AnyLogic and combines process flow logic with pedestrian movement. The process blocks create passengers, apply a boarding strategy, move passengers through the gate and aisle, and collect final seating and congestion statistics.",
    )
    add_picture_if_exists(doc, FLOWCHART_IMG, "Figure 2. Passenger boarding flow from seat assignment to luggage storage and seating.", width=6.15)
    rows = [
        ["PedSource", "Creates passengers for Window-First or Back-First runs depending on the selected mode."],
        ["PedService", "Represents the boarding queue and short boarding service time before cabin entry."],
        ["PedSelectOutput", "Routes passengers based on luggage condition and other decision logic."],
        ["PedGoTo", "Moves passengers to the aisle point near their assigned row."],
        ["Queue/PedWait", "Represents the final seating wait, luggage storage delay, and seated-passenger counting."],
        ["PedSink", "Removes missed or completed passengers from the modeled flow."],
    ]
    add_data_table(doc, ["AnyLogic component", "Role in the model"], rows, widths=[1.75, 4.55], font_size=9.5, header_fill=LIGHT_BLUE)
    add_para(
        doc,
        "The entity flow follows this logic: Create passenger -> assign row and seat -> join boarding queue -> enter gate -> move through cabin aisle -> store luggage if needed -> enter row -> seat or miss cutoff.",
    )

    doc.add_page_break()
    add_heading(doc, "6. Assumptions", level=1)
    add_bullets(doc, [
        "The aircraft is modeled as an Airbus A320 with 30 rows and six seats per row, for 180 total passengers.",
        "Only one boarding door and one center aisle are available.",
        "Passengers cannot overtake each other inside the aisle.",
        "Passengers have assigned seats before boarding begins.",
        "Carry-on luggage probability is represented in the model and affects storage events.",
        "The main comparison uses a 35-minute boarding cutoff.",
        "Unseated passengers at the cutoff are counted as missed passengers for the simulation output.",
        "The model focuses on boarding flow and does not include weather, crew boarding, aircraft servicing, or gate-change disruptions.",
    ])

    doc.add_page_break()
    add_heading(doc, "7. Simulation Setup", level=1)
    params = context.get("parameters", {})
    rows = [
        ["AnyLogic version", context.get("anylogic_version") or "Model exported from AnyLogic project file"],
        ["Model time unit", context.get("model_time_unit", "Minute")],
        ["Total passengers", params.get("totalPassengers", "180")],
        ["Aircraft layout", "30 rows, 3-3 seat layout"],
        ["Allowed boarding window", params.get("allowedBoardingWindowMinutes", "35.0") + " minutes"],
        ["Boarding strategies", "Window-First and Back-First"],
        ["Replication count per strategy", params.get("a320ReplicationCount", "20")],
        ["Carry-on luggage probability", params.get("a320LuggageProbability", "0.70")],
        ["Walking speed", params.get("a320WalkingSpeedMps", "0.85") + " m/s"],
    ]
    add_data_table(doc, ["Setup item", "Value"], rows, widths=[2.25, 4.05], font_size=9.5, header_fill=LIGHT_BLUE)
    add_para(doc, "Performance measures collected in the simulation include total boarding time, boarded passengers, missed passengers, boarding efficiency, aisle blocking count, average aisle blocking delay, luggage storage events, average luggage storage time, and waiting at cutoff.")

    doc.add_page_break()
    add_heading(doc, "8. Results and Analysis", level=1)
    add_para(
        doc,
        "The final comparison evaluates both strategies using the same 180-passenger load and 35-minute evaluation frame. The result summary shows a small but meaningful advantage for Window-First.",
    )
    add_data_table(
        doc,
        ["Strategy", "Cutoff", "Passengers", "Boarding time", "Boarded", "Missed", "Efficiency", "Interpretation"],
        final_summary_rows,
        widths=[1.0, 0.65, 0.75, 0.85, 0.65, 0.65, 0.75, 1.0],
        font_size=8.6,
        header_fill=LIGHT_BLUE,
    )
    add_callout(
        doc,
        "Key finding",
        "Window-First completed boarding faster at 29.2 minutes compared with Back-First at 35.0 minutes, while also seating one additional passenger and reaching a slightly higher boarding efficiency.",
    )
    add_para(
        doc,
        "The difference in boarded passengers is small, which means both strategies can support a similar completion level under the cutoff. However, the time advantage matters operationally because a shorter boarding process gives more buffer for departure preparation.",
    )
    add_para(
        doc,
        "The bottleneck analysis points to luggage storage and row-entry blockage as the main sources of congestion. Back-First fills the rear cabin first, but it does not remove the single-aisle restriction. Window-First reduces seat-crossing conflicts by seating window passengers first, which improves passenger flow during row entry.",
    )
    if sample_rows:
        add_heading(doc, "Representative Replication Samples", level=2)
        add_data_table(
            doc,
            ["Run", "Strategy", "Cutoff", "Late", "No-show", "Carry-on", "Time", "Boarded", "Missed", "Eff.", "Blocks"],
            sample_rows[:8],
            widths=[0.42, 0.9, 0.55, 0.52, 0.62, 0.65, 0.55, 0.65, 0.58, 0.55, 0.55],
            font_size=7.9,
            header_fill=LIGHT_BLUE,
        )
        add_para(
            doc,
            "The sample table above is included to show how completed-run outputs are recorded. Scenario values vary across the sample rows, so the final comparison table remains the primary basis for the strategy recommendation.",
            style="CaptionSmall",
        )

    doc.add_page_break()
    add_heading(doc, "9. Recommendations", level=1)
    add_numbered(doc, [
        "Use Window-First as the preferred strategy for this modeled A320 boarding process because it produced lower boarding time and slightly better efficiency.",
        "Improve carry-on luggage management, since luggage storage is one of the main causes of aisle blocking.",
        "Control spacing before cabin entry so that the aisle does not become overloaded at the aircraft door.",
        "Continue testing hybrid strategies, such as rear-window-first or zone-window combinations, to determine whether both aisle congestion and seat interference can be reduced.",
        "Use real airline boarding observations in future work to validate arrival patterns, luggage behavior, and walking-speed assumptions.",
    ])

    doc.add_page_break()
    add_heading(doc, "10. Conclusion", level=1)
    add_para(
        doc,
        "This project successfully modeled an Airbus A320 boarding process using AnyLogic simulation. The model represented passengers, seat assignments, luggage storage, aisle movement, seating, and cutoff-based performance measures.",
    )
    add_para(
        doc,
        "The results indicate that Window-First performed better than Back-First in this simulation environment. It achieved a shorter boarding time and slightly higher boarding efficiency, while the difference in seated passengers remained small. The simulation also showed that single-aisle movement, luggage storage, and row-entry interference are the strongest sources of boarding delay.",
    )
    add_para(
        doc,
        "Overall, simulation provided a useful decision-support method for comparing boarding rules before applying them to actual operations. The recommended strategy for this model is Window-First, supported by continued testing of luggage policies and hybrid boarding methods.",
    )


def clean_code(text):
    if not text:
        return ""
    text = text.replace("\t", "    ")
    text = re.sub(r"\n{3,}", "\n\n", text.strip())
    return text


def add_appendix_codes(doc, context):
    doc.add_page_break()
    add_heading(doc, "Appendix A. Simulation Codes", level=1)
    add_para(
        doc,
        "The excerpts below are taken from the AnyLogic project file and show the core logic used for strategy selection, passenger assignment, cutoff handling, statistics, and export.",
    )
    add_code_block(doc, "A.1 Boarding Strategy Selection", clean_code(context["functions"].get("applyBoardingStrategyInput", "")), max_lines=30)
    add_code_block(doc, "A.2 Window-First Passenger Assignment", clean_code(context.get("source_wf_code", "")), max_lines=55)
    add_code_block(doc, "A.3 Back-First Passenger Assignment", clean_code(context.get("source_bf_code", "")), max_lines=55)
    add_code_block(doc, "A.4 Cutoff and Missed Passenger Logic", clean_code(context["functions"].get("closeBoardingIfNeeded", "")), max_lines=75)
    add_code_block(doc, "A.5 Results Recording and CSV Export", clean_code(context["functions"].get("exportBoardingResultsToCSV", "")), max_lines=70)
    add_code_block(
        doc,
        "A.6 Strategy Decision Helper",
        clean_code(context["functions"].get("statsBetterStrategy", "")),
        max_lines=35,
    )


def add_appendix_samples(doc, sample_rows):
    doc.add_page_break()
    add_heading(doc, "Appendix B. Replication Samples", level=1)
    add_para(
        doc,
        "The table lists the completed-run sample records available in the final run workbook. These rows are included as evidence of replication-style output capture and scenario testing.",
    )
    if sample_rows:
        add_data_table(
            doc,
            ["Run", "Strategy", "Cutoff", "Late", "No-show", "Carry-on", "Time", "Boarded", "Missed", "Eff.", "Blocks"],
            sample_rows,
            widths=[0.42, 0.9, 0.55, 0.52, 0.62, 0.65, 0.55, 0.65, 0.58, 0.55, 0.55],
            font_size=7.9,
            header_fill=LIGHT_BLUE,
        )
    else:
        add_para(doc, "No completed-run workbook was available during document generation.")
    add_heading(doc, "Reproduction Procedure", level=2)
    add_numbered(doc, [
        "Open the final AnyLogic project file named Airport_Road.alp.",
        "Open the Simulation experiment titled A320 Boarding Simulation.",
        "Set totalPassengers to 180 and allowedBoardingWindowMinutes to 35.0.",
        "Select boardingStrategy as WindowFirst for Window-First trials or BackFirst for Back-First trials.",
        "Keep a320LuggageProbability at 0.70 and a320WalkingSpeedMps at 0.85 for the baseline run.",
        "Run the desired number of replications using a320ReplicationCount, which is set to 20 in the model.",
        "Export the results using the model's CSV export function or AnyLogic completed-runs export.",
    ])
    add_heading(doc, "Supporting Local Files", level=2)
    rows = [
        ["Airport_Road.alp", "Final AnyLogic model file inspected for parameters and code."],
        ["AirportBoarding_Final - Version 1 - Completed runs.xlsx", "Completed-run sample workbook used for replication sample rows."],
        ["Airport_Road - Version 3 - Completed runs.xlsx", "Earlier completed-run workbook containing the 35-minute Window-First baseline sample."],
        ["A320_Boarding_Strategy_Simulation_Defense.pdf", "Final defense summary used for the main comparison values."],
    ]
    add_data_table(doc, ["File", "Purpose"], rows, widths=[2.7, 3.6], font_size=9, header_fill=LIGHT_BLUE)


def build_docx(page_map):
    os.makedirs(OUT_DIR, exist_ok=True)
    context = load_alp_context()
    final_summary_rows, sample_rows = load_run_samples()

    doc = Document()
    configure_document(doc)
    add_cover(doc)
    add_toc(doc, page_map)
    add_checklist(doc)
    add_body_sections(doc, context, final_summary_rows, sample_rows)
    add_appendix_codes(doc, context)
    add_appendix_samples(doc, sample_rows)
    doc.save(DOCX_PATH)
    return DOCX_PATH


if __name__ == "__main__":
    path = build_docx(page_map_from_arg())
    print(path)
