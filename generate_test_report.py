#!/usr/bin/env python3
"""Generate professional SAP EAM Business Function Test Report (DOCX)."""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement


# Brand colors
NAVY = RGBColor(0x0B, 0x2E, 0x4A)
STEEL = RGBColor(0x1F, 0x4E, 0x79)
ACCENT = RGBColor(0x2E, 0x75, 0xB6)
GRAY = RGBColor(0x59, 0x59, 0x59)
LIGHT_GRAY = RGBColor(0xF2, 0xF2, 0xF2)
PASS_GREEN = RGBColor(0x00, 0x70, 0x3C)
WARN = RGBColor(0xC0, 0x00, 0x00)


def set_run_font(run, name="Calibri", size=11, bold=False, italic=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color


def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_borders(cell, color="1F4E79", sz="8"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), sz)
        element.set(qn("w:color"), color)
        tcBorders.append(element)
    tcPr.append(tcBorders)


def set_narrow_margins(section):
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)


def add_page_number(paragraph):
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


def add_header_footer(doc):
    section = doc.sections[0]
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = hp.add_run("SAP EAM Business Function Test Report | LOG_EAM_CI")
    set_run_font(run, size=9, color=GRAY, italic=True)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run("Confidential  |  Page ")
    set_run_font(run, size=9, color=GRAY)
    add_page_number(fp)
    run2 = fp.add_run("  |  Insert screenshots in marked placeholders")
    set_run_font(run2, size=9, color=GRAY)


def add_heading_styled(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        if level == 1:
            set_run_font(run, size=16, bold=True, color=NAVY)
        elif level == 2:
            set_run_font(run, size=13, bold=True, color=STEEL)
        else:
            set_run_font(run, size=11, bold=True, color=ACCENT)
    return p


def add_para(doc, text, size=11, bold=False, italic=False, color=None, space_after=6, align=None):
    p = doc.add_paragraph()
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic, color=color or GRAY if italic else None)
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(text, style="List Bullet")
    p.paragraph_format.left_indent = Cm(0.75 + level * 0.5)
    p.paragraph_format.space_after = Pt(2)
    for run in p.runs:
        set_run_font(run, size=10)
    return p


def meta_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=2)
    table.autofit = True
    for i, (label, value) in enumerate(rows):
        c0, c1 = table.rows[i].cells
        c0.text = ""
        c1.text = ""
        r0 = c0.paragraphs[0].add_run(label)
        set_run_font(r0, size=10, bold=True, color=NAVY)
        r1 = c1.paragraphs[0].add_run(value)
        set_run_font(r1, size=10)
        shade_cell(c0, "E7EEF5")
        c0.width = Cm(5)
        c1.width = Cm(12)
    return table


def status_box_row(cell, label):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(label)
    set_run_font(run, size=9, bold=True, color=GRAY)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_screenshot_placeholder(doc, caption, height_inches=2.2):
    """Insert a bordered placeholder table for screenshots."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.rows[0].cells[0]
    set_cell_borders(cell, color="2E75B6", sz="18")
    shade_cell(cell, "F7FAFC")
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(28)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("📷  SCREENSHOT PLACEHOLDER")
    set_run_font(run, size=12, bold=True, color=ACCENT)

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(4)
    run2 = p2.add_run(caption)
    set_run_font(run2, size=10, italic=True, color=STEEL)

    p3 = cell.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(28)
    run3 = p3.add_run("→ Replace this box with your SAP screenshot (Paste / Insert → Pictures)")
    set_run_font(run3, size=9, color=GRAY)

    # spacer after
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return table


def result_line(doc):
    table = doc.add_table(rows=1, cols=4)
    labels = ["☐ Pass", "☐ Fail", "☐ Blocked", "☐ N/A"]
    for i, label in enumerate(labels):
        cell = table.rows[0].cells[i]
        status_box_row(cell, label)
        set_cell_borders(cell, color="BFBFBF", sz="6")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run("Actual Result / Comments: _______________________________________________________________")
    set_run_font(run, size=9, color=GRAY)
    run2_p = doc.add_paragraph()
    run2_p.paragraph_format.space_after = Pt(10)
    run2 = run2_p.add_run("Tester initials / Date: ____________ / ____________")
    set_run_font(run2, size=9, color=GRAY)


def add_test_case(doc, tc_id, title, objective, prerequisites, steps, expected, screenshot_captions):
    add_heading_styled(doc, f"{tc_id} — {title}", level=2)

    # Info table
    info = doc.add_table(rows=3, cols=2)
    fields = [
        ("Objective", objective),
        ("Prerequisites", prerequisites),
        ("Expected Result", expected),
    ]
    for i, (lab, val) in enumerate(fields):
        c0, c1 = info.rows[i].cells
        c0.text = ""
        c1.text = ""
        r0 = c0.paragraphs[0].add_run(lab)
        set_run_font(r0, size=9, bold=True, color=NAVY)
        shade_cell(c0, "E7EEF5")
        r1 = c1.paragraphs[0].add_run(val)
        set_run_font(r1, size=9)
        c0.width = Cm(3.5)
        c1.width = Cm(13.5)
        set_cell_borders(c0, "BFBFBF", "4")
        set_cell_borders(c1, "BFBFBF", "4")

    add_para(doc, "Test Steps (execute in order):", size=10, bold=True, color=STEEL, space_after=4)

    # Steps table
    step_table = doc.add_table(rows=1 + len(steps), cols=3)
    headers = ["Step", "Action", "Expected Observation"]
    for i, h in enumerate(headers):
        cell = step_table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(cell, "1F4E79")
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    for idx, (action, observation) in enumerate(steps, start=1):
        row = step_table.rows[idx]
        vals = [str(idx), action, observation]
        for j, val in enumerate(vals):
            cell = row.cells[j]
            cell.text = ""
            run = cell.paragraphs[0].add_run(val)
            set_run_font(run, size=9)
            if idx % 2 == 0:
                shade_cell(cell, "F2F7FB")
            set_cell_borders(cell, "BFBFBF", "4")
        row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row.cells[0].width = Cm(1.2)
        row.cells[1].width = Cm(8.5)
        row.cells[2].width = Cm(7.3)

    add_para(doc, "Evidence (screenshots):", size=10, bold=True, color=STEEL, space_after=4)
    for cap in screenshot_captions:
        add_screenshot_placeholder(doc, cap)

    add_para(doc, "Test Result:", size=10, bold=True, color=STEEL, space_after=4)
    result_line(doc)
    doc.add_paragraph()  # spacer


def build():
    doc = Document()
    set_narrow_margins(doc.sections[0])
    add_header_footer(doc)

    # ========== COVER ==========
    for _ in range(2):
        doc.add_paragraph()

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("SAP PLANT MAINTENANCE (EAM)")
    set_run_font(run, size=14, bold=True, color=STEEL)

    title2 = doc.add_paragraph()
    title2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title2.add_run("Business Function Test Report")
    set_run_font(run, size=22, bold=True, color=NAVY)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("LOG_EAM_CI_17  ·  LOG_EAM_CI_10  ·  LOG_EAM_CI_3\nLOG_EAM_CI_6  ·  LOG_EAM_CI_8  ·  LOG_EAM_CI_20")
    set_run_font(run, size=12, color=ACCENT)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = note.add_run("\nReady for evidence capture — insert SAP screenshots in the marked placeholders")
    set_run_font(run, size=10, italic=True, color=GRAY)

    doc.add_paragraph()
    meta_table(
        doc,
        [
            ("Document Title", "SAP EAM Business Function Test Report"),
            ("Business Functions", "LOG_EAM_CI_17, LOG_EAM_CI_10, LOG_EAM_CI_3, LOG_EAM_CI_6, LOG_EAM_CI_8, LOG_EAM_CI_20"),
            ("Module", "Plant Maintenance / Enterprise Asset Management (EAM)"),
            ("System / Client", "_______________________________"),
            ("Release / SP Level", "_______________________________"),
            ("Test Environment", "☐ DEV   ☐ QAS   ☐ PRE-PROD   ☐ Other: ________"),
            ("Tester Name", "_______________________________"),
            ("Test Period", "From ____________  To ____________"),
            ("Document Version", "1.0"),
            ("Status", "☐ Draft   ☐ In Progress   ☐ Completed   ☐ Signed Off"),
        ],
    )

    doc.add_paragraph()
    add_para(
        doc,
        "How to use this report: Execute each test case in sequence. Capture screenshots at every placeholder. "
        "Mark Pass / Fail / Blocked / N/A. Complete the sign-off section when all cases are finished.",
        size=10,
        italic=True,
        color=GRAY,
    )

    doc.add_page_break()

    # ========== TOC / OVERVIEW ==========
    add_heading_styled(doc, "1. Document Control & Scope", level=1)
    add_heading_styled(doc, "1.1 Purpose", level=2)
    add_para(
        doc,
        "This test report validates activation and correct functional behaviour of selected SAP EAM "
        "business functions (LOG_EAM_CI). It provides step-by-step tester instructions and dedicated "
        "screenshot placeholders so evidence can be attached without rewriting the document.",
    )

    add_heading_styled(doc, "1.2 In Scope", level=2)
    for item in [
        "LOG_EAM_CI_17 — Mass maintenance of task lists (IA38) & End-of-Use dates",
        "LOG_EAM_CI_10 — Maintenance plan cycle info, copy plans, collective measurement entry",
        "LOG_EAM_CI_3 — Inspection rounds, manual requirement dates, order release control, action log, WCM",
        "LOG_EAM_CI_6 — Call horizon in days, document flow, DMS in orders, cost visibility",
        "LOG_EAM_CI_8 — Material availability in IW38, plan call info, descriptions, measurement visibility",
        "LOG_EAM_CI_20 — Follow-on notifications from maintenance orders",
    ]:
        add_bullet(doc, item)

    add_heading_styled(doc, "1.3 Out of Scope", level=2)
    add_bullet(doc, "Performance / load testing")
    add_bullet(doc, "Authorisation redesign (beyond verifying enhanced checks where noted)")
    add_bullet(doc, "Custom Z-developments not related to the listed business functions")

    add_heading_styled(doc, "1.4 Prerequisites (Global)", level=2)
    for item in [
        "Business functions listed above are activated (SFW5) in the test client",
        "Tester has PM planner / maintenance roles with access to IA*, IP*, IW*, IE*, IL*, IQ* transactions",
        "Sample master data available: equipment, functional locations, task lists, maintenance plans, measuring points",
        "At least one change number (if testing with change numbers) and factory calendar maintained",
        "Screenshot tool ready (SAP GUI print screen or Snipping Tool)",
    ]:
        add_bullet(doc, item)

    add_heading_styled(doc, "1.5 Test Case Index", level=2)
    index = [
        ("TC-17-01", "LOG_EAM_CI_17", "Mass change task list headers & operations (IA38)"),
        ("TC-17-02", "LOG_EAM_CI_17", "End-of-Use date for equipment & functional locations"),
        ("TC-10-01", "LOG_EAM_CI_10", "Display maintenance plan cycle information (IP17/IP18)"),
        ("TC-10-02", "LOG_EAM_CI_10", "Copy maintenance plan from reference plan"),
        ("TC-10-03", "LOG_EAM_CI_10", "Collective entry of measurement documents"),
        ("TC-03-01", "LOG_EAM_CI_3", "Inspection rounds — technical objects at operation level"),
        ("TC-03-02", "LOG_EAM_CI_3", "Manual requirement dates for components"),
        ("TC-03-03", "LOG_EAM_CI_3", "Orders from plans not released automatically"),
        ("TC-03-04", "LOG_EAM_CI_3", "Action log for task lists"),
        ("TC-03-05", "LOG_EAM_CI_3", "Work Clearance Management — Lineups / Verification Lists"),
        ("TC-06-01", "LOG_EAM_CI_6", "Call horizon in calendar / working days"),
        ("TC-06-02", "LOG_EAM_CI_6", "Enhanced document flow in maintenance orders"),
        ("TC-06-03", "LOG_EAM_CI_6", "Document management at order / operation level"),
        ("TC-06-04", "LOG_EAM_CI_6", "Cost visibility (estimated / planned / actual)"),
        ("TC-08-01", "LOG_EAM_CI_8", "Material availability check from IW38"),
        ("TC-08-02", "LOG_EAM_CI_8", "Maintenance plan call information in order lists"),
        ("TC-08-03", "LOG_EAM_CI_8", "Vendor / material group / cost element descriptions"),
        ("TC-08-04", "LOG_EAM_CI_8", "Measurement documents from IE03 / IL03"),
        ("TC-20-01", "LOG_EAM_CI_20", "Create follow-on notification from maintenance order"),
    ]
    t = doc.add_table(rows=1 + len(index), cols=3)
    for i, h in enumerate(["Test Case ID", "Business Function", "Title"]):
        cell = t.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(cell, "0B2E4A")
    for r, row in enumerate(index, start=1):
        for c, val in enumerate(row):
            cell = t.rows[r].cells[c]
            cell.text = ""
            run = cell.paragraphs[0].add_run(val)
            set_run_font(run, size=9)
            if r % 2 == 0:
                shade_cell(cell, "F2F7FB")

    doc.add_page_break()

    # ========== BF SECTIONS ==========
    # ---- LOG_EAM_CI_17 ----
    add_heading_styled(doc, "2. LOG_EAM_CI_17 — Mass Task List Maintenance & Lifecycle Dates", level=1)
    add_para(
        doc,
        "Business Value: Enables mass maintenance of task lists and operations via IA38 and introduces "
        "lifecycle management (End-of-Use dates) for technical objects.",
        size=10,
        italic=True,
    )
    add_para(doc, "Key benefits under test:", size=10, bold=True, color=STEEL, space_after=2)
    add_bullet(doc, "Mass updates of task list headers, operations, and customer fields (online / background, with/without change number)")
    add_bullet(doc, "End-of-Use date on equipment and functional locations with configurable warning/error in order & notification processing")

    add_test_case(
        doc,
        "TC-17-01",
        "Mass change of task lists and operations (IA38)",
        "Verify that task list headers and operations can be mass-changed via IA38 online (and optionally in background).",
        "At least 2–3 existing task lists (general or equipment/FL task lists) with operations; optional change number.",
        [
            (
                "Enter transaction IA38 (Change Task Lists and Operations in Mass).",
                "Selection screen for task lists / operations is displayed.",
            ),
            (
                "Enter selection criteria (e.g. planning plant, task list type, group, status) and execute.",
                "List of matching task lists / operations appears.",
            ),
            (
                "Select multiple task list headers. Choose mass change for a header field (e.g. work center, planner group, or customer field).",
                "Mass change dialog opens with old/new value entry.",
            ),
            (
                "Enter new value. Choose Online execution (first run without change number if available).",
                "Change log / success messages shown; selected headers updated.",
            ),
            (
                "Open one changed task list in IA03/IA13 and verify the header field.",
                "New value is visible on the task list header.",
            ),
            (
                "Return to IA38. Select multiple operations. Mass-change an operation field (e.g. control key, work center, standard values).",
                "Operations updated; confirmation message displayed.",
            ),
            (
                "Optional: Repeat a change With change number and/or as Background job.",
                "Change number linked / job scheduled; updates applied as expected.",
            ),
        ],
        "Selected task list headers and operations are updated correctly; audit/success messages are clear; optional background and change-number runs succeed.",
        [
            "IA38 selection screen with criteria entered",
            "IA38 result list with multiple rows selected before mass change",
            "Mass change dialog (new value) and success / change log",
            "IA03/IA13 proof that header or operation field was updated",
        ],
    )

    add_test_case(
        doc,
        "TC-17-02",
        "End-of-Use date for equipment and functional locations",
        "Verify End-of-Use date can be maintained on technical objects and triggers configured warning/error during order or notification processing.",
        "Equipment (IE01/IE02) and Functional Location (IL01/IL02); customizing for message type (warning/error) known or documented by consultant.",
        [
            (
                "Open equipment in IE02. Locate End-of-Use / End of Usage date field (lifecycle data).",
                "Field is available and editable.",
            ),
            (
                "Enter an End-of-Use date in the past or near-term future. Save.",
                "Equipment saved successfully with End-of-Use date.",
            ),
            (
                "Repeat for a functional location in IL02.",
                "Functional location saved with End-of-Use date.",
            ),
            (
                "Create or change a maintenance order (IW31/IW32) for the equipment with End-of-Use date.",
                "System issues configured warning or error according to customizing.",
            ),
            (
                "Create a notification (IW21/IW22) for the same object.",
                "Warning/error appears consistently during notification processing.",
            ),
            (
                "Document message ID/number and behaviour (warn vs. hard stop).",
                "Evidence of governance behaviour captured.",
            ),
        ],
        "End-of-Use dates are stored on EQ/FL; order and notification processing respect configured messages, preventing or warning against obsolete asset usage.",
        [
            "IE02 equipment screen showing End-of-Use date maintained",
            "IL02 functional location screen showing End-of-Use date",
            "IW31/IW32 message (warning or error) when using object past End-of-Use",
            "IW21/IW22 message for notification on same object",
        ],
    )

    doc.add_page_break()

    # ---- LOG_EAM_CI_10 ----
    add_heading_styled(doc, "3. LOG_EAM_CI_10 — Preventive Maintenance Planning Enhancements", level=1)
    add_para(
        doc,
        "Business Value: Improves preventive maintenance planning visibility, simplifies plan creation from references, "
        "and streamlines measurement recording during order confirmation.",
        size=10,
        italic=True,
    )

    add_test_case(
        doc,
        "TC-10-01",
        "Display maintenance plan cycle information (IP17 / IP18)",
        "Verify cycle information is visible within maintenance items in IP17/IP18.",
        "Existing maintenance plan with cycles and items; access to IP17 (Change) / IP18 (Display).",
        [
            ("Enter IP18 (or IP17). Select an existing maintenance plan and display items.", "Plan items list opens."),
            (
                "Locate cycle information columns / details on the maintenance item (cycle, unit, offset, package as applicable).",
                "Cycle data is displayed without navigating away to strategy details only.",
            ),
            (
                "Compare displayed cycle info with the strategy/plan header (IP03/IP13).",
                "Values match; transparency for planners confirmed.",
            ),
        ],
        "Cycle information is visible on maintenance items in IP17/IP18, improving schedule review.",
        [
            "IP18/IP17 item overview showing cycle information columns",
            "IP03/IP13 reference showing matching cycle/strategy data",
        ],
    )

    add_test_case(
        doc,
        "TC-10-02",
        "Copy maintenance plans from reference plans",
        "Verify a new maintenance plan can be created by copying an existing reference plan.",
        "At least one complete reference maintenance plan (items, cycles, objects).",
        [
            (
                "Start creation of a maintenance plan (IP01 / IP41 / IP42 as applicable) and choose Copy from reference / template option.",
                "Reference plan selection dialog appears.",
            ),
            (
                "Select the reference plan. Review which data is proposed (header, items, cycles, object lists).",
                "Data is pre-populated from the reference.",
            ),
            (
                "Adjust plant/object/description as required and save the new plan.",
                "New plan number created; structure consistent with reference.",
            ),
            (
                "Display new plan in IP03 and compare key sections to the reference.",
                "Standardization achieved; differences only where intentionally changed.",
            ),
        ],
        "New plan is created efficiently from reference with consistent structure.",
        [
            "Copy-from-reference selection screen",
            "New plan after save (IP03 overview)",
            "Side-by-side evidence of inherited items/cycles (optional second shot)",
        ],
    )

    add_test_case(
        doc,
        "TC-10-03",
        "Collective entry of measurement documents during confirmation",
        "Verify multiple measurement readings can be entered collectively during order confirmation.",
        "Order with operations linked to measuring points/counters; measuring points ready for entry.",
        [
            (
                "Open order confirmation (IW41 / IW42 / IW44 as used in project).",
                "Confirmation screen opens for the order/operation.",
            ),
            (
                "Navigate to collective / multiple measurement document entry for the confirmation.",
                "List of measuring points / counters related to the order is proposed.",
            ),
            (
                "Enter several measurement readings in one go. Save confirmation.",
                "Confirmation posts; measurement documents created.",
            ),
            (
                "Display measurement documents (IK13 / IK17) for the technical object.",
                "All entered readings exist with correct values, date/time, and document numbers.",
            ),
        ],
        "Multiple measurements are recorded in one confirmation step; documents are complete and linked.",
        [
            "Confirmation screen with collective measurement entry filled",
            "Success message after save",
            "IK13/IK17 list of created measurement documents",
        ],
    )

    doc.add_page_break()

    # ---- LOG_EAM_CI_3 ----
    add_heading_styled(doc, "4. LOG_EAM_CI_3 — Inspection, Planning Control & Governance", level=1)
    add_para(
        doc,
        "Business Value: Supports advanced inspection processes, planning flexibility, governance, and operational control "
        "for maintenance execution (including WCM enhancements).",
        size=10,
        italic=True,
    )

    add_test_case(
        doc,
        "TC-03-01",
        "Inspection rounds — FL/equipment & measuring points at operation level",
        "Verify functional locations/equipment and measuring points/counters can be assigned at operation level in task lists and orders, with measurement proposal on confirmation.",
        "Task list and/or order; measuring points on the technical objects.",
        [
            (
                "Open task list (IA02/IA05). Select an operation. Assign additional technical objects (FL/equipment) at operation level for inspection round.",
                "Objects appear assigned to the operation.",
            ),
            (
                "Assign measuring points / counters to the operation / objects as supported.",
                "Measuring points are linked for the inspection route.",
            ),
            (
                "Create or update a maintenance order from the task list (IW31) and check operation-level object assignments.",
                "Assignments copied/available on the order operation.",
            ),
            (
                "Perform confirmation; verify automated proposal of measurement readings.",
                "Measuring points proposed; readings can be entered efficiently.",
            ),
        ],
        "Inspection round structure works at operation level; measurement proposal supports condition-based processes.",
        [
            "Task list operation with assigned FL/equipment",
            "Measuring point assignment on operation / object",
            "Order operation reflecting inspection objects",
            "Confirmation with proposed measurement readings",
        ],
    )

    add_test_case(
        doc,
        "TC-03-02",
        "Manual requirement dates for components",
        "Verify component requirement dates can be set manually and are protected during rescheduling.",
        "Maintenance order with components (IW31/IW32).",
        [
            (
                "Open order components tab. Enter or change Requirement Date manually for one or more components.",
                "Manual date accepted and stored.",
            ),
            (
                "Note the date(s). Trigger order rescheduling / date shift on header or operations.",
                "Rescheduling runs.",
            ),
            (
                "Re-check component requirement dates.",
                "Manually entered dates remain unchanged (protected).",
            ),
        ],
        "Manual requirement dates are retained after rescheduling, improving material planning accuracy.",
        [
            "Components tab with manual requirement date entered",
            "Order after rescheduling showing protected requirement date",
        ],
    )

    add_test_case(
        doc,
        "TC-03-03",
        "Maintenance orders from plans not released automatically",
        "Verify orders generated from maintenance plans can remain unreleased for review/approval.",
        "Maintenance plan scheduling (IP10/IP30); customizing for automatic release deactivated/controlled as per BF.",
        [
            (
                "Schedule / call the maintenance plan so that an order is generated (IP10 or IP30).",
                "Order created from the plan call.",
            ),
            (
                "Display the new order (IW33). Check system/user status.",
                "Order is created but NOT automatically released (e.g. CRTD without REL).",
            ),
            (
                "Release the order manually (IW32) after review.",
                "Manual release succeeds; control over execution confirmed.",
            ),
        ],
        "Plan-generated orders stay unreleased until planner action, enabling workload and approval control.",
        [
            "IP10/IP30 scheduling/call result showing new order",
            "IW33 status screen — order not released",
            "IW32 after manual release (optional)",
        ],
    )

    add_test_case(
        doc,
        "TC-03-04",
        "Action log for task lists",
        "Verify task list changes are recorded in an action log for auditability.",
        "Existing task list; change authorization.",
        [
            (
                "Display task list (IA03) and open Action Log / Change documents (as provided by BF).",
                "Log view available.",
            ),
            (
                "Change the task list (IA02) — e.g. operation text, work center, or control key. Save.",
                "Change saved.",
            ),
            (
                "Re-open Action Log and locate the new entries (user, date/time, field, old/new value).",
                "Complete change history visible.",
            ),
        ],
        "Full audit trail of task list changes is available.",
        [
            "IA02 change being saved",
            "Action log showing before/after values for the change",
        ],
    )

    add_test_case(
        doc,
        "TC-03-05",
        "Work Clearance Management — Lineups & Verification Lists",
        "Verify Lineups and Verification Lists support formal operational checks before maintenance.",
        "WCM active; technical object and WCM-relevant order/permit scenario available. Skip as N/A if WCM not used in landscape.",
        [
            (
                "Create or open a WCM-relevant maintenance order / work clearance document.",
                "WCM objects accessible.",
            ),
            (
                "Create or display a Lineup for the technical object / operational condition.",
                "Lineup lists required operational states/checks.",
            ),
            (
                "Process a Verification List confirming objects are in correct condition before work.",
                "Verification recorded; maintenance can proceed per process.",
            ),
        ],
        "Lineups and Verification Lists enforce formal checks prior to maintenance activities.",
        [
            "WCM Lineup screen",
            "Verification List completed / status",
        ],
    )

    doc.add_page_break()

    # ---- LOG_EAM_CI_6 ----
    add_heading_styled(doc, "5. LOG_EAM_CI_6 — Planning Flexibility, Documents & Costs", level=1)
    add_para(
        doc,
        "Business Value: Improves maintenance planning flexibility (call horizon in days), order document management, "
        "cost visibility, and process transparency.",
        size=10,
        italic=True,
    )

    add_test_case(
        doc,
        "TC-06-01",
        "Call horizon in calendar days / working days",
        "Verify call horizon can be defined in calendar or working days (not only percentage).",
        "Maintenance plan; factory calendar assigned to planning plant / work center.",
        [
            (
                "Open maintenance plan (IP02). Locate Call Horizon settings.",
                "Options for percentage and days (calendar/working) are available.",
            ),
            (
                "Maintain call horizon in calendar days (or working days). Save.",
                "Value stored.",
            ),
            (
                "Run scheduling (IP10) around the horizon and observe call creation behaviour vs. holidays/weekend if working days used.",
                "Calls align with day-based horizon and factory calendar where applicable.",
            ),
        ],
        "Call horizon in days works intuitively and respects calendar settings.",
        [
            "IP02 call horizon maintained in days",
            "IP10 scheduling result demonstrating call timing",
        ],
    )

    add_test_case(
        doc,
        "TC-06-02",
        "Enhanced document flow (RFQ, SES, invoices)",
        "Verify additional procurement/financial documents appear in the maintenance order document flow.",
        "Order with external service/purchase process producing RFQ, Service Entry Sheet, and/or invoice (or existing historical order).",
        [
            (
                "Open maintenance order (IW33). Open Document Flow.",
                "Document flow displays linked documents.",
            ),
            (
                "Identify RFQ, Service Entry Sheet, and/or Invoice documents in the flow (as applicable to the scenario).",
                "Additional document types are visible beyond classic PO/confirmation links.",
            ),
            (
                "Navigate from the order into one of these documents and back.",
                "Navigation works; end-to-end visibility confirmed.",
            ),
        ],
        "Document flow shows procurement/financial documents for better oversight.",
        [
            "IW33 Document Flow including RFQ / SES / Invoice (as available)",
            "Drill-down into one linked document",
        ],
    )

    add_test_case(
        doc,
        "TC-06-03",
        "Document management in maintenance orders",
        "Verify documents can be created/assigned at order and operation level.",
        "DMS configured; document types allowed for PM order.",
        [
            (
                "In IW32, open Document / DMS assignment at order header level. Assign an existing document or create new.",
                "Document linked to order.",
            ),
            (
                "Select an operation and assign/create a document at operation level.",
                "Document linked to operation.",
            ),
            (
                "Display order (IW33) and verify both links; open one document.",
                "Relationships visible and documents accessible.",
            ),
        ],
        "DMS integration works at header and operation level.",
        [
            "Order header document assignment",
            "Operation-level document assignment",
            "IW33 showing document links",
        ],
    )

    add_test_case(
        doc,
        "TC-06-04",
        "Cost visibility — estimated, planned, actual",
        "Verify estimated, planned, and actual costs are accessible within the maintenance order.",
        "Order with planned costs and (ideally) posted actuals/confirmations.",
        [
            (
                "Open order IW33. Navigate to Costs / Cost overview (estimated / planned / actual).",
                "Cost views available on the order.",
            ),
            (
                "Compare estimated vs planned vs actual figures; note currency and totals.",
                "Figures display meaningfully for budget control.",
            ),
        ],
        "Cost information is visible directly in the order for financial transparency.",
        [
            "Order cost overview showing estimated / planned / actual",
        ],
    )

    doc.add_page_break()

    # ---- LOG_EAM_CI_8 ----
    add_heading_styled(doc, "6. LOG_EAM_CI_8 — Planner Productivity & Readiness", level=1)
    add_para(
        doc,
        "Business Value: Improves planning efficiency, material readiness, reporting, and user productivity.",
        size=10,
        italic=True,
    )

    add_test_case(
        doc,
        "TC-08-01",
        "Material availability check in IW38",
        "Verify material availability check can be executed from the PM order worklist (IW38).",
        "Several orders with components; some potentially short on stock for a clear result.",
        [
            (
                "Enter IW38. Select a set of orders with components. Execute list.",
                "Order worklist displayed.",
            ),
            (
                "Select one or more orders. Execute Material Availability Check from the list (menu/button as provided).",
                "Availability check runs for selected orders.",
            ),
            (
                "Review results — missing parts / available indicators.",
                "Shortages identified early without opening each order individually.",
            ),
        ],
        "Planners can check material readiness directly from IW38.",
        [
            "IW38 worklist with orders selected",
            "Availability check result / missing parts overview",
        ],
    )

    add_test_case(
        doc,
        "TC-08-02",
        "Maintenance plan call information in order lists",
        "Verify call number, call status, completion date, call date, and planned date appear in order/operation lists.",
        "Orders generated from maintenance plans; IW38/IW37N or equivalent list.",
        [
            (
                "Open IW38 (and/or operation list). Adjust layout to show maintenance plan call fields "
                "(Call number, Call status, Completion date, Call date, Planned date).",
                "Columns available for selection in layout.",
            ),
            (
                "Execute for plan-generated orders and review call information.",
                "Call monitoring data visible in the list for compliance/audit.",
            ),
        ],
        "Plan call attributes are visible in order lists.",
        [
            "IW38 layout field selection including call fields",
            "Order list displaying call number/status/dates",
        ],
    )

    add_test_case(
        doc,
        "TC-08-03",
        "Display of vendor, material group and cost element descriptions",
        "Verify meaningful descriptions appear beside technical codes.",
        "Order or list containing vendor, material group, and/or cost element codes.",
        [
            (
                "Open a relevant PM screen/list where vendor, material group, or cost element is shown.",
                "Codes visible.",
            ),
            (
                "Confirm description texts are displayed next to the codes (not codes only).",
                "Usability improved; interpretation effort reduced.",
            ),
        ],
        "Descriptions accompany codes for faster decision-making.",
        [
            "Screen/list showing code + description for vendor / material group / cost element",
        ],
    )

    add_test_case(
        doc,
        "TC-08-04",
        "Enhanced measurement document visibility from EQ / FL",
        "Verify measurement documents can be reviewed from equipment and functional location transactions.",
        "Equipment/FL with existing measurement documents.",
        [
            (
                "Open IE03 (equipment). Navigate to measurement documents / related documents.",
                "Measurement documents listed for the equipment.",
            ),
            (
                "Open IL03 (functional location) and repeat.",
                "Measurement documents accessible from FL as well.",
            ),
            (
                "Open one document and verify detail.",
                "Faster condition analysis confirmed.",
            ),
        ],
        "Measurement history is reachable directly from technical object display.",
        [
            "IE03 navigation to measurement documents",
            "IL03 measurement document list",
        ],
    )

    doc.add_page_break()

    # ---- LOG_EAM_CI_20 ----
    add_heading_styled(doc, "7. LOG_EAM_CI_20 — Follow-On Notifications", level=1)
    add_para(
        doc,
        "Business Value: Improves maintenance history tracking and issue lifecycle management by creating "
        "follow-on notifications from maintenance orders with automatic object copy and document flow.",
        size=10,
        italic=True,
    )

    add_test_case(
        doc,
        "TC-20-01",
        "Create follow-on notification from maintenance order",
        "Verify a notification can be created from an existing order with technical object copied and document flow established.",
        "Existing maintenance order with technical object assigned.",
        [
            (
                "Open maintenance order in IW32/IW33. Choose Create follow-on notification (or equivalent menu path).",
                "Notification creation started with reference to the order.",
            ),
            (
                "Verify technical object (and key reference data) is copied automatically. Complete mandatory notification fields. Save.",
                "New notification number created.",
            ),
            (
                "Open Document Flow on the order and on the notification.",
                "Relationship between order and follow-on notification is visible.",
            ),
            (
                "Display notification (IW23) and confirm object/history linkage.",
                "Traceability and process continuity confirmed.",
            ),
        ],
        "Follow-on notification is created with object copy and clear document flow for audit trail.",
        [
            "IW32/IW33 — create follow-on notification action",
            "Notification create screen with copied technical object",
            "Document flow showing order ↔ notification relationship",
            "IW23 follow-on notification overview",
        ],
    )

    doc.add_page_break()

    # ========== SUMMARY ==========
    add_heading_styled(doc, "8. Test Execution Summary", level=1)
    add_para(doc, "Complete after all test cases. Enter counts and overall verdict.", size=10, italic=True)

    summary = doc.add_table(rows=6, cols=2)
    summary_rows = [
        ("Total test cases", "19"),
        ("Passed", "________"),
        ("Failed", "________"),
        ("Blocked", "________"),
        ("N/A", "________"),
        ("Overall result", "☐ Passed   ☐ Passed with observations   ☐ Failed"),
    ]
    for i, (a, b) in enumerate(summary_rows):
        c0, c1 = summary.rows[i].cells
        c0.text = ""
        c1.text = ""
        r0 = c0.paragraphs[0].add_run(a)
        set_run_font(r0, size=10, bold=True, color=NAVY)
        shade_cell(c0, "E7EEF5")
        r1 = c1.paragraphs[0].add_run(b)
        set_run_font(r1, size=10)

    add_heading_styled(doc, "8.1 Defects / Observations Log", level=2)
    defect = doc.add_table(rows=6, cols=5)
    dheaders = ["ID", "Test Case", "Description", "Severity (H/M/L)", "Status"]
    for i, h in enumerate(dheaders):
        cell = defect.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(cell, "1F4E79")
    for r in range(1, 6):
        for c in range(5):
            cell = defect.rows[r].cells[c]
            cell.text = ""
            run = cell.paragraphs[0].add_run(" ")
            set_run_font(run, size=9)
            set_cell_borders(cell, "BFBFBF", "4")

    add_heading_styled(doc, "8.2 Sign-Off", level=2)
    sign = doc.add_table(rows=4, cols=4)
    sheaders = ["Role", "Name", "Signature", "Date"]
    for i, h in enumerate(sheaders):
        cell = sign.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(cell, "0B2E4A")
    for r, role in enumerate(["Tester", "Test Lead / Coordinator", "Business Owner (PM/EAM)"], start=1):
        for c in range(4):
            cell = sign.rows[r].cells[c]
            cell.text = ""
            if c == 0:
                run = cell.paragraphs[0].add_run(role)
                set_run_font(run, size=9, bold=True)
            else:
                run = cell.paragraphs[0].add_run(" ")
                set_run_font(run, size=9)
            set_cell_borders(cell, "BFBFBF", "4")

    doc.add_paragraph()
    add_para(
        doc,
        "Appendix note: Attach additional screenshots, transport lists (SFW5 activation proof), or customizing "
        "references behind this report if required by your project PMO / Quality gate.",
        size=9,
        italic=True,
        color=GRAY,
    )

    out = "/workspace/SAP_EAM_Business_Function_Test_Report_LOG_EAM_CI.docx"
    doc.save(out)
    print(f"Wrote {out}")
    return out


if __name__ == "__main__":
    build()
