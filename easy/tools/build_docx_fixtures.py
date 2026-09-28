"""Create ten short, realistic, renderable business DOCX source documents."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn


PACK = Path(__file__).resolve().parents[1]
OUT = PACK / "fixtures/docx"
OUT.mkdir(parents=True, exist_ok=True)

DOCS = [
    (41, "Retail Monthly Close Memo", "Commercial Operations | March 2010 working copy",
     "The retail team uses this memo to sign off the three-month close before the management meeting. Gross sales include positive invoice lines; refunds reflect cancelled invoice lines. The table below is a review extract, not a replacement for the transaction workbook.",
     "Finance will confirm the refund classification before the memo is circulated. The January variance remains open for review, while the December total has already been reconciled.",
     ["Month", "Gross sales (GBP)", "Net sales"], [["2009-12", "12,614.55", "12,289.15"], ["2010-01", "10,955.11", "10,813.28"], ["2010-02", "8,003.21", "7,687.48"]],
     "Owner: Retail finance analyst. Next step: check cancellation lines and circulate the signed totals by Friday."),
    (42, "Procurement Renewal Memo", "Procurement Office | 18 September 2026",
     "This memo tracks the contracts scheduled for committee review. Contract IDs, not supplier display names, are the control keys. The working status column records the latest approval position available to the procurement office.",
     "Legal and the service owners will confirm the final dates before any notices go to suppliers. Draft dates in the negotiation folder are not approved contract terms.",
     ["Contract ID", "Current status", "Expiry date"], [["C-0042", "Approved", "2027-06-30"], ["C-0108", "Under review", "2026-12-31"], ["C-0211", "Active", "2027-03-31"]],
     "Owner: Procurement coordinator. Next step: file the signed approval note against each affected contract."),
    (43, "Education Program Snapshot", "Program Evaluation | 2025 data snapshot",
     "The team uses institution-level completion data as context for annual planning. The figures describe institutions, not the effect of this program on individual students. Only results from the stated observation window should be compared.",
     "The institution names and metric labels are training context, not a current performance release. Suppressed or unavailable values must remain distinct from a numeric zero.",
     ["Institution", "Measure", "Completion rate"], [["Alabama A & M University", "C150_4", "28.74%"], ["University of Alabama at Birmingham", "C150_4", "62.60%"], ["Gadsden State Community College", "C150_4", "Not available"]],
     "Owner: Evaluation lead. Next step: add source dates to the signed appendix before external use."),
    (44, "Facility Inspection SOP", "Facilities Team | September 2026",
     "The inspection team records site observations, confirms the affected area, and routes non-urgent follow-up through the service desk. These internal review triggers do not substitute for a formal regulatory determination.",
     "When a reading requires confirmation, the inspector records the instrument, time, and location before asking a supervisor for a second review. Safety emergencies follow the separate duty protocol.",
     ["Observation", "Review trigger", "First step"], [["Air quality reading", "Above local review threshold", "Repeat measurement"], ["Water leak", "Active flow near equipment", "Isolate area"], ["Lighting outage", "Public route affected", "Log work order"]],
     "Owner: Facilities supervisor. Next step: review this SOP with all new inspectors at induction."),
    (45, "Flight Service Incident Memo", "Service Quality Team | Illustrative 2013-style review",
     "This training memo uses an illustrative flight extract to practice incident classification. It does not represent a carrier's internal incident record. A cancelled flight is reviewed separately from a completed flight with an arrival delay.",
     "The team uses a fifteen-minute arrival-delay boundary for this exercise. The analyst should retain the source row and review decision together so another reviewer can reproduce the classification.",
     ["Flight", "Arrival delay", "Review status"], [["UA 783", "15 min", "Late"], ["DL 410", "14 min", "On time"], ["AA 271", "Cancelled", "Cancelled"]],
     "Owner: Service quality analyst. Next step: resolve any disputed classifications before the workshop."),
    (46, "Energy Use Planning Note", "Project Office | 2026 planning cycle",
     "The project office estimates site electricity use for the coming year. Published state electricity sales provide background only; they are not project meter readings. The estimate below uses internal load assumptions that facilities will recheck at design sign-off.",
     "The working estimate is 420,000 kWh for the main site. Changes to the occupancy plan should flow into the load assumption rather than overwrite published state figures.",
     ["Site", "Estimated use", "Status"], [["Main service centre", "420,000 kWh", "Working estimate"], ["East annex", "95,000 kWh", "Working estimate"]],
     "Owner: Energy planning lead. Next step: compare the estimates with the latest equipment schedule."),
    (47, "Quarterly Finance Review", "Finance Analysis | Q3 2025",
     "The finance team prepared this working review for an internal discussion of quarter-end line items. Figures in the extract must be checked against source filings before use. Management comments are provisional until the controller approves the final narrative.",
     "All figures in the table use USD millions. A value copied from a source record in dollars must be converted before it appears in this summary.",
     ["Metric", "Current quarter", "Review state"], [["Research and development", "2,466", "Checked"], ["Accounts receivable", "5,120", "Pending"], ["Current assets", "19,430", "Checked"]],
     "Owner: Finance analyst. Next step: reconcile the remaining pending metric and circulate the controller's copy."),
    (48, "Development Data Note", "Research Unit | 2024 indicator update",
     "The research unit summarizes annual country indicators for the program team. GDP in current US dollars is a nominal series; it should not be described as real economic growth without a separate price adjustment.",
     "A missing observation is not zero. Analysts should retain the latest year in this snapshot beside each displayed figure so readers do not assume that all countries have the same data coverage.",
     ["Country", "Latest year", "GDP status"], [["Australia", "2024", "Available"], ["Brazil", "2024", "Available"], ["Syria", "2022", "Later years missing"]],
     "Owner: Data editor. Next step: verify publication dates before the appendix is finalized."),
    (49, "Payment Terms Memo", "Contracts Office | September 2026",
     "The contracts office uses this memo to explain the approved payment steps for a new service agreement. The active terms table is the operational reference for invoice review; negotiation drafts remain in the archive.",
     "Accounts payable will check acceptance evidence before releasing payment. Any proposed exception requires a new signed approval and must not be copied from an unsigned draft.",
     ["Term ID", "Approved wording", "Owner"], [["PAY-01", "Payment within 15 calendar days after acceptance", "Accounts payable"], ["PAY-02", "Invoice must cite the purchase order", "Supplier"], ["PAY-03", "Exceptions require written approval", "Contracts office"]],
     "Owner: Contracts manager. Next step: attach the approved schedule to the execution copy."),
    (50, "Service Definition Update", "Community Services | September 2026",
     "The community services team maintains definitions used in quarterly service reporting. Staff must distinguish a registered request from a completed service, because the two counts serve different purposes in the funder report.",
     "The current approved wording is listed below. Proposed changes may be reviewed in the policy meeting but should not enter operational reports before approval.",
     ["Definition", "Approved meaning", "Status"], [["Request received", "A request has been logged", "Current"], ["Service completed", "The agreed service has been delivered", "Current"], ["Follow-up", "The resident has been contacted after delivery", "Current"]],
     "Owner: Policy editor. Next step: circulate the draft to service leads for comments."),
]


for number, title, subtitle, opening, context, header, rows, action in DOCS:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.82)
    section.right_margin = Inches(0.82)
    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)
    styles["Normal"].paragraph_format.space_after = Pt(7)
    styles["Title"].font.name = "Arial"
    styles["Title"].font.size = Pt(22)
    styles["Title"].font.bold = True
    styles["Title"].font.color.rgb = RGBColor(30, 55, 80)
    styles["Title"].paragraph_format.space_after = Pt(7)
    title_border = styles["Title"].element.pPr.find(qn("w:pBdr"))
    if title_border is not None:
        styles["Title"].element.pPr.remove(title_border)
    styles["Heading 1"].font.name = "Arial"
    styles["Heading 1"].font.size = Pt(12)
    styles["Heading 1"].font.bold = True
    styles["Heading 1"].font.color.rgb = RGBColor(30, 55, 80)
    doc.add_paragraph(title, "Title")
    line = doc.add_paragraph(subtitle)
    for run in line.runs:
        run.font.color.rgb = RGBColor(90, 105, 120)
        run.font.size = Pt(9.5)
    doc.add_paragraph(opening)
    doc.add_paragraph("Review context", "Heading 1")
    doc.add_paragraph(context)
    doc.add_paragraph("Working extract", "Heading 1")
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Light Shading Accent 1"
    for cell, text in zip(table.rows[0].cells, header):
        cell.text = text
    for data in rows:
        for cell, text in zip(table.add_row().cells, data):
            cell.text = text
    doc.add_paragraph("Action", "Heading 1")
    doc.add_paragraph(action)
    footer = section.footer.paragraphs[0]
    footer.text = "Internal working copy"
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in footer.runs:
        run.font.name = "Arial"
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(110, 120, 130)
    doc.save(OUT / f"docx_{number:02d}.docx")
    print(number, title)
