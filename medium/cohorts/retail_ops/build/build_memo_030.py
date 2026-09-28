"""Create the five-page operating memo paired with OBM-030's workbook."""

from __future__ import annotations

import json
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
RETAIL = json.loads((ROOT / "source/uci_retail_sample.json").read_text())
GOLD = json.loads((ROOT / "private/gold/OBM-030.json").read_text())


def amount(value):
    return f"£{value:,.2f}"


def set_cell_shading(cell, color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color)
    tc_pr.append(shading)


def set_cell_border(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:color"), "D9D9D9")
        borders.append(element)


def add_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    table.autofit = False
    for i, name in enumerate(headers):
        table.columns[i].width = Inches(widths[i])
        cell = table.rows[0].cells[i]
        cell.text = name
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, "263B56")
        set_cell_border(cell)
        for run in cell.paragraphs[0].runs:
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.bold = True
            run.font.size = Pt(9)
    for row_number, values in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(values):
            cells[i].text = str(value)
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_shading(cells[i], "F3F6F9" if row_number % 2 else "FFFFFF")
            set_cell_border(cells[i])
            for run in cells[i].paragraphs[0].runs:
                run.font.size = Pt(9)
    doc.add_paragraph()
    return table


def paragraph(doc, text, style=None):
    p = doc.add_paragraph(style=style)
    p.add_run(text)
    return p


def page(doc, title):
    doc.add_page_break()
    doc.add_heading(title, level=1)


def month_stats():
    result = []
    for month in ("2009-12", "2010-01", "2010-02", "2010-03"):
        rows = [item for item in RETAIL if item["invoice_date"].startswith(month)]
        gross = sum(item["quantity"] * item["unit_price_gbp"] for item in rows if not item["cancelled"])
        refund = -sum(item["quantity"] * item["unit_price_gbp"] for item in rows if item["cancelled"] and item["quantity"] * item["unit_price_gbp"] < 0)
        result.append((month, round(gross, 2), round(refund, 2)))
    return result


def build(reference):
    document = Document()
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.82)
    section.bottom_margin = Inches(0.82)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)
    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(32, 42, 54)
    normal.paragraph_format.space_after = Pt(7)
    normal.paragraph_format.line_spacing = 1.15
    for style_name, size in (("Title", 19), ("Heading 1", 13), ("Heading 2", 11)):
        style = styles[style_name]
        style.font.name = "Aptos"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.font.bold = style_name != "Title"
        style.paragraph_format.space_after = Pt(9)
        if style_name == "Title":
            # python-docx's bundled Word template adds an accent-coloured rule
            # below Title. The memo uses a restrained black-only heading.
            p_pr = style._element.get_or_add_pPr()
            for border in p_pr.findall(qn("w:pBdr")):
                p_pr.remove(border)

    document.add_paragraph("Retail Monthly Operating Review", style="Title")
    paragraph(document, "To: Retail operations and finance leads    From: Commercial operations    Date: 15 April 2010")
    paragraph(document, "Period covered: December 2009 to March 2010 | Management working copy")
    document.add_heading("Executive summary", level=1)
    paragraph(document, "This memo accompanies the monthly close workbook. The team should use net sales, not gross sales, for the January management summary because negative cancellation lines represent customer refunds. The transaction export is retained as evidence; close formulas are the controlled reporting layer.")
    selected = GOLD["extra_docx"]["expected_amount"] if reference else GOLD["extra_docx"]["old_amount"]
    paragraph(document, f"January 2010 net sales were {selected} after the close review; this amount should agree with the January NetSalesGBP cell in the accompanying workbook.")
    paragraph(document, "The correction affects one management sentence and one workbook formula. It does not authorize edits to invoice values, customer keys, historical periods, or the approved treatment of positive reversal adjustments. Finance should retain both files together so reviewers can trace the reported figure to gross sales and refund deductions.")
    document.add_heading("Decision for the close pack", level=2)
    paragraph(document, "Approve the corrected January net-sales figure for the management pack after confirming that the workbook and this memo agree. If either file is revised later, the owner should repeat the cross-file reconciliation before circulation. This note is limited to the bounded transaction excerpt used in this review; it is not a full-company revenue statement.")
    add_table(document, ["Close item", "Working position", "Owner"], [
        ("January sales formula", "Gross sales less refunds", "Finance analyst"),
        ("Memo headline", "Same net-sales amount as workbook", "Operations lead"),
        ("Source export", "Read-only evidence", "Data steward"),
    ], [1.8, 3.25, 1.45])

    page(document, "Sales and refund movements")
    paragraph(document, "The four-month excerpt contains ordinary sales lines and cancellation-invoice lines. Gross sales sum the ordinary sale lines. Refunds are the absolute value of negative cancellation lines; one positive cancellation adjustment in February is not a customer refund and is excluded from this deduction. This distinction matters because taking the absolute value of every cancellation line would overstate refunds.")
    stats = month_stats()
    add_table(document, ["Month", "Gross sales", "Refund deduction"], [(month, amount(gross), amount(refund)) for month, gross, refund in stats], [1.4, 2.4, 2.7])
    paragraph(document, "The January gross and refund amounts are present separately in Monthly_Close. The corrected formula subtracts the refund column from gross sales. This approach keeps the two building blocks visible and makes a later source correction flow through the net-sales result without manually replacing the output with a typed number.")
    paragraph(document, "Refund values in this management view are positive deductions even though the source cancellation lines carry negative quantities. That sign convention should be kept consistent in charts, period comparisons, and narrative text. A negative refund figure in the report would reverse the intended deduction when the net-sales formula subtracts it.")
    paragraph(document, "The management pack does not combine sales with tax, shipping, or currency conversion. The source prices are in GBP. Any separate revenue recognition or exchange-rate adjustments require their own approved ledger entries and should not be inferred from this workbook.")

    page(document, "Source data and customer operations")
    sale_invoices = len({item["invoice"] for item in RETAIL if not item["cancelled"]})
    cancellation_invoices = len({item["invoice"] for item in RETAIL if item["cancelled"]})
    countries = Counter(item["country"] for item in RETAIL if item["country"])
    paragraph(document, f"The bounded extract contains {len(RETAIL):,} invoice lines, representing {sale_invoices:,} distinct sale invoice numbers and {cancellation_invoices:,} distinct cancellation invoice numbers. Several lines can share an invoice number because each line represents one product entry; a line count should not be described as an order count.")
    paragraph(document, f"The most frequent country label in this extract is {countries.most_common(1)[0][0]}. Country labels, stock codes, descriptions, and prices are retained from the source excerpt. Customer identifiers have been replaced by stable internal keys for this working copy. These keys support within-extract grouping but should not be treated as identities outside the close pack.")
    paragraph(document, "A cancellation invoice is recognized by its source classification and its signed line amount. Analysts should inspect unusual positive amounts rather than forcing all C-prefixed records into the refund deduction. The February positive adjustment is retained in the transaction table so that a future reviewer can understand why cancellation-invoice totals and refund deductions differ.")
    add_table(document, ["Data element", "Use in the close", "Do not infer"], [
        ("Invoice", "Group product lines into source invoices", "One line equals one order"),
        ("Quantity and unit price", "Calculate signed line amount", "Every cancellation is a refund"),
        ("Customer key", "Within-extract continuity", "Real customer identity"),
        ("Country", "Source classification", "Company-wide market share"),
    ], [1.65, 2.85, 2.0])

    page(document, "Control review and exceptions")
    paragraph(document, "The close pack has two reconciliation points: the workbook must compute January net sales from gross sales and refunds, and the executive-summary sentence must cite that same result. The review is complete only when both checks pass. A visually plausible number in either file is not enough if the two files disagree.")
    add_table(document, ["Control", "Evidence", "Review action"], [
        ("Source integrity", "Transactions sheet", "Compare invoice-line values to frozen extract"),
        ("Refund definition", "Rules and signed source amounts", "Exclude positive reversal adjustment"),
        ("January formula", "Monthly_Close NetSalesGBP", "Keep live gross-minus-refund formula"),
        ("Narrative tie-out", "Executive summary", "Match the recalculated January value"),
        ("Other-period hold", "December, February, March rows", "Leave existing close rows unchanged"),
    ], [1.5, 2.5, 2.5])
    paragraph(document, "A reviewer should not replace the January result with a hard-coded amount. The source export may be corrected in a later close cycle; keeping the workbook formula preserves a transparent dependency on the gross and refund columns. If the January transaction extract changes, rerun the reconciliation and issue a new version of both files.")
    paragraph(document, "No other management interpretation is being changed here. The return-sign issue, source-row classification, and positive adjustment are documented to explain the close logic, not to authorize a broader rewrite of the memo or transaction data.")

    page(document, "Follow-up and definitions")
    paragraph(document, "After the corrected close pack is accepted, finance should archive the workbook and memo as one versioned pair. Operations should use the paired files for discussion; copying only the summary number into a separate deck would remove the visible link to the source and refund rule.")
    add_table(document, ["Action", "Responsible role", "Evidence retained"], [
        ("Confirm January tie-out", "Finance analyst", "Workbook formula and memo sentence"),
        ("Review exception treatment", "Data steward", "Positive reversal source line"),
        ("Publish paired close pack", "Operations lead", "Versioned workbook and memo"),
    ], [2.45, 1.7, 2.35])
    document.add_heading("Working definitions", level=2)
    paragraph(document, "Gross sales are the signed line amounts of ordinary sale invoices in the bounded extract. Refund deductions are the absolute value of negative cancellation lines. Net sales are gross sales less those refund deductions. A positive cancellation adjustment is retained as source evidence but is not included in the refund deduction.")
    paragraph(document, "The source of transaction records is the UCI Online Retail II dataset (Chen, 2012, DOI 10.24432/C5CG6D), used under CC BY 4.0. This memo is a management overlay created for the review; its roles, controls, and decisions do not claim to be those of the original retailer.")
    paragraph(document, "The information is scoped to the four-month excerpt. It is suitable for checking consistency between the close workbook and this memo, but it should not be cited as a complete audited financial statement or a representation of every customer transaction in the source archive.")

    output = ROOT / ("private/reference/OBM-030" if reference else "tasks/OBM-030/input") / "operating_memo.docx"
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    print(output)


if __name__ == "__main__":
    build(False)
    build(True)
