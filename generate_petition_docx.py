#!/usr/bin/env python3
"""
Generate a Word document (.docx) from the R4U v. Dorn & Horn Original Petition text.
Uses python-docx to produce a professionally formatted legal document.
"""

from docx import Document
from docx.shared import Pt, Inches, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

OUTPUT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "R4U_v_Dorn_Horn_Original_Petition.docx")


def set_default_font(doc, name="Times New Roman", size=12):
    """Set the default font for the document."""
    style = doc.styles["Normal"]
    font = style.font
    font.name = name
    font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{name}" w:hAnsi="{name}" w:eastAsia="{name}" w:cs="{name}"/>')
        rpr.append(rFonts)
    else:
        rFonts.set(qn("w:ascii"), name)
        rFonts.set(qn("w:hAnsi"), name)
        rFonts.set(qn("w:eastAsia"), name)
        rFonts.set(qn("w:cs"), name)

    # Set default paragraph format
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def set_margins(doc, margin=1.0):
    """Set 1-inch margins all around."""
    for section in doc.sections:
        section.top_margin = Inches(margin)
        section.bottom_margin = Inches(margin)
        section.left_margin = Inches(margin)
        section.right_margin = Inches(margin)


def add_run(paragraph, text, bold=False, underline=False, size=None, font_name="Times New Roman"):
    """Add a run to a paragraph with formatting."""
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.bold = bold
    run.font.underline = underline
    if size:
        run.font.size = Pt(size)
    else:
        run.font.size = Pt(12)
    # Ensure Times New Roman on the run level too
    rpr = run._element.get_or_add_rPr()
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>')
        rpr.append(rFonts)
    return run


def set_paragraph_format(paragraph, alignment=None, first_line_indent=None,
                         left_indent=None, space_before=None, space_after=None,
                         line_spacing=1.5):
    """Set paragraph formatting."""
    pf = paragraph.paragraph_format
    if alignment is not None:
        pf.alignment = alignment
    if first_line_indent is not None:
        pf.first_line_indent = first_line_indent
    if left_indent is not None:
        pf.left_indent = left_indent
    if space_before is not None:
        pf.space_before = space_before
    if space_after is not None:
        pf.space_after = space_after
    pf.line_spacing = line_spacing


def add_centered_bold(doc, text, size=12, space_before=Pt(12), space_after=Pt(6)):
    """Add a centered, bold paragraph."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=space_before, space_after=space_after)
    add_run(p, text, bold=True, size=size)
    return p


def add_numbered_para(doc, number, text, space_before=Pt(6), space_after=Pt(6)):
    """Add a numbered paragraph with 0.5-inch first-line indent."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=Inches(0.5),
                         space_before=space_before, space_after=space_after)
    add_run(p, f"{number}.   {text}")
    return p


def add_subparagraph(doc, text, left_indent=Inches(1.0), space_before=Pt(3), space_after=Pt(3)):
    """Add a subparagraph at 1.0-inch left indent."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         left_indent=left_indent,
                         space_before=space_before, space_after=space_after)
    add_run(p, text)
    return p


def add_sub_subparagraph(doc, text, left_indent=Inches(1.5), space_before=Pt(3), space_after=Pt(3)):
    """Add a sub-subparagraph at 1.5-inch left indent."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         left_indent=left_indent,
                         space_before=space_before, space_after=space_after)
    add_run(p, text)
    return p


def add_blank_line(doc):
    """Add a blank paragraph."""
    p = doc.add_paragraph()
    set_paragraph_format(p, space_before=Pt(0), space_after=Pt(0))
    return p


def add_right_aligned(doc, text, bold=False, left_indent=None):
    """Add a right-aligned paragraph."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                         space_before=Pt(0), space_after=Pt(0))
    if left_indent:
        p.paragraph_format.left_indent = left_indent
    add_run(p, text, bold=bold)
    return p


def add_signature_line(doc, text, left_indent=Inches(3.5)):
    """Add a line in the signature block, left-indented to appear right-aligned."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         left_indent=left_indent,
                         space_before=Pt(0), space_after=Pt(0))
    add_run(p, text)
    return p


def build_caption_table(doc):
    """Build the caption table at the top of the petition."""
    # Create a 3-column table: left (parties), center (section signs), right (court info)
    table = doc.add_table(rows=11, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Set column widths
    for row in table.rows:
        row.cells[0].width = Inches(3.0)
        row.cells[1].width = Inches(0.5)
        row.cells[2].width = Inches(3.0)

    # Remove table borders by setting them to none
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    def set_cell(row_idx, col_idx, text, bold=False, alignment=None):
        cell = table.rows[row_idx].cells[col_idx]
        # Clear default paragraph
        if cell.paragraphs:
            p = cell.paragraphs[0]
        else:
            p = cell.add_paragraph()
        p.text = ""
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.font.bold = bold
        rpr = run._element.get_or_add_rPr()
        rFonts = rpr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>')
            rpr.append(rFonts)
        if alignment is not None:
            p.alignment = alignment
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0

    # Row 0: R4U VENTURES, LLC, | ) | IN THE COUNTY COURT
    set_cell(0, 0, "R4U VENTURES, LLC,")
    set_cell(0, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(0, 2, "IN THE COUNTY COURT")

    # Row 1: (blank) | ) | (blank)
    set_cell(1, 0, "")
    set_cell(1, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(1, 2, "")

    # Row 2: Plaintiff, | ) | (blank)
    set_cell(2, 0, "          Plaintiff,")
    set_cell(2, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(2, 2, "")

    # Row 3: (blank) | ) | AT LAW NO. ___
    set_cell(3, 0, "")
    set_cell(3, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(3, 2, "AT LAW NO. ___")

    # Row 4: v. | ) | (blank)
    set_cell(4, 0, "v.")
    set_cell(4, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(4, 2, "")

    # Row 5: (blank) | ) | (blank)
    set_cell(5, 0, "")
    set_cell(5, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(5, 2, "")

    # Row 6: BRIAN DORN and TRAVIS HORN, | ) | HUNT COUNTY, TEXAS
    set_cell(6, 0, "BRIAN DORN and TRAVIS HORN,")
    set_cell(6, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(6, 2, "HUNT COUNTY, TEXAS")

    # Row 7: (blank) | ) | (blank)
    set_cell(7, 0, "")
    set_cell(7, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(7, 2, "")

    # Row 8: Defendants. | ) | (blank)
    set_cell(8, 0, "          Defendants.")
    set_cell(8, 1, "§", alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(8, 2, "")

    # Rows 9-10: empty (for spacing)
    for i in [9, 10]:
        set_cell(i, 0, "")
        set_cell(i, 1, "", alignment=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(i, 2, "")

    return table


def add_cause_number(doc):
    """Add the cause number line centered at top."""
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(0), space_after=Pt(12))
    add_run(p, "CAUSE NO. _______________", bold=True)
    return p


def add_damage_block(doc, lines, left_indent=Inches(1.0)):
    """Add the damage calculation block with consistent indentation."""
    for line in lines:
        p = doc.add_paragraph()
        set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                             left_indent=left_indent,
                             space_before=Pt(0), space_after=Pt(0))
        add_run(p, line)


def main():
    doc = Document()

    # Setup
    set_default_font(doc)
    set_margins(doc)

    # =========================================================================
    # CAUSE NUMBER
    # =========================================================================
    add_cause_number(doc)

    # =========================================================================
    # CAPTION TABLE
    # =========================================================================
    build_caption_table(doc)

    add_blank_line(doc)

    # =========================================================================
    # TITLE: PLAINTIFF'S ORIGINAL PETITION
    # =========================================================================
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(12), space_after=Pt(12))
    add_run(p, "PLAINTIFF'S ORIGINAL PETITION", bold=True, underline=True, size=14)

    # =========================================================================
    # TO THE HONORABLE COURT
    # =========================================================================
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p, "TO THE HONORABLE COURT:")

    # Introductory paragraph
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=Inches(0.5),
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p, 'Plaintiff R4U Ventures, LLC ("Plaintiff" or "Landlord") files this Original '
               'Petition against Defendants Brian Dorn and Travis Horn ("Defendants" or '
               '"Tenants"), jointly and severally, and respectfully shows the Court as follows:')

    add_blank_line(doc)

    # =========================================================================
    # I. DISCOVERY LEVEL
    # =========================================================================
    add_centered_bold(doc, "I. DISCOVERY LEVEL", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 1,
        "Plaintiff intends to conduct discovery under Level 2 of Rule 190.3 of "
        "the Texas Rules of Civil Procedure.")

    add_blank_line(doc)

    # =========================================================================
    # II. PARTIES AND SERVICE
    # =========================================================================
    add_centered_bold(doc, "II. PARTIES AND SERVICE", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 2,
        "Plaintiff R4U Ventures, LLC is a Texas limited liability company and "
        "the owner and landlord of the real property at issue.  Plaintiff may be served "
        "through its attorney of record.")

    add_numbered_para(doc, 3,
        "Defendant Brian Dorn is an individual who may be served with process at "
        "his last known address or wherever he may be found.")

    add_numbered_para(doc, 4,
        "Defendant Travis Horn is an individual who may be served with process "
        "at his last known address or wherever he may be found.")

    add_numbered_para(doc, 5,
        "Defendants are jointly and severally liable for all obligations under "
        "the Lease as provided by Paragraph 33.C of the Lease.")

    add_blank_line(doc)

    # =========================================================================
    # III. JURISDICTION AND VENUE
    # =========================================================================
    add_centered_bold(doc, "III. JURISDICTION AND VENUE", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 6,
        "This Court has subject-matter jurisdiction over this action because the "
        "amount in controversy exceeds $500.00 and is within the jurisdictional limits of "
        "the county court at law.")

    add_numbered_para(doc, 7,
        "Venue is mandatory in Hunt County, Texas, under Section 15.0115(a) of "
        "the Texas Civil Practice and Remedies Code because the Property that is the "
        "subject of this suit is located in Hunt County, Texas, and this is a suit between "
        "a landlord and tenant arising under a lease.  Venue is also proper under Section "
        "15.001 because all or a substantial part of the events giving rise to the claims "
        "occurred in Hunt County.")

    add_blank_line(doc)

    # =========================================================================
    # IV. CONDITIONS PRECEDENT
    # =========================================================================
    add_centered_bold(doc, "IV. CONDITIONS PRECEDENT", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 8,
        "All conditions precedent to Plaintiff's recovery have been performed "
        "or have occurred, including the provision of all notices required by the Lease and "
        "applicable law.")

    add_blank_line(doc)

    # =========================================================================
    # V. FACTUAL BACKGROUND
    # =========================================================================
    add_centered_bold(doc, "V. FACTUAL BACKGROUND", space_before=Pt(12), space_after=Pt(6))

    # --- A. The Lease and Property ---
    add_centered_bold(doc, "A. The Lease and Property", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 9,
        "On or about July 21, 2023, Defendants entered into a written "
        'Residential Lease (the "Lease") for real property located at 1700 Clark Street, '
        'Commerce, Hunt County, Texas 75428 (the "Property").  The Lease was subsequently '
        "renewed for the period August 1, 2024, through July 31, 2025, and thereafter "
        "extended for the period August 1, 2025, through July 31, 2026.")

    add_numbered_para(doc, 10,
        "Plaintiff is the successor-in-interest to the original landlord under "
        "the Lease and is the current owner and landlord of the Property.")

    add_numbered_para(doc, 11,
        "The Lease is a valid, binding, and enforceable contract between the "
        "parties.  A true and correct copy of the Lease is attached hereto as Exhibit A "
        "and incorporated herein by reference pursuant to Rule 59 of the Texas Rules of "
        "Civil Procedure.  True and correct copies of the Lease Renewal and Lease "
        "Extension are attached hereto as Exhibits B and C, respectively.")

    # --- B. The Unauthorized Animal Violation ---
    add_centered_bold(doc, "B. The Unauthorized Animal Violation", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 12,
        "Paragraph 9.A of the Lease provides that, unless the parties agree "
        "otherwise in writing, Tenant may not permit, even temporarily, any animal on the "
        "Property, including but not limited to any mammal, reptile, bird, fish, rodent, "
        "or insect.")

    add_numbered_para(doc, 13,
        "Paragraph 9.B of the Lease provides that if Tenant violates Paragraph "
        "9 or any agreement to keep an animal on the Property, Landlord may take any of "
        "the following actions, among others:")

    # Subparagraphs for para 13
    add_subparagraph(doc,
        "(1) declare Tenant to be in default and exercise Landlord's remedies "
        "under Paragraph 27;")

    add_subparagraph(doc,
        "(2) charge Tenant, as additional rent, an initial amount of $500.00 "
        "and $100.00 per day thereafter per animal for each day Tenant violates the "
        "animal restrictions;")

    add_subparagraph(doc,
        "(3) remove or cause to be removed any unauthorized animal; and")

    add_subparagraph(doc,
        "(4) charge Tenant the Landlord's cost to remove the animal, exterminate "
        "the Property for fleas and other insects, clean and deodorize the Property's "
        "carpets and drapes, and repair any damage caused by the unauthorized animal.")

    add_numbered_para(doc, 14,
        "On or about September 5, 2025, Defendants began keeping an unauthorized "
        "dog at the Property without Landlord's prior written consent and in violation of "
        "Paragraph 9.A of the Lease.  The unauthorized dog was not disclosed to or approved "
        "by Landlord.")

    add_numbered_para(doc, 15,
        "Defendants maintained the unauthorized animal at the Property "
        "continuously from September 5, 2025, through at least the date of the Final "
        "Judgment entered in the eviction proceedings on June 18, 2026 (the date on which "
        "Defendants' right to occupy the Premises was terminated), a period of no fewer "
        "than 287 days.")

    add_numbered_para(doc, 16,
        "Under Paragraph 9.B(2) of the Lease, Defendants are liable for an "
        "initial charge of $500.00 plus $100.00 per day for each day thereafter that the "
        "violation continued.  As of June 18, 2026, the accrued animal charges total no "
        "less than $29,100.00, calculated as follows:")

    # Damage calculation block
    add_damage_block(doc, [
        "Initial charge:                       $    500.00",
        "Daily charges (286 days x $100/day):  $ 28,600.00",
        "                                      -----------",
        "Total (through June 18, 2026):        $ 29,100.00",
    ])

    add_numbered_para(doc, 17,
        "Each daily charge of $100.00 vested and became due as additional rent "
        "on the day it accrued.  Plaintiff seeks recovery of all such charges that vested "
        "during the term of the Lease through termination of Defendants' right to occupy "
        "the Premises on June 18, 2026.  To the extent Defendants remained in possession "
        "of the Property with the unauthorized animal after that date, Plaintiff also "
        "seeks recovery of any additional charges accruing through the date of actual "
        "vacatur.")

    # --- C. The Unauthorized Alterations ---
    add_centered_bold(doc, "C. The Unauthorized Alterations", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 18,
        "Paragraph 17.D(6) of the Lease expressly prohibits Tenant from "
        "altering, replacing, or removing flooring material, paint, or wallpaper without "
        "Landlord's prior written consent.")

    add_numbered_para(doc, 19,
        "Defendants caused or permitted the interior of the Property to be "
        "painted, in whole or in part, without Landlord's prior written consent, in "
        "violation of Paragraph 17.D(6) of the Lease.")

    add_numbered_para(doc, 20,
        "The unauthorized painting has caused Plaintiff to incur costs to "
        "restore the Property to its original condition, including but not limited to "
        "the cost of repainting, as recoverable under Lease Paragraphs 10.D(1)(q), "
        "17.E, and 27.B(5)(c).")

    # --- D. The Eviction Proceedings and Final Judgment ---
    add_centered_bold(doc, "D. The Eviction Proceedings and Final Judgment", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 21,
        "As a direct and proximate result of Defendants' material breaches of "
        "the Lease, Plaintiff was compelled to initiate eviction (forcible detainer) "
        "proceedings against Defendants.  Plaintiff first filed suit in the Justice Court, "
        "Precinct 2, Place 1, Hunt County, Texas, and thereafter tried the case de novo "
        "on appeal in the County Court at Law No. 1, Hunt County, Texas, Cause No. "
        "CC2600291.")

    add_numbered_para(doc, 22,
        "On June 18, 2026, the Honorable Timothy S. Linden, Judge Presiding, "
        'entered a Final Judgment in Cause No. CC2600291 (the "Eviction Judgment") in '
        "Plaintiff's favor, finding, among other things, that:")

    # Subparagraphs for para 22
    add_subparagraph(doc,
        "(a) Defendants are the tenants of the Property under the Lease;")

    add_subparagraph(doc,
        "(b) Plaintiff delivered to Defendants proper written notice to vacate "
        "the Property in compliance with Section 24.005 of the Texas Property Code "
        "and the terms of the Lease;")

    add_subparagraph(doc,
        "(c) Defendants committed the following material breaches of the Lease:")

    # Sub-subparagraphs for 22(c)
    add_sub_subparagraph(doc,
        "(i)   Unauthorized Alterations (Lease Paragraph 17D(6)): "
        "Defendants caused or permitted the interior of the Premises "
        "to be painted without Landlord's prior written consent;")

    add_sub_subparagraph(doc,
        "(ii)  Unauthorized Pet/Animal (Lease Paragraph 9.A): Defendants "
        "kept an additional dog at the Premises that was not disclosed "
        "to or approved by Landlord; and")

    add_sub_subparagraph(doc,
        "(iii) Material Non-Compliance (Lease Paragraph 27B): The "
        "foregoing conduct, individually and collectively, constitutes "
        "material non-compliance with the Lease;")

    add_subparagraph(doc,
        "(d) Plaintiff lawfully terminated Defendants' right to occupy the "
        "Premises; and")

    add_subparagraph(doc,
        "(e) Plaintiff is entitled to immediate possession of the Property.")

    add_numbered_para(doc, 23,
        "The findings of fact and conclusions of law in the Eviction Judgment "
        "are final and binding on Defendants under the doctrines of collateral estoppel "
        "(issue preclusion) and res judicata (claim preclusion) as to all issues actually "
        "litigated and necessarily determined in that proceeding.")

    add_numbered_para(doc, 24,
        "Plaintiff incurred reasonable and necessary attorney's fees in the "
        "amount of $6,540.00 in prosecuting the eviction proceedings through the hearing "
        "in the County Court at Law on June 18, 2026, as supported by the Declaration of "
        "Matthew M. Clarke, attorney of record for Plaintiff.  These fees were incurred "
        "at the rate of $400.00 per hour for 16.35 hours of legal services.")

    add_blank_line(doc)

    # =========================================================================
    # VI. CAUSES OF ACTION
    # =========================================================================
    add_centered_bold(doc, "VI. CAUSES OF ACTION", space_before=Pt(12), space_after=Pt(6))

    # --- COUNT I ---
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(6), space_after=Pt(3))
    add_run(p, "COUNT I: BREACH OF CONTRACT -- UNAUTHORIZED ANIMAL", bold=True)

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(0), space_after=Pt(6))
    add_run(p, "CHARGES UNDER LEASE PARAGRAPH 9", bold=True)

    add_numbered_para(doc, 25,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 26,
        "The Lease is a valid and enforceable contract between Plaintiff and "
        "Defendants.")

    add_numbered_para(doc, 27,
        "Defendants breached the Lease by keeping an unauthorized animal at the "
        "Property beginning on or about September 5, 2025, in violation of Paragraph 9.A, "
        "without Landlord's prior written consent.")

    add_numbered_para(doc, 28,
        "This breach has been conclusively established by the Eviction Judgment, "
        "which found that Defendants kept an unauthorized dog at the Property in violation "
        "of the Lease.  Defendants are collaterally estopped from re-litigating this issue.")

    add_numbered_para(doc, 29,
        "Under Paragraph 9.B(2) of the Lease, Defendants are liable for an "
        "initial charge of $500.00 and $100.00 per day per animal for each day the "
        "violation continued.  As of June 18, 2026, accrued charges total no less than "
        "$29,100.00, with daily charges continuing to accrue at $100.00 per day thereafter.")

    add_numbered_para(doc, 30,
        "Under Paragraph 27.B(4) of the Lease, all unpaid amounts, including "
        "the animal charges, bear interest at the rate of 18% per year, compounded "
        "annually, from the date each charge became due.")

    add_numbered_para(doc, 31,
        "Defendants are jointly and severally liable for all such charges under "
        "Paragraph 33.C of the Lease.")

    add_blank_line(doc)

    # --- COUNT II ---
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(6), space_after=Pt(3))
    add_run(p, "COUNT II: BREACH OF CONTRACT -- COSTS OF EVICTION", bold=True)

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(0), space_after=Pt(6))
    add_run(p, "UNDER LEASE PARAGRAPHS 27B(5) AND 29", bold=True)

    add_numbered_para(doc, 32,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 33,
        'Paragraph 27.B(5)(d) of the Lease provides that if Tenant is in '
        'default, Tenant will be liable for "all Landlord\'s costs associated with eviction '
        "of Tenant, including but not limited to attorney's fees, court costs, costs of "
        'service, witness fees, and prejudgment interest."')

    add_numbered_para(doc, 34,
        "Paragraph 29 of the Lease further provides that any person who is a "
        "prevailing party in any legal proceeding brought under or related to the Lease "
        "is entitled to recover prejudgment interest, attorney's fees, costs of service, "
        "and all other costs of the legal proceeding from the non-prevailing party.")

    add_numbered_para(doc, 35,
        "Plaintiff was the prevailing party in the eviction proceedings (Cause "
        "No. CC2600291) and incurred reasonable and necessary attorney's fees in the "
        "amount of $6,540.00, as detailed in the Declaration of Matthew M. Clarke.")

    add_numbered_para(doc, 36,
        "Plaintiff also incurred court costs, filing fees, and service costs in "
        "the eviction proceedings, the exact amounts of which will be proven at trial.")

    add_numbered_para(doc, 37,
        "Under Paragraph 27.B(4) of the Lease, all such unpaid amounts bear "
        "interest at 18% per year, compounded annually, from the date due.")

    add_blank_line(doc)

    # --- COUNT III ---
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(6), space_after=Pt(3))
    add_run(p, "COUNT III: BREACH OF CONTRACT -- PROPERTY DAMAGE", bold=True)

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(0), space_after=Pt(6))
    add_run(p, "AND RESTORATION COSTS (LEASE PARAGRAPHS 9, 17, 21)", bold=True)

    add_numbered_para(doc, 38,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 39,
        "Paragraph 9.B(4) of the Lease authorizes Landlord to charge Tenant at "
        "Landlord's cost to: (a) remove any unauthorized animal; (b) exterminate the "
        "Property for fleas and other insects; (c) clean and deodorize the Property's "
        "carpets and drapes; and (d) repair any damage to the Property caused by the "
        "unauthorized animal.")

    add_numbered_para(doc, 40,
        "Paragraph 17.E of the Lease provides that if Tenant fails to comply "
        "with Paragraph 17 (Property Maintenance), Landlord may perform whatever action "
        "Tenant is obligated to perform and Tenant must immediately reimburse Landlord "
        "the reasonable expenses that Landlord incurs.")

    add_numbered_para(doc, 41,
        "Paragraph 21 of the Lease provides that Tenant will promptly reimburse "
        "Landlord for any damages, injuries, or losses to person or property caused by "
        "Tenant, Tenant's guests, any occupants, or any pets or assistance animals, "
        "including cost of repairs or service to the Property.")

    add_numbered_para(doc, 42,
        "Paragraph 10.D(1)(q) of the Lease provides that Landlord may deduct "
        "from the security deposit the cost to restore walls, flooring, landscaping, or "
        "any alteration to the Property not approved in writing by Landlord.  To the "
        "extent such costs exceed the security deposit, Tenant must pay the excess within "
        "10 days of Landlord's written demand under Paragraph 10.D(2).")

    add_numbered_para(doc, 43,
        "Paragraph 26 (Special Provisions) of the Lease further provides that "
        "Tenant is responsible for the cost of professional carpet cleaning and pet "
        "treatment upon move-out if they have a pet.")

    add_numbered_para(doc, 44,
        "As a direct and proximate result of Defendants' breaches, Plaintiff "
        "has incurred or will incur damages including, but not limited to:")

    # Subparagraphs for para 44
    add_subparagraph(doc,
        "(a) cost of repainting the interior of the Property to its original "
        "condition;")

    add_subparagraph(doc,
        "(b) cost of professional carpet cleaning and pet treatment;")

    add_subparagraph(doc,
        "(c) cost of deodorizing the Property;")

    add_subparagraph(doc,
        "(d) cost of flea and pest extermination; and")

    add_subparagraph(doc,
        "(e) cost of repairing any other damage caused by the unauthorized "
        "animal or unauthorized alterations.")

    add_numbered_para(doc, 45,
        "The exact amount of such damages will be proven at trial but are "
        "believed to exceed $_____________.")

    add_blank_line(doc)

    # --- COUNT IV ---
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p, "COUNT IV: CONTRACTUAL INDEMNIFICATION (LEASE PARAGRAPH 21)", bold=True)

    add_numbered_para(doc, 46,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 47,
        "Under Paragraph 21 of the Lease, Defendants agreed to promptly "
        "reimburse Landlord for any damages, injuries, or losses to person or property "
        "caused by Tenant, Tenant's guests, any occupants, or any pets, including cost "
        "of repairs or service to the Property.")

    add_numbered_para(doc, 48,
        "This indemnification obligation is independent of Plaintiff's other "
        "breach-of-contract claims and entitles Plaintiff to full reimbursement of all "
        "costs, expenses, and losses arising from Defendants' unauthorized pet and "
        "unauthorized alterations.")

    add_blank_line(doc)

    # --- COUNT V ---
    add_centered_bold(doc, "COUNT V: WASTE", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 49,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 50,
        "A tenant has a duty to care for leased premises in a reasonable manner, "
        "whether by express covenant or by implication.  See Great Atl. & Pac. Tea Co. v. "
        "Athens Lodge No. 165, 207 S.W.2d 217, 223 (Tex. Civ. App.--Fort Worth 1947, "
        "writ ref'd n.r.e.).")

    add_numbered_para(doc, 51,
        "Defendants committed waste upon the Property by, among other things:")

    # Subparagraphs for para 51
    add_subparagraph(doc,
        "(a) causing or permitting unauthorized painting of the interior of the "
        "Property without Landlord's consent, thereby altering and damaging the "
        "premises; and")

    add_subparagraph(doc,
        "(b) keeping an unauthorized animal at the Property, resulting in damage "
        "to the carpets, flooring, and other surfaces of the Property beyond normal "
        "wear and tear.")

    add_numbered_para(doc, 52,
        "Such conduct constitutes waste under Texas common law.  Plaintiff is "
        "entitled to recover damages for waste in a separate action following an eviction "
        "judgment.  See Tex. Prop. Code Section 24.008.")

    add_numbered_para(doc, 53,
        "As a direct and proximate result of Defendants' waste, Plaintiff has "
        "sustained damages in an amount to be proven at trial, measured by the reasonable "
        "cost of necessary repairs to restore the Property to its condition prior to the "
        "injury.  See Flores v. Rizik, 683 S.W.2d 112, 115 (Tex. App.--San Antonio 1984, "
        "no writ); Nielson v. Okies, 503 S.W.2d 614, 616 (Tex. Civ. App.--El Paso 1973, "
        "no writ).")

    add_blank_line(doc)

    # --- COUNT VI ---
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p, "COUNT VI: UNJUST ENRICHMENT (ALTERNATIVE THEORY)", bold=True)

    add_numbered_para(doc, 54,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 55,
        "In the alternative, and to the extent the Lease or any provision "
        "thereof is found to be unenforceable as to any claim, Defendants were unjustly "
        "enriched by maintaining an unauthorized animal at the Property while refusing to "
        "pay the contractual animal charges due under the Lease.")

    add_numbered_para(doc, 56,
        "Defendants received a benefit -- the use of the Property for "
        "themselves and their unauthorized pet -- for which they did not pay the agreed "
        "compensation.  It would be unjust for Defendants to retain that benefit without "
        "compensating Plaintiff.")

    add_blank_line(doc)

    # --- COUNT VII ---
    add_centered_bold(doc, "COUNT VII: DECLARATORY JUDGMENT", space_before=Pt(6), space_after=Pt(6))

    add_numbered_para(doc, 57,
        "Plaintiff incorporates by reference all preceding paragraphs.")

    add_numbered_para(doc, 58,
        "Under Chapter 37 of the Texas Civil Practice and Remedies Code "
        "(Uniform Declaratory Judgments Act), Plaintiff requests the Court to declare that:")

    # Subparagraphs for para 58
    add_subparagraph(doc,
        "(a) Paragraph 9.B(2) of the Lease is a valid and enforceable provision "
        "entitling Plaintiff to recover an initial charge of $500.00 and $100.00 per "
        "day thereafter per animal for each day Defendants violated the Lease's "
        "animal restrictions;")

    add_subparagraph(doc,
        "(b) the animal charges constitute additional rent under the Lease and "
        "are recoverable as enforceable liquidated damages, not an unenforceable "
        "penalty, because: (i) the harm from an unauthorized animal was uncertain or "
        "difficult to estimate at the time of contracting; and (ii) the stipulated "
        "amount is a reasonable forecast of just compensation for the harm caused.  "
        "See Walter E. Heller & Co. v. Allen, 412 S.W.2d 712, 719 (Tex. Civ. App.-- "
        "Corpus Christi 1967, writ ref'd n.r.e.) (stipulated damages provisions are "
        "generally enforceable unless the defendant pleads and proves that the "
        "provision is in fact a penalty);")

    add_subparagraph(doc,
        "(c) Paragraph 27.B(4) of the Lease entitles Plaintiff to 18% annual "
        "interest, compounded annually, on all unpaid amounts from the date each "
        "amount became due; and")

    add_subparagraph(doc,
        "(d) Defendants are jointly and severally liable for all amounts due "
        "under the Lease.")

    add_numbered_para(doc, 59,
        "An actual and justiciable controversy exists between the parties "
        "regarding the enforceability of the daily animal charges and the total amount due.")

    add_blank_line(doc)

    # =========================================================================
    # VIII. COLLATERAL ESTOPPEL
    # =========================================================================
    add_centered_bold(doc, "VIII. COLLATERAL ESTOPPEL", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 60,
        "Pursuant to Section 24.008 of the Texas Property Code, a judgment "
        "awarding possession in an eviction action is not a bar to a subsequent action "
        "for other remedies, including trespass, damages, waste, rent, or mesne profits.  "
        "Accordingly, this action for damages, contractual fines, attorney's fees, and "
        "other relief is expressly authorized notwithstanding the prior Eviction Judgment.")

    add_numbered_para(doc, 61,
        "The Eviction Judgment entered on June 18, 2026, in Cause No. CC2600291, "
        "is a final judgment on the merits.  The following issues were actually litigated "
        "and necessarily determined in that proceeding:")

    # Subparagraphs for para 61
    add_subparagraph(doc,
        "(a) Defendants are the tenants under the Lease for the Property at "
        "1700 Clark Street, Commerce, Texas 75428;")

    add_subparagraph(doc,
        "(b) Defendants kept an unauthorized dog at the Property in violation of "
        "Paragraph 9.A of the Lease;")

    add_subparagraph(doc,
        "(c) Defendants caused or permitted unauthorized painting of the "
        "interior of the Property in violation of Paragraph 17.D(6) of the Lease; "
        "and")

    add_subparagraph(doc,
        "(d) the foregoing conduct constitutes material non-compliance with the "
        "Lease under Paragraph 27.B.")

    add_numbered_para(doc, 62,
        "Defendants had a full and fair opportunity to litigate these issues in "
        "the eviction proceedings, appeared in person, and announced ready for trial.")

    add_numbered_para(doc, 63,
        "Plaintiff is entitled to the offensive use of collateral estoppel to "
        "preclude Defendants from re-litigating these issues.  See Sysco Food Servs., "
        "Inc. v. Trapnell, 890 S.W.2d 796 (Tex. 1994).")

    add_blank_line(doc)

    # =========================================================================
    # IX. DAMAGES
    # =========================================================================
    add_centered_bold(doc, "IX. DAMAGES", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 64,
        "As a result of Defendants' breaches of the Lease and waste upon the "
        "Property, Plaintiff has sustained damages in the following categories:")

    # Subparagraphs for para 64
    add_subparagraph(doc,
        "(a) Unauthorized animal charges under Lease Paragraph 9.B(2): "
        "No less than $29,100.00 as of June 18, 2026, plus $100.00 per "
        "day for each additional day the violation continued through the "
        "date of actual vacatur;")

    add_subparagraph(doc,
        "(b) Attorney's fees incurred in the eviction proceedings: "
        "$6,540.00;")

    add_subparagraph(doc,
        "(c) Court costs, filing fees, and service costs from the eviction "
        "proceedings: exact amount to be proven at trial;")

    add_subparagraph(doc,
        "(d) Property damage, waste, and restoration costs (repainting, "
        "carpet cleaning, pet treatment, deodorizing, extermination, and "
        "related repairs): exact amount to be proven at trial, measured "
        "by the reasonable cost of necessary repairs to restore the "
        "Property to its condition prior to the injury.  See Flores v. "
        "Rizik, 683 S.W.2d 112, 115 (Tex. App.--San Antonio 1984, no "
        "writ);")

    add_subparagraph(doc,
        "(e) Contractual interest at 18% per year, compounded annually, "
        "on all unpaid amounts from the date each became due (Lease "
        "Paragraph 27.B(4)); and")

    add_subparagraph(doc,
        "(f) All other damages recoverable under the Lease and applicable "
        "law.")

    add_blank_line(doc)

    # =========================================================================
    # X. ATTORNEY'S FEES
    # =========================================================================
    add_centered_bold(doc, "X. ATTORNEY'S FEES", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 65,
        "Plaintiff has been required to retain the services of Kelley | Clarke, "
        "P.C. to prosecute this action and has incurred or will incur reasonable and "
        "necessary attorney's fees in connection with this suit.")

    add_numbered_para(doc, 66,
        "Plaintiff is entitled to recover its reasonable and necessary "
        "attorney's fees in this action under:")

    # Subparagraphs for para 66
    add_subparagraph(doc,
        "(a) Lease Paragraphs 27.B(5)(d)-(e) and 29;")

    add_subparagraph(doc,
        "(b) Section 38.001 of the Texas Civil Practice and Remedies Code "
        "(breach of contract); and")

    add_subparagraph(doc,
        "(c) Chapter 37 of the Texas Civil Practice and Remedies Code "
        "(declaratory judgment).")

    add_numbered_para(doc, 67,
        "On or about _____________, 2026, Plaintiff presented its claim to "
        "Defendants in writing, demanding payment of all amounts due under the Lease, "
        "including the accrued animal charges, attorney's fees from the eviction "
        "proceedings, and property damage costs.  Defendants failed to tender payment "
        "within 30 days after such presentment, as required by Section 38.002 of the "
        "Texas Civil Practice and Remedies Code.  See Tierney v. Lane, Gorman, Trubitt "
        "& Co., 664 S.W.2d 840, 843 (Tex. App.--Corpus Christi 1984, no writ).")

    add_numbered_para(doc, 68,
        "In the event of an appeal, Plaintiff requests an award of conditional "
        "appellate attorney's fees in the following amounts, contingent on the outcome of "
        "the appeal:")

    # Subparagraphs for para 68 (appellate fees)
    add_subparagraph(doc,
        "(a) For an appeal to the Court of Appeals:     $____________;")

    add_subparagraph(doc,
        "(b) For a petition for review to the Texas")
    add_subparagraph(doc,
        "    Supreme Court:                             $____________; and")

    add_subparagraph(doc,
        "(c) For briefing on the merits in the Texas")
    add_subparagraph(doc,
        "    Supreme Court:                             $____________.")

    add_blank_line(doc)

    # =========================================================================
    # XI. INTEREST
    # =========================================================================
    add_centered_bold(doc, "XI. INTEREST", space_before=Pt(12), space_after=Pt(6))

    add_numbered_para(doc, 69,
        "Plaintiff is entitled to prejudgment interest on all damages awarded "
        "herein at the contractual rate of 18% per year, compounded annually, as provided "
        "by Paragraph 27.B(4) of the Lease, or alternatively at the rate provided by "
        "Sections 304.003 and 304.104 of the Texas Finance Code.")

    add_numbered_para(doc, 70,
        "Plaintiff is entitled to post-judgment interest at the applicable rate "
        "under Section 304.003 of the Texas Finance Code from the date of judgment until "
        "paid.")

    add_blank_line(doc)

    # =========================================================================
    # XII. PRAYER FOR RELIEF
    # =========================================================================
    add_centered_bold(doc, "XII. PRAYER FOR RELIEF", space_before=Pt(12), space_after=Pt(6))

    # WHEREFORE paragraph
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=Inches(0.5),
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p, "WHEREFORE, Plaintiff R4U Ventures, LLC respectfully requests that, upon "
               "final hearing, this Court enter judgment against Defendants Brian Dorn and "
               "Travis Horn, jointly and severally, for the following relief:")

    # Prayer numbered items
    add_numbered_para(doc, 1,
        "Actual damages in an amount no less than $29,100.00 for accrued "
        "unauthorized animal charges under Lease Paragraph 9.B(2), plus $100.00 per day "
        "for each additional day the violation continued through the date of actual "
        "vacatur;")

    add_numbered_para(doc, 2,
        "Damages in the amount of $6,540.00 for attorney's fees incurred in "
        "the eviction proceedings;")

    add_numbered_para(doc, 3,
        "Damages for waste and property restoration costs, including but not "
        "limited to repainting, carpet cleaning, pet treatment, deodorizing, and "
        "extermination, in an amount to be proven at trial;")

    add_numbered_para(doc, 4,
        "Reasonable and necessary attorney's fees incurred in this action, "
        "including conditional appellate attorney's fees;")

    add_numbered_para(doc, 5,
        "Prejudgment interest on all damages at the contractual rate of 18% "
        "per year, compounded annually, from the date each amount became due;")

    add_numbered_para(doc, 6,
        "Post-judgment interest at the applicable rate under Texas law;")

    add_numbered_para(doc, 7,
        "A declaration under Chapter 37, Texas Civil Practice and Remedies "
        "Code, that Paragraph 9.B(2) of the Lease is valid and enforceable, that the "
        "animal charges constitute additional rent recoverable as enforceable liquidated "
        "damages and not an unenforceable penalty, and that Defendants are jointly and "
        "severally liable;")

    add_numbered_para(doc, 8,
        "All court costs and costs of service; and")

    add_numbered_para(doc, 9,
        "All other and further relief, at law or in equity, to which Plaintiff "
        "may be justly entitled.")

    add_blank_line(doc)
    add_blank_line(doc)

    # =========================================================================
    # SIGNATURE BLOCK (right-aligned)
    # =========================================================================
    add_signature_line(doc, "Respectfully submitted,")
    add_blank_line(doc)

    p = add_signature_line(doc, "KELLEY | CLARKE, P.C.")
    p.runs[0].bold = True

    add_blank_line(doc)
    add_blank_line(doc)

    add_signature_line(doc, "By: ________________________________")
    add_signature_line(doc, "    Matthew M. Clarke")
    add_signature_line(doc, "    State Bar No. ___________")
    add_signature_line(doc, "    603 E. Broadway Street")
    add_signature_line(doc, "    Prosper, Texas 75078")
    add_signature_line(doc, "    Telephone: _______________")
    add_signature_line(doc, "    E-mail: matt@kelleyclarke.com")

    add_blank_line(doc)

    p = add_signature_line(doc, "ATTORNEY FOR PLAINTIFF")
    p.runs[0].bold = False

    add_signature_line(doc, "R4U VENTURES, LLC")

    add_blank_line(doc)
    add_blank_line(doc)

    # =========================================================================
    # VERIFICATION
    # =========================================================================
    add_centered_bold(doc, "VERIFICATION", space_before=Pt(12), space_after=Pt(12))

    # State/county block
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=Pt(0), space_after=Pt(0))
    add_run(p, "STATE OF TEXAS          )")

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=Pt(0), space_after=Pt(0))
    add_run(p, "                        )")

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=Pt(0), space_after=Pt(6))
    add_run(p, "COUNTY OF __________    )")

    # Verification body
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=Inches(0.5),
                         space_before=Pt(6), space_after=Pt(6))
    add_run(p,
        "Before me, the undersigned notary public, on this day personally appeared "
        "_____________________, known to me (or proved to me on the oath of "
        "_____________________ or through _____________________ [description of identity "
        "card or other document]) to be the person whose name is subscribed to the "
        "foregoing instrument and acknowledged to me that he/she executed the same for the "
        "purposes and consideration therein expressed on behalf of R4U Ventures, LLC.")

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=Inches(0.5),
                         space_before=Pt(6), space_after=Pt(12))
    add_run(p,
        "Given under my hand and seal of office this ____ day of ___________, 2026.")

    add_blank_line(doc)
    add_blank_line(doc)

    # Notary signature line (centered-right)
    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         left_indent=Inches(3.0),
                         space_before=Pt(0), space_after=Pt(0))
    add_run(p, "______________________________")

    p = doc.add_paragraph()
    set_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         left_indent=Inches(3.0),
                         space_before=Pt(0), space_after=Pt(0))
    add_run(p, "Notary Public, State of Texas")

    # =========================================================================
    # SAVE
    # =========================================================================
    doc.save(OUTPUT_PATH)
    print(f"Document saved to: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
