"""Generate the Original Petition as a properly formatted Word document."""

from docx import Document
from docx.shared import Inches, Pt, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

style = doc.styles["Normal"]
font = style.font
font.name = "Times New Roman"
font.size = Pt(12)
paragraph_format = style.paragraph_format
paragraph_format.space_after = Pt(0)
paragraph_format.space_before = Pt(0)
paragraph_format.line_spacing = 1.5

for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)


def add_blank_line(count=1):
    for _ in range(count):
        doc.add_paragraph("")


def add_centered(text, bold=False, underline=False, size=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.underline = underline
    if size:
        run.font.size = Pt(size)
    return p


def add_body(text, indent=0.5):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Inches(indent)
    p.add_run(text)
    return p


def add_sub(text, indent=1.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent)
    p.add_run(text)
    return p


def add_subsub(text, indent=1.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent)
    p.add_run(text)
    return p


def add_section_heading(text):
    add_blank_line()
    add_centered(text, bold=True)
    add_blank_line()


# === CAPTION ===
add_centered("CAUSE NO. _______________")
add_blank_line()

caption_table = doc.add_table(rows=5, cols=3)
caption_table.alignment = WD_TABLE_ALIGNMENT.CENTER
col_widths = [Inches(3.0), Inches(0.5), Inches(3.0)]
for row in caption_table.rows:
    for i, cell in enumerate(row.cells):
        cell.width = col_widths[i]
        for p in cell.paragraphs:
            p.style.font.name = "Times New Roman"
            p.style.font.size = Pt(12)

data = [
    ("R4U VENTURES, LLC,", "§", "IN THE COUNTY COURT"),
    ("", "§", ""),
    ("          Plaintiff,", "§", "AT LAW NO. ___"),
    ("v.", "§", ""),
    ("BRIAN DORN and TRAVIS HORN,", "§", "HUNT COUNTY, TEXAS"),
]
# Add two more rows
caption_table.add_row()
caption_table.add_row()
data += [
    ("", "§", ""),
    ("          Defendants.", "§", ""),
]

for i, (left, mid, right) in enumerate(data):
    row = caption_table.rows[i]
    for j, text in enumerate([left, mid, right]):
        cell = row.cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j != 1 else WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        if j == 0 and ("R4U VENTURES" in text or "BRIAN DORN" in text):
            run.bold = True

for row in caption_table.rows:
    for cell in row.cells:
        for p in cell.paragraphs:
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.line_spacing = 1.0

add_blank_line(2)

# === TITLE ===
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("PLAINTIFF'S ORIGINAL PETITION")
run.bold = True
run.underline = True
run.font.size = Pt(14)

add_blank_line()
add_body("TO THE HONORABLE COURT:")
add_blank_line()

add_body(
    'Plaintiff R4U Ventures, LLC ("Plaintiff" or "Landlord") files this Original '
    'Petition against Defendants Brian Dorn and Travis Horn ("Defendants" or '
    '"Tenants"), jointly and severally, and respectfully shows the Court as follows:'
)

# === I. DISCOVERY LEVEL ===
add_section_heading("I. DISCOVERY LEVEL")
add_body(
    "1.     Plaintiff intends to conduct discovery under Level 2 of Rule 190.3 "
    "of the Texas Rules of Civil Procedure."
)

# === II. PARTIES AND SERVICE ===
add_section_heading("II. PARTIES AND SERVICE")
add_body(
    "2.     Plaintiff R4U Ventures, LLC is a Texas limited liability company and "
    "the owner and landlord of the real property at issue.  Plaintiff may be served "
    "through its attorney of record."
)
add_blank_line()
add_body(
    "3.     Defendant Brian Dorn is an individual who may be served with process "
    "at his last known address or wherever he may be found."
)
add_blank_line()
add_body(
    "4.     Defendant Travis Horn is an individual who may be served with process "
    "at his last known address or wherever he may be found."
)
add_blank_line()
add_body(
    "5.     Defendants are jointly and severally liable for all obligations under "
    "the Lease as provided by Paragraph 33.C of the Lease."
)

# === III. JURISDICTION AND VENUE ===
add_section_heading("III. JURISDICTION AND VENUE")
add_body(
    "6.     This Court has subject-matter jurisdiction over this action because "
    "the amount in controversy exceeds $500.00 and is within the jurisdictional "
    "limits of the county court at law."
)
add_blank_line()
add_body(
    "7.     Venue is proper in Hunt County, Texas, under Sections 15.001 and "
    "15.0115 of the Texas Civil Practice and Remedies Code because the Property "
    "that is the subject of this suit is located in Hunt County, Texas, and because "
    "all or a substantial part of the events giving rise to the claims occurred in "
    "Hunt County."
)

# === IV. CONDITIONS PRECEDENT ===
add_section_heading("IV. CONDITIONS PRECEDENT")
add_body(
    "8.     All conditions precedent to Plaintiff's recovery have been performed "
    "or have occurred, including the provision of all notices required by the Lease "
    "and applicable law."
)

# === V. FACTUAL BACKGROUND ===
add_section_heading("V. FACTUAL BACKGROUND")
add_centered("A. The Lease and Property", bold=True)
add_blank_line()

add_body(
    "9.     On or about July 21, 2023, Defendants entered into a written "
    "Residential Lease (the \"Lease\") for real property located at 1700 Clark "
    "Street, Commerce, Hunt County, Texas 75428 (the \"Property\").  The Lease was "
    "subsequently renewed for the period August 1, 2024, through July 31, 2025, "
    "and thereafter extended for the period August 1, 2025, through July 31, 2026."
)
add_blank_line()
add_body(
    "10.    Plaintiff is the successor-in-interest to the original landlord under "
    "the Lease and is the current owner and landlord of the Property."
)
add_blank_line()
add_body(
    "11.    The Lease is a valid, binding, and enforceable contract between the "
    "parties."
)
add_blank_line()

add_centered("B. The Unauthorized Animal Violation", bold=True)
add_blank_line()

add_body(
    "12.    Paragraph 9.A of the Lease provides that, unless the parties agree "
    "otherwise in writing, Tenant may not permit, even temporarily, any animal on "
    "the Property, including but not limited to any mammal, reptile, bird, fish, "
    "rodent, or insect."
)
add_blank_line()
add_body(
    "13.    Paragraph 9.B of the Lease provides that if Tenant violates Paragraph "
    "9 or any agreement to keep an animal on the Property, Landlord may take any "
    "of the following actions, among others:"
)
add_blank_line()
add_sub(
    "(1) declare Tenant to be in default and exercise Landlord's remedies "
    "under Paragraph 27;"
)
add_blank_line()
add_sub(
    "(2) charge Tenant, as additional rent, an initial amount of $500.00 and "
    "$100.00 per day thereafter per animal for each day Tenant violates the "
    "animal restrictions;"
)
add_blank_line()
add_sub("(3) remove or cause to be removed any unauthorized animal; and")
add_blank_line()
add_sub(
    "(4) charge Tenant the Landlord's cost to remove the animal, exterminate "
    "the Property for fleas and other insects, clean and deodorize the Property's "
    "carpets and drapes, and repair any damage caused by the unauthorized animal."
)
add_blank_line()
add_body(
    "14.    On or about September 5, 2025, Defendants began keeping an unauthorized "
    "dog at the Property without Landlord's prior written consent and in violation "
    "of Paragraph 9.A of the Lease.  The unauthorized dog was not disclosed to or "
    "approved by Landlord."
)
add_blank_line()
add_body(
    "15.    Defendants maintained the unauthorized animal at the Property "
    "continuously from September 5, 2025, through at least the date of the Final "
    "Judgment entered in the eviction proceedings on June 18, 2026, a period of "
    "no fewer than 287 days."
)
add_blank_line()
add_body(
    "16.    Under Paragraph 9.B(2) of the Lease, Defendants are liable for an "
    "initial charge of $500.00 plus $100.00 per day for each day thereafter that "
    "the violation continued.  As of June 18, 2026, the accrued animal charges "
    "total no less than $29,100.00, calculated as follows:"
)
add_blank_line()
add_sub("Initial charge:                                 $       500.00")
add_sub("Daily charges (286 days x $100/day):             $  28,600.00")
add_sub("                                                 ____________")
add_sub("Total (through June 18, 2026):                   $  29,100.00")
add_blank_line()
add_body(
    "17.    The daily charges of $100.00 per day continued to accrue after "
    "June 18, 2026, and Plaintiff seeks recovery of all such charges through "
    "the date of trial or the date the violation ceased, whichever is later."
)
add_blank_line()

add_centered("C. The Unauthorized Alterations", bold=True)
add_blank_line()
add_body(
    "18.    Paragraph 17.D(6) of the Lease expressly prohibits Tenant from "
    "altering, replacing, or removing flooring material, paint, or wallpaper "
    "without Landlord's prior written consent."
)
add_blank_line()
add_body(
    "19.    Defendants caused or permitted the interior of the Property to be "
    "painted, in whole or in part, without Landlord's prior written consent, in "
    "violation of Paragraph 17.D(6) of the Lease."
)
add_blank_line()
add_body(
    "20.    The unauthorized painting has caused Plaintiff to incur costs to "
    "restore the Property to its original condition, including but not limited to "
    "the cost of repainting, as recoverable under Lease Paragraphs 10.D(1)(q), "
    "17.E, and 27.B(5)(c)."
)
add_blank_line()

add_centered("D. The Eviction Proceedings and Final Judgment", bold=True)
add_blank_line()
add_body(
    "21.    As a direct and proximate result of Defendants' material breaches of "
    "the Lease, Plaintiff was compelled to initiate eviction (forcible detainer) "
    "proceedings against Defendants.  Plaintiff first filed suit in the Justice "
    "Court, Precinct 2, Place 1, Hunt County, Texas, and thereafter tried the "
    "case de novo on appeal in the County Court at Law No. 1, Hunt County, Texas, "
    "Cause No. CC2600291."
)
add_blank_line()
add_body(
    "22.    On June 18, 2026, the Honorable Timothy S. Linden, Judge Presiding, "
    "entered a Final Judgment in Cause No. CC2600291 (the \"Eviction Judgment\") "
    "in Plaintiff's favor, finding, among other things, that:"
)
add_blank_line()
add_sub(
    "(a) Defendants are the tenants of the Property under the Lease;"
)
add_blank_line()
add_sub(
    "(b) Plaintiff delivered to Defendants proper written notice to vacate "
    "the Property in compliance with Section 24.005 of the Texas Property Code "
    "and the terms of the Lease;"
)
add_blank_line()
add_sub(
    "(c) Defendants committed the following material breaches of the Lease:"
)
add_blank_line()
add_subsub(
    "(i)   Unauthorized Alterations (Lease Paragraph 17D(6)): Defendants "
    "caused or permitted the interior of the Premises to be painted without "
    "Landlord's prior written consent;"
)
add_blank_line()
add_subsub(
    "(ii)  Unauthorized Pet/Animal (Lease Paragraph 9.A): Defendants kept "
    "an additional dog at the Premises that was not disclosed to or approved "
    "by Landlord; and"
)
add_blank_line()
add_subsub(
    "(iii) Material Non-Compliance (Lease Paragraph 27B): The foregoing "
    "conduct, individually and collectively, constitutes material "
    "non-compliance with the Lease;"
)
add_blank_line()
add_sub(
    "(d) Plaintiff lawfully terminated Defendants' right to occupy the "
    "Premises; and"
)
add_blank_line()
add_sub(
    "(e) Plaintiff is entitled to immediate possession of the Property."
)
add_blank_line()
add_body(
    "23.    The findings of fact and conclusions of law in the Eviction Judgment "
    "are final and binding on Defendants under the doctrines of collateral estoppel "
    "(issue preclusion) and res judicata (claim preclusion) as to all issues "
    "actually litigated and necessarily determined in that proceeding."
)
add_blank_line()
add_body(
    "24.    Plaintiff incurred reasonable and necessary attorney's fees in the "
    "amount of $6,540.00 in prosecuting the eviction proceedings through the "
    "hearing in the County Court at Law on June 18, 2026, as supported by the "
    "Declaration of Matthew M. Clarke, attorney of record for Plaintiff.  These "
    "fees were incurred at the rate of $400.00 per hour for 16.35 hours of legal "
    "services."
)

# === VI. CAUSES OF ACTION ===
add_section_heading("VI. CAUSES OF ACTION")

# Count I
p = add_centered("COUNT I: BREACH OF CONTRACT — UNAUTHORIZED ANIMAL", bold=True)
add_centered("CHARGES UNDER LEASE PARAGRAPH 9", bold=True)
add_blank_line()
add_body("25.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "26.    The Lease is a valid and enforceable contract between Plaintiff and "
    "Defendants."
)
add_blank_line()
add_body(
    "27.    Defendants breached the Lease by keeping an unauthorized animal at the "
    "Property beginning on or about September 5, 2025, in violation of Paragraph "
    "9.A, without Landlord's prior written consent."
)
add_blank_line()
add_body(
    "28.    This breach has been conclusively established by the Eviction Judgment, "
    "which found that Defendants kept an unauthorized dog at the Property in "
    "violation of the Lease.  Defendants are collaterally estopped from "
    "re-litigating this issue."
)
add_blank_line()
add_body(
    "29.    Under Paragraph 9.B(2) of the Lease, Defendants are liable for an "
    "initial charge of $500.00 and $100.00 per day per animal for each day the "
    "violation continued.  As of June 18, 2026, accrued charges total no less "
    "than $29,100.00, with daily charges continuing to accrue at $100.00 per day "
    "thereafter."
)
add_blank_line()
add_body(
    "30.    Under Paragraph 27.B(4) of the Lease, all unpaid amounts, including "
    "the animal charges, bear interest at the rate of 18% per year, compounded "
    "annually, from the date each charge became due."
)
add_blank_line()
add_body(
    "31.    Defendants are jointly and severally liable for all such charges under "
    "Paragraph 33.C of the Lease."
)

# Count II
add_blank_line()
add_centered("COUNT II: BREACH OF CONTRACT — COSTS OF EVICTION", bold=True)
add_centered("UNDER LEASE PARAGRAPHS 27B(5) AND 29", bold=True)
add_blank_line()
add_body("32.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "33.    Paragraph 27.B(5)(d) of the Lease provides that if Tenant is in "
    "default, Tenant will be liable for \"all Landlord's costs associated with "
    "eviction of Tenant, including but not limited to attorney's fees, court "
    "costs, costs of service, witness fees, and prejudgment interest.\""
)
add_blank_line()
add_body(
    "34.    Paragraph 29 of the Lease further provides that any person who is a "
    "prevailing party in any legal proceeding brought under or related to the "
    "Lease is entitled to recover prejudgment interest, attorney's fees, costs "
    "of service, and all other costs of the legal proceeding from the "
    "non-prevailing party."
)
add_blank_line()
add_body(
    "35.    Plaintiff was the prevailing party in the eviction proceedings (Cause "
    "No. CC2600291) and incurred reasonable and necessary attorney's fees in the "
    "amount of $6,540.00, as detailed in the Declaration of Matthew M. Clarke."
)
add_blank_line()
add_body(
    "36.    Plaintiff also incurred court costs, filing fees, and service costs "
    "in the eviction proceedings, the exact amounts of which will be proven at trial."
)
add_blank_line()
add_body(
    "37.    Under Paragraph 27.B(4) of the Lease, all such unpaid amounts bear "
    "interest at 18% per year, compounded annually, from the date due."
)

# Count III
add_blank_line()
add_centered("COUNT III: BREACH OF CONTRACT — PROPERTY DAMAGE", bold=True)
add_centered("AND RESTORATION COSTS (LEASE PARAGRAPHS 9, 17, 21)", bold=True)
add_blank_line()
add_body("38.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "39.    Paragraph 9.B(4) of the Lease authorizes Landlord to charge Tenant "
    "at Landlord's cost to: (a) remove any unauthorized animal; (b) exterminate "
    "the Property for fleas and other insects; (c) clean and deodorize the "
    "Property's carpets and drapes; and (d) repair any damage to the Property "
    "caused by the unauthorized animal."
)
add_blank_line()
add_body(
    "40.    Paragraph 17.E of the Lease provides that if Tenant fails to comply "
    "with Paragraph 17 (Property Maintenance), Landlord may perform whatever "
    "action Tenant is obligated to perform and Tenant must immediately reimburse "
    "Landlord the reasonable expenses that Landlord incurs."
)
add_blank_line()
add_body(
    "41.    Paragraph 21 of the Lease provides that Tenant will promptly reimburse "
    "Landlord for any damages, injuries, or losses to person or property caused "
    "by Tenant, Tenant's guests, any occupants, or any pets or assistance animals, "
    "including cost of repairs or service to the Property."
)
add_blank_line()
add_body(
    "42.    Paragraph 10.D(1)(q) of the Lease provides that Landlord may deduct "
    "from the security deposit the cost to restore walls, flooring, landscaping, "
    "or any alteration to the Property not approved in writing by Landlord.  To "
    "the extent such costs exceed the security deposit, Tenant must pay the excess "
    "within 10 days of Landlord's written demand under Paragraph 10.D(2)."
)
add_blank_line()
add_body(
    "43.    Paragraph 26 (Special Provisions) of the Lease further provides that "
    "Tenant is responsible for the cost of professional carpet cleaning and pet "
    "treatment upon move-out if they have a pet."
)
add_blank_line()
add_body(
    "44.    As a direct and proximate result of Defendants' breaches, Plaintiff "
    "has incurred or will incur damages including, but not limited to:"
)
add_blank_line()
add_sub("(a) cost of repainting the interior of the Property to its original condition;")
add_sub("(b) cost of professional carpet cleaning and pet treatment;")
add_sub("(c) cost of deodorizing the Property;")
add_sub("(d) cost of flea and pest extermination; and")
add_sub(
    "(e) cost of repairing any other damage caused by the unauthorized animal "
    "or unauthorized alterations."
)
add_blank_line()
add_body(
    "45.    The exact amount of such damages will be proven at trial."
)

# Count IV
add_blank_line()
add_centered("COUNT IV: CONTRACTUAL INDEMNIFICATION (LEASE PARAGRAPH 21)", bold=True)
add_blank_line()
add_body("46.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "47.    Under Paragraph 21 of the Lease, Defendants agreed to promptly "
    "reimburse Landlord for any damages, injuries, or losses to person or property "
    "caused by Tenant, Tenant's guests, any occupants, or any pets, including cost "
    "of repairs or service to the Property."
)
add_blank_line()
add_body(
    "48.    This indemnification obligation is independent of Plaintiff's other "
    "breach-of-contract claims and entitles Plaintiff to full reimbursement of all "
    "costs, expenses, and losses arising from Defendants' unauthorized pet and "
    "unauthorized alterations."
)

# Count V
add_blank_line()
add_centered("COUNT V: UNJUST ENRICHMENT (ALTERNATIVE THEORY)", bold=True)
add_blank_line()
add_body("49.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "50.    In the alternative, and to the extent the Lease or any provision "
    "thereof is found to be unenforceable as to any claim, Defendants were unjustly "
    "enriched by maintaining an unauthorized animal at the Property while refusing "
    "to pay the contractual animal charges due under the Lease."
)
add_blank_line()
add_body(
    "51.    Defendants received a benefit — the use of the Property for "
    "themselves and their unauthorized pet — for which they did not pay the "
    "agreed compensation.  It would be unjust for Defendants to retain that benefit "
    "without compensating Plaintiff."
)

# Count VI
add_blank_line()
add_centered("COUNT VI: DECLARATORY JUDGMENT", bold=True)
add_blank_line()
add_body("52.    Plaintiff incorporates by reference all preceding paragraphs.")
add_blank_line()
add_body(
    "53.    Under Chapter 37 of the Texas Civil Practice and Remedies Code "
    "(Uniform Declaratory Judgments Act), Plaintiff requests the Court to declare "
    "that:"
)
add_blank_line()
add_sub(
    "(a) Paragraph 9.B(2) of the Lease is a valid and enforceable provision "
    "entitling Plaintiff to recover an initial charge of $500.00 and $100.00 per "
    "day thereafter per animal for each day Defendants violated the Lease's animal "
    "restrictions;"
)
add_blank_line()
add_sub(
    "(b) the animal charges constitute additional rent under the Lease and are "
    "recoverable as liquidated damages;"
)
add_blank_line()
add_sub(
    "(c) Paragraph 27.B(4) of the Lease entitles Plaintiff to 18% annual "
    "interest, compounded annually, on all unpaid amounts from the date each "
    "amount became due; and"
)
add_blank_line()
add_sub(
    "(d) Defendants are jointly and severally liable for all amounts due "
    "under the Lease."
)
add_blank_line()
add_body(
    "54.    An actual and justiciable controversy exists between the parties "
    "regarding the enforceability of the daily animal charges and the total "
    "amount due."
)

# === VII. COLLATERAL ESTOPPEL ===
add_section_heading("VII. COLLATERAL ESTOPPEL")
add_body(
    "55.    The Eviction Judgment entered on June 18, 2026, in Cause No. "
    "CC2600291, is a final judgment on the merits.  The following issues were "
    "actually litigated and necessarily determined in that proceeding:"
)
add_blank_line()
add_sub(
    "(a) Defendants are the tenants under the Lease for the Property at "
    "1700 Clark Street, Commerce, Texas 75428;"
)
add_blank_line()
add_sub(
    "(b) Defendants kept an unauthorized dog at the Property in violation of "
    "Paragraph 9.A of the Lease;"
)
add_blank_line()
add_sub(
    "(c) Defendants caused or permitted unauthorized painting of the interior "
    "of the Property in violation of Paragraph 17.D(6) of the Lease; and"
)
add_blank_line()
add_sub(
    "(d) the foregoing conduct constitutes material non-compliance with the "
    "Lease under Paragraph 27.B."
)
add_blank_line()
add_body(
    "56.    Defendants had a full and fair opportunity to litigate these issues "
    "in the eviction proceedings, appeared in person, and announced ready for trial."
)
add_blank_line()
add_body(
    "57.    Plaintiff is entitled to the offensive use of collateral estoppel to "
    "preclude Defendants from re-litigating these issues.  See Sysco Food Servs., "
    "Inc. v. Trapnell, 890 S.W.2d 796 (Tex. 1994)."
)

# === VIII. DAMAGES ===
add_section_heading("VIII. DAMAGES")
add_body(
    "58.    As a result of Defendants' breaches of the Lease, Plaintiff has "
    "sustained damages in the following categories:"
)
add_blank_line()
add_sub(
    "(a) Unauthorized animal charges under Lease Paragraph 9.B(2): No less "
    "than $29,100.00 as of June 18, 2026, plus $100.00 per day for each "
    "additional day the violation continues;"
)
add_blank_line()
add_sub("(b) Attorney's fees incurred in the eviction proceedings: $6,540.00;")
add_blank_line()
add_sub(
    "(c) Court costs, filing fees, and service costs from the eviction "
    "proceedings: exact amount to be proven at trial;"
)
add_blank_line()
add_sub(
    "(d) Property damage and restoration costs (repainting, carpet cleaning, "
    "pet treatment, deodorizing, extermination, and related repairs): exact "
    "amount to be proven at trial;"
)
add_blank_line()
add_sub(
    "(e) Contractual interest at 18% per year, compounded annually, on all "
    "unpaid amounts from the date each became due (Lease Paragraph 27.B(4)); and"
)
add_blank_line()
add_sub(
    "(f) All other damages recoverable under the Lease and applicable law."
)

# === IX. ATTORNEY'S FEES ===
add_section_heading("IX. ATTORNEY'S FEES")
add_body(
    "59.    Plaintiff has been required to retain the services of Kelley | Clarke, "
    "P.C. to prosecute this action and has incurred or will incur reasonable and "
    "necessary attorney's fees in connection with this suit."
)
add_blank_line()
add_body(
    "60.    Plaintiff is entitled to recover its reasonable and necessary "
    "attorney's fees in this action under:"
)
add_blank_line()
add_sub("(a) Lease Paragraphs 27.B(5)(d)-(e) and 29;")
add_blank_line()
add_sub(
    "(b) Section 38.001 of the Texas Civil Practice and Remedies Code "
    "(breach of contract); and"
)
add_blank_line()
add_sub(
    "(c) Chapter 37 of the Texas Civil Practice and Remedies Code "
    "(declaratory judgment)."
)
add_blank_line()
add_body(
    "61.    Plaintiff presented its claim to Defendants and Defendants failed to "
    "tender payment within 30 days, as required by Section 38.002 of the Texas "
    "Civil Practice and Remedies Code."
)
add_blank_line()
add_body(
    "62.    In the event of an appeal, Plaintiff requests an award of conditional "
    "appellate attorney's fees in the following amounts, contingent on the outcome "
    "of the appeal:"
)
add_blank_line()
add_sub("(a) For an appeal to the Court of Appeals:  $____________;")
add_sub(
    "(b) For a petition for review to the Texas Supreme Court:  $____________; and"
)
add_sub(
    "(c) For briefing on the merits in the Texas Supreme Court:  $____________."
)

# === X. INTEREST ===
add_section_heading("X. INTEREST")
add_body(
    "63.    Plaintiff is entitled to prejudgment interest on all damages awarded "
    "herein at the contractual rate of 18% per year, compounded annually, as "
    "provided by Paragraph 27.B(4) of the Lease, or alternatively at the rate "
    "provided by Sections 304.003 and 304.104 of the Texas Finance Code."
)
add_blank_line()
add_body(
    "64.    Plaintiff is entitled to post-judgment interest at the applicable rate "
    "under Section 304.003 of the Texas Finance Code from the date of judgment "
    "until paid."
)

# === XI. PRAYER FOR RELIEF ===
add_section_heading("XI. PRAYER FOR RELIEF")
add_body(
    "WHEREFORE, Plaintiff R4U Ventures, LLC respectfully requests that, upon "
    "final hearing, this Court enter judgment against Defendants Brian Dorn and "
    "Travis Horn, jointly and severally, for the following relief:"
)
add_blank_line()
add_body(
    "1.     Actual damages in an amount no less than $29,100.00 for accrued "
    "unauthorized animal charges under Lease Paragraph 9.B(2), plus $100.00 "
    "per day for each additional day the violation continued after June 18, 2026;"
)
add_blank_line()
add_body(
    "2.     Damages in the amount of $6,540.00 for attorney's fees incurred in "
    "the eviction proceedings;"
)
add_blank_line()
add_body(
    "3.     Damages for property restoration costs, including but not limited to "
    "repainting, carpet cleaning, pet treatment, deodorizing, and extermination, "
    "in an amount to be proven at trial;"
)
add_blank_line()
add_body(
    "4.     Reasonable and necessary attorney's fees incurred in this action, "
    "including conditional appellate attorney's fees;"
)
add_blank_line()
add_body(
    "5.     Prejudgment interest on all damages at the contractual rate of 18% "
    "per year, compounded annually, from the date each amount became due;"
)
add_blank_line()
add_body("6.     Post-judgment interest at the applicable rate under Texas law;")
add_blank_line()
add_body(
    "7.     A declaration under Chapter 37, Texas Civil Practice and Remedies "
    "Code, that Paragraph 9.B(2) of the Lease is valid and enforceable, that the "
    "animal charges constitute additional rent recoverable as liquidated damages, "
    "and that Defendants are jointly and severally liable;"
)
add_blank_line()
add_body("8.     All court costs and costs of service; and")
add_blank_line()
add_body(
    "9.     All other and further relief, at law or in equity, to which Plaintiff "
    "may be justly entitled."
)

# === SIGNATURE BLOCK ===
add_blank_line(3)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("Respectfully submitted,")
add_blank_line()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("KELLEY | CLARKE, P.C.")
run.bold = True
add_blank_line(3)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.add_run("By: ________________________________")
add_blank_line()
sig_lines = [
    "Matthew M. Clarke",
    "State Bar No. ___________",
    "603 E. Broadway Street",
    "Prosper, Texas 75078",
    "Telephone: _______________",
    "E-mail: matt@kelleyclarke.com",
]
for line in sig_lines:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run(line)

add_blank_line()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("ATTORNEY FOR PLAINTIFF")
run.bold = True
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("R4U VENTURES, LLC")
run.bold = True

# === VERIFICATION ===
add_blank_line(2)
add_centered("VERIFICATION", bold=True, underline=True)
add_blank_line()
p = doc.add_paragraph()
p.add_run("STATE OF TEXAS").bold = True
p = doc.add_paragraph()
p.add_run("COUNTY OF __________").bold = True
add_blank_line()
add_body(
    "Before me, the undersigned notary public, on this day personally appeared "
    "_____________________, known to me (or proved to me on the oath of "
    "_____________________ or through _____________________ [description of "
    "identity card or other document]) to be the person whose name is subscribed "
    "to the foregoing instrument and acknowledged to me that he/she executed the "
    "same for the purposes and consideration therein expressed on behalf of R4U "
    "Ventures, LLC."
)
add_blank_line()
add_body(
    "Given under my hand and seal of office this ____ day of ___________, 2026."
)
add_blank_line(3)
add_body("______________________________")
add_body("Notary Public, State of Texas")

# Save
output_path = "/home/user/First-time/R4U_v_Dorn_Horn_Original_Petition.docx"
doc.save(output_path)
print(f"Word document saved to {output_path}")
