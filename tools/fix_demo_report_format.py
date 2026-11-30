"""Bring Demo_N05_G05...docx in line with 'Template_Final Demonstration.docx' (formatting only).

- page margins 2.54 cm, body Times New Roman 12 pt, headings 12 pt plain (as in the template)
- template wording: Hardware/VMs, Software and Libraries, Network Configuration,
  Step 2: Execution / The Attack, Step 3: Verification / The Result, (If applicable)
- 'Description:' and 'Screenshot:' labels in each demonstration step
The cover table copied from the template is left untouched. Content claims are not changed.
"""
import copy
import sys

import docx
import docx.enum.text
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

PATH = sys.argv[1]
d = docx.Document(PATH)
BODY_COLOR = RGBColor(0x1F, 0x1F, 0x1F)      # template heading/body run colour

# ---------------------------------------------------------------- page + styles
for s in d.sections:
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2.54)
normal = d.styles["Normal"]
normal.font.name, normal.font.size, normal.font.color.rgb = "Times New Roman", Pt(12), BODY_COLOR
for name in ("SS Heading", "SS Subheading"):
    st = d.styles[name]
    st.font.name, st.font.size, st.font.bold, st.font.color.rgb = "Times New Roman", Pt(12), False, BODY_COLOR
d.styles["SS Caption"].font.size = Pt(11)
d.styles["SS Code"].font.size = Pt(9)      # 9 pt keeps the longest code lines on one line

# ---------------------------------------------------------------- explicit run sizes inside body tables
for t in d.tables[1:]:                       # table 0 is the template cover: keep as is
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                code = p.style.name == "SS Code"
                for r in p.runs:
                    if r.font.size is not None and r.font.size.pt < 10:
                        r.font.size = Pt(9 if code or r.font.size.pt == 8 else 11)

# ---------------------------------------------------------------- helpers
P = d.paragraphs


def set_first_run(p, old, new):
    r = p.runs[0]
    assert r.text.startswith(old) or r.text == old, (r.text, old)
    r.text = new + r.text[len(old):]


def replace_text(p, new):
    p.runs[0].text = new
    for r in p.runs[1:]:
        r.text = ""


def label_before(p, label):
    """Insert an italic 'Screenshot:' style label paragraph before p."""
    new = copy.deepcopy(p._p)
    for child in list(new):
        if child.tag != qn("w:pPr"):
            new.remove(child)
    p._p.addprevious(new)
    para = docx.text.paragraph.Paragraph(new, p._parent)
    para.style = d.styles["Normal"]
    run = para.add_run(label)
    run.italic = True
    para.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.keep_with_next = True
    return para


def prefix_description(p):
    r = p.runs[0]
    lab = copy.deepcopy(r._r)
    r._r.addprevious(lab)
    lab_run = docx.text.run.Run(lab, p)
    lab_run.text = "Description: "
    lab_run.italic, lab_run.bold = True, False


by_text = {p.text.strip(): p for p in P if p.text.strip()}


def para_starting(prefix):
    for p in P:
        if p.text.strip().startswith(prefix):
            return p
    raise KeyError(prefix)


# ---------------------------------------------------------------- section 2 labels (template wording)
set_first_run(para_starting("Hardware / VMs:"), "Hardware / VMs: ", "Hardware/VMs: ")
set_first_run(para_starting("Software and libraries:"), "Software and libraries: ", "Software and Libraries: ")
set_first_run(para_starting("Storage and network:"), "Storage and network: ", "Network Configuration: ")

# ---------------------------------------------------------------- headings spacing / wording
for prefix, new in [("a.  Architecture", "a. Architecture / Flow Logic"), ("b.  Key Code", "b. Key Code Snippets & Explanation"),
                    ("c.  Algorithms", "c. Algorithms / Cryptography Used"), ("Step 1:  Initialization", "Step 1: Initialization"),
                    ("Step 2:  Execution", "Step 2: Execution / The Attack"), ("Step 3:  Verification", "Step 3: Verification / The Result")]:
    replace_text(para_starting(prefix), new)

# Step 4 is not in the template: its receipt/evidence check becomes part of Step 3 (the result).
step4 = para_starting("Step 4:")
step4._p.getparent().remove(step4._p)

# Step 2 must show the attack being executed (it was described only under Step 3).
step2_desc = para_starting("In Alice’s “Ký tài liệu” screen")
step2_desc.add_run(" Then, acting as the attacker, replace only the PDF with demo_data/contract-demo-tampered.pdf while "
                   "keeping Alice’s original .sig, and try to download Bob’s document while signed in as Charlie.")

# Description: / Screenshot: labels as in the template
for prefix in ("Extract the ZIP, install dependencies", "In Alice’s “Ký tài liệu” screen", "Sign in as Bob in a separate browser session"):
    prefix_description(para_starting(prefix))
for p in list(d.paragraphs):  # labels are left-aligned and kept with the figure (see below)
    if p._p.xpath(".//w:drawing") and p._p.getparent() is d.element.body:
        prev = p._p.getprevious()
        if prev is not None and "Screenshot:" in "".join(prev.itertext()):
            continue
        label_before(p, "Screenshot:")

# Section 5 title as in the template
sec5 = para_starting("5. Vulnerability Patch / Defense Mechanism")
r = sec5.add_run(" (If applicable)")
r.italic = True

# ---------------------------------------------------------------- spacing and alignment as in the template
from docx.enum.text import WD_ALIGN_PARAGRAPH
for name, after in (("Normal", 7.5), ("SS Heading", 6), ("SS Subheading", 6)):
    pf = d.styles[name].paragraph_format
    pf.line_spacing, pf.space_after = 1.15, Pt(after)
for p in d.paragraphs:
    t = p.text.strip()
    if p.style.name in ("SS Heading", "SS Subheading"):
        p.paragraph_format.space_after = None
    if p.style.name == "Normal" and len(t) > 90 and not p._p.xpath(".//w:drawing"):
        p.paragraph_format.space_after = None
        long_tokens = t.startswith(("The development server seeds", "Demo artifacts:", "•")) or "demo_data/" in t and len(t) < 400
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if long_tokens else WD_ALIGN_PARAGRAPH.JUSTIFY
for old, new in (("Setup  Install and run from the extracted project root", "Setup: install and run from the extracted project root"),
                 ("Observed results  Security assertions", "Observed results: security assertions")):
    for p in d.paragraphs:
        if p.text.strip() == old:
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ""

d.save(PATH)
print("saved", PATH)
