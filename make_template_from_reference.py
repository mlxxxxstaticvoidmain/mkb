import sys
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

HERE = Path(__file__).resolve().parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "reference_act.docx"
OUT = HERE / "docx_templates" / "act_mkb_peredacha.docx"

if not SRC.exists():
    raise SystemExit(
        "Не найден эталонный акт. Укажите путь аргументом:\n"
        "  python make_template_from_reference.py путь\\к\\акту.docx"
    )


def replace_in_paragraph(paragraph, replacements):
    # simple case: replace within runs
    for run in paragraph.runs:
        for old, new in replacements:
            if old in run.text:
                run.text = run.text.replace(old, new)
    # if still not fully replaced (split across runs), rebuild
    full = "".join(r.text for r in paragraph.runs)
    new_full = full
    for old, new in replacements:
        new_full = new_full.replace(old, new)
    if new_full != full and "{{" in full and "{{" not in "".join(r.text for r in paragraph.runs):
        # fallback: put into first run
        if paragraph.runs:
            paragraph.runs[0].text = new_full
            for r in paragraph.runs[1:]:
                r.text = ""


def set_cell_text_keep_style(cell, text):
    paras = cell.paragraphs
    if not paras:
        cell.text = text
        return
    p = paras[0]
    if p.runs:
        # keep first run formatting
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        r = p.add_run(text)
    # remove extra paragraphs
    for extra in paras[1:]:
        el = extra._element
        el.getparent().remove(el)


doc = Document(str(SRC))

# Paragraph replacements
para_repls = [
    ("Мишунин Михаил Александрович", "{{ISSUER_FIO}}"),
    ("Селивантьев Сергей Юрьевич", "{{RECIPIENT_FIO}}"),
    ("04.12.2026", "{{ACT_DATE}}"),
]
for p in doc.paragraphs:
    replace_in_paragraph(p, para_repls)

# Table 0: info
info = doc.tables[0]
# r0c1 = recipient fio
set_cell_text_keep_style(info.rows[0].cells[1], "{{RECIPIENT_FIO}}")
# r1c1 = address: two paragraphs (department address + workplace line)
cell = info.rows[1].cells[1]


def set_para_text(p, text):
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


set_para_text(cell.paragraphs[0], "{{DEPARTMENT_ADDRESS}}")
for r in cell.paragraphs[0].runs:
    r.font.size = Pt(7)

if len(cell.paragraphs) > 1:
    set_para_text(cell.paragraphs[1], "{{RECIPIENT_WORKPLACE}}")
else:
    p = cell.add_paragraph()
    p.add_run("{{RECIPIENT_WORKPLACE}}")
for r in cell.paragraphs[1].runs:
    r.font.size = Pt(8)

# Make the equipment table inline: floating tables don't push the signature block down,
# so "Передал" can overlap newly added equipment rows.
items_table = doc.tables[1]
tblPr = items_table._tbl.tblPr
tblpPr = tblPr.find(qn('w:tblpPr'))
if tblpPr is not None:
    tblPr.remove(tblpPr)
tblOverlap = tblPr.find(qn('w:tblOverlap'))
if tblOverlap is not None:
    tblPr.remove(tblOverlap)

# Remove empty spacer paragraphs after the equipment table: with a growing table they
# can spill onto a second page and create a blank page.
body = doc.element.body
equip_el = items_table._tbl
seen_equip = False
for child in list(body.iterchildren()):
    if child is equip_el:
        seen_equip = True
        continue
    if seen_equip and child.tag == qn('w:p'):
        text = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t'))).strip()
        if not text:
            body.remove(child)
        else:
            break

# Remove a trailing empty paragraph after the signatures (can also create a blank page)
for child in reversed(list(body.iterchildren())):
    if child.tag == qn('w:sectPr'):
        continue
    if child.tag == qn('w:p'):
        text = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t'))).strip()
        if not text:
            body.remove(child)
    break

# Small spacing before the "Передал" block
for p in doc.paragraphs:
    if p.text.strip().startswith('Передал:'):
        p.paragraph_format.space_before = Pt(14)
        break

# r2c0 contains "Номер заявки: SC-65345645" - replace only the number part
p = info.rows[2].cells[0].paragraphs[0]
replace_in_paragraph(p, [("SC-65345645", "{{REQUEST_NUMBER}}")])

# r3c1 storage - leave empty but ensure placeholder possible? no, keep empty
set_cell_text_keep_style(info.rows[3].cells[1], "{{STORAGE}}")

# Table 1: equipment
items = doc.tables[1]
# Swap serial/inventory header order: serial first, then inventory
set_cell_text_keep_style(items.rows[0].cells[3], "Серийный номер")
set_cell_text_keep_style(items.rows[0].cells[4], "Инвентарный № номер")

# Replace data row (row 1) with template placeholders, preserving cell formatting
template_row = items.rows[1]
mapping = {
    0: "{{I}}",
    1: "{{ITEM_TYPE}}",
    2: "{{ITEM_NAME}}",
    3: "{{ITEM_SERIAL}}",
    4: "{{ITEM_INVENTORY}}",
    5: "{{ITEM_QTY}}",
}
for ci, val in mapping.items():
    set_cell_text_keep_style(template_row.cells[ci], val)

OUT.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT))
print(OUT)
