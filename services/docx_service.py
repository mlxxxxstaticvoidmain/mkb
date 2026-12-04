import copy
import io
import re
from datetime import datetime
from pathlib import Path

from docx import Document


PLACEHOLDER_RE = re.compile(r"\{\{\s*([A-Z0-9_]+)\s*\}\}")


DISPLAY_NAMES = {
    "act_mkb_peredacha": "Акт приема-передачи (МКБ, Приложение 2)",
    "act_vydacha": "Акт приема-передачи оборудования",
    "act_vozvrat": "Акт возврата оборудования",
    "act_zamena": "Акт замены оборудования/периферии",
}


def list_templates(templates_dir: Path) -> list[dict]:
    templates_dir.mkdir(parents=True, exist_ok=True)
    items = []
    for p in sorted(templates_dir.glob("*.docx")):
        if p.name.startswith("~$"):
            continue
        name = DISPLAY_NAMES.get(p.stem, p.stem.replace("_", " ").replace("-", " ").strip().capitalize())
        items.append({"id": p.stem, "name": name, "filename": p.name})
    return items


def _paragraph_text(paragraph) -> str:
    return "".join(run.text for run in paragraph.runs)


def _replace_in_paragraph(paragraph, mapping: dict[str, str]) -> None:
    # Fast path: no placeholders
    text = paragraph.text
    if "{{" not in text:
        return

    # Try replacing inside individual runs first (preserves formatting when placeholder is in one run)
    for run in paragraph.runs:
        for key, value in mapping.items():
            token = "{{" + key + "}}"
            if token in run.text:
                run.text = run.text.replace(token, value)

    # Handle placeholders split across runs
    remaining = paragraph.text
    if "{{" not in remaining:
        return

    full = "".join(run.text for run in paragraph.runs)
    replaced = full
    for key, value in mapping.items():
        replaced = replaced.replace("{{" + key + "}}", value)
        replaced = replaced.replace("{{ " + key + " }}", value)
    if replaced == full:
        return

    if not paragraph.runs:
        paragraph.add_run(replaced)
        return
    paragraph.runs[0].text = replaced
    for run in paragraph.runs[1:]:
        run.text = ""


def _replace_in_container(container, mapping: dict[str, str]) -> None:
    for paragraph in container.paragraphs:
        _replace_in_paragraph(paragraph, mapping)
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                _replace_in_container(cell, mapping)


def _replace_everywhere(doc: Document, mapping: dict[str, str]) -> None:
    _replace_in_container(doc, mapping)
    for section in doc.sections:
        for hdr in [section.header, section.first_page_header, section.even_page_header]:
            if hdr is not None:
                _replace_in_container(hdr, mapping)
        for ftr in [section.footer, section.first_page_footer, section.even_page_footer]:
            if ftr is not None:
                _replace_in_container(ftr, mapping)


def _find_item_template_row(table):
    """Find a row that contains item placeholders. Returns index or None."""
    markers = {"{{ITEM_NAME}}", "{{ITEM_SERIAL}}", "{{ITEM_INVENTORY}}", "{{I}}", "{{ITEM_QTY}}"}
    for idx, row in enumerate(table.rows):
        row_text = " ".join(cell.text for cell in row.cells)
        if any(m in row_text for m in markers):
            return idx
    return None


def _set_cell_text(cell, text: str) -> None:
    # Preserve first paragraph/run style where possible
    if not cell.paragraphs:
        cell.text = text
        return
    para = cell.paragraphs[0]
    if para.runs:
        para.runs[0].text = text
        for r in para.runs[1:]:
            r.text = ""
    else:
        para.text = text
    # clear extra paragraphs
    for extra in cell.paragraphs[1:]:
        p = extra._element
        p.getparent().remove(p)


def _fill_items(doc: Document, items: list[dict]) -> None:
    for table in doc.tables:
        template_idx = _find_item_template_row(table)
        if template_idx is None:
            continue
        template_row = table.rows[template_idx]
        tbody = table._tbl
        anchor = template_row._tr
        new_rows = []
        for _ in items:
            new_tr = copy.deepcopy(template_row._tr)
            anchor.addnext(new_tr)
            anchor = new_tr
            new_rows.append(new_tr)

        # Remove original template row
        tbody.remove(template_row._tr)

        # Fill new rows
        from docx.table import _Row

        for i, (tr, item) in enumerate(zip(new_rows, items), start=1):
            row = _Row(tr, table)
            values = {
                "{{I}}": str(i),
                "{{ITEM_TYPE}}": str(item.get("type", "")),
                "{{ITEM_NAME}}": str(item.get("name", "")),
                "{{ITEM_SERIAL}}": str(item.get("serial", "")),
                "{{ITEM_INVENTORY}}": str(item.get("inventory", "")),
                "{{ITEM_QTY}}": str(item.get("qty", "1")),
                "{{ITEM_NOTE}}": str(item.get("note", "")),
            }
            for cell in row.cells:
                txt = cell.text
                for k, v in values.items():
                    txt = txt.replace(k, v)
                    txt = txt.replace(k.replace("{{", "{{ ").replace("}}", " }}"), v)
                if txt != cell.text:
                    _set_cell_text(cell, txt)

        if not items:
            # Keep table valid with a single empty row
            empty_tr = copy.deepcopy(template_row._tr)
            tbody.append(empty_tr)
            from docx.table import _Row as _Row2

            empty_row = _Row2(empty_tr, table)
            for cell in empty_row.cells:
                _set_cell_text(cell, "")
        return  # fill first matching table only


def build_mapping(data: dict) -> dict[str, str]:
    today = datetime.now()
    raw_date = (data.get("act_date") or "").strip()
    formatted_date = raw_date
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            formatted_date = datetime.strptime(raw_date, fmt).strftime("%d.%m.%Y")
            break
        except ValueError:
            pass
    if not formatted_date:
        formatted_date = today.strftime("%d.%m.%Y")

    location = str(data.get("location", "")).strip()
    workplace = str(data.get("recipient_workplace", "")).strip()
    department_address = str(data.get("department_address", "")).strip()
    if not department_address:
        # If only workplace is provided, use it as the address and don't duplicate it below
        department_address = workplace
        workplace = ""
    if not location:
        location = workplace

    mapping = {
        "ACT_NUMBER": str(data.get("act_number", "")).strip(),
        "ACT_DATE": formatted_date,
        "CITY": str(data.get("city", "Москва")).strip() or "Москва",
        "ORG": str(data.get("org", 'ПАО "МКБ"')).strip() or 'ПАО "МКБ"',
        "REQUEST_NUMBER": str(data.get("request_number", "")).strip(),
        "ISSUER_FIO": str(data.get("issuer_fio", "")).strip(),
        "ISSUER_POSITION": str(data.get("issuer_position", "")).strip(),
        "ISSUER_DEPT": str(data.get("issuer_dept", "")).strip(),
        "RECIPIENT_FIO": str(data.get("recipient_fio", "")).strip(),
        "RECIPIENT_POSITION": str(data.get("recipient_position", "")).strip(),
        "RECIPIENT_DEPT": str(data.get("recipient_dept", "")).strip(),
        "RECIPIENT_WORKPLACE": workplace,
        "RECIPIENT_LOGIN": str(data.get("recipient_login", "")).strip(),
        "LOCATION": location,
        "WORKPLACE": workplace,
        "DEPARTMENT_ADDRESS": department_address,
        "STORAGE": str(data.get("storage", "")).strip(),
        "REASON": str(data.get("reason", "")).strip(),
        "COMMENT": str(data.get("comment", "")).strip(),
    }
    return mapping


def generate_docx(template_path: Path, data: dict) -> bytes:
    doc = Document(str(template_path))
    items = data.get("items") or []
    _fill_items(doc, items)

    mapping = build_mapping(data)
    # Also replace any leftover item placeholders with empty
    for k in ["I", "ITEM_TYPE", "ITEM_NAME", "ITEM_SERIAL", "ITEM_INVENTORY", "ITEM_QTY", "ITEM_NOTE"]:
        mapping.setdefault(k, "")
    _replace_everywhere(doc, mapping)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
