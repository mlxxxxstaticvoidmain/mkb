import os
import re
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from io import BytesIO

from services.docx_service import generate_docx, list_templates

BASE_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "docx_templates"
OUTPUT_DIR = BASE_DIR / "output"

app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    return name[:180] or "act"


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/templates")
def api_templates():
    return jsonify({"templates": list_templates(TEMPLATES_DIR)})


@app.post("/api/generate")
def api_generate():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify({"error": "Некорректный запрос."}), 400

    template_id = str(payload.get("template_id", "")).strip()
    if not template_id:
        return jsonify({"error": "Выберите шаблон акта."}), 400

    template_path = (TEMPLATES_DIR / f"{template_id}.docx").resolve()
    if not str(template_path).startswith(str(TEMPLATES_DIR.resolve())) or not template_path.exists():
        return jsonify({"error": "Шаблон не найден."}), 404

    items = payload.get("items") or []
    clean_items = []
    for it in items:
        if not isinstance(it, dict):
            continue
        name = str(it.get("name", "")).strip()
        serial = str(it.get("serial", "")).strip()
        inventory = str(it.get("inventory", "")).strip()
        qty = str(it.get("qty", "1")).strip() or "1"
        note = str(it.get("note", "")).strip()
        if not any([name, serial, inventory, note]):
            continue
        clean_items.append({"name": name, "serial": serial, "inventory": inventory, "qty": qty, "note": note})

    data = {
        "act_number": payload.get("act_number", ""),
        "act_date": payload.get("act_date", ""),
        "city": payload.get("city", "Москва"),
        "org": payload.get("org", 'ПАО "МКБ"'),
        "request_number": payload.get("request_number", ""),
        "issuer_fio": payload.get("issuer_fio", ""),
        "issuer_position": payload.get("issuer_position", ""),
        "issuer_dept": payload.get("issuer_dept", ""),
        "recipient_fio": payload.get("recipient_fio", ""),
        "recipient_position": payload.get("recipient_position", ""),
        "recipient_dept": payload.get("recipient_dept", ""),
        "recipient_login": payload.get("recipient_login", ""),
        "location": payload.get("location", ""),
        "reason": payload.get("reason", ""),
        "comment": payload.get("comment", ""),
        "items": clean_items,
    }

    try:
        content = generate_docx(template_path, data)
    except Exception as e:
        return jsonify({"error": f"Ошибка генерации документа: {e}"}), 500

    act_no = sanitize_filename(str(data.get("act_number") or "b_n"))
    recipient = sanitize_filename(str(data.get("recipient_fio") or "sotrudnik"))
    date_part = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"Akt_{act_no}_{recipient}_{date_part}.docx"

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    (OUTPUT_DIR / filename).write_bytes(content)

    return send_file(
        BytesIO(content),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        as_attachment=True,
        download_name=filename,
    )


if __name__ == "__main__":
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    app.run(host="127.0.0.1", port=5000, debug=True)
