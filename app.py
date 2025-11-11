#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Flask app: สร้าง QR codes จาก Excel และให้หน้าเว็บดู/แก้ไขข้อมูล
รองรับหลายชื่อคอลัมน์หลักอัตโนมัติ
มือถือเครื่องอื่นสามารถสแกน QR Code ได้โดยไม่ต้องแก้ IP
"""
import os
import re
import zipfile
import tempfile
import logging
import socket
from pathlib import Path
from flask import Flask, request, render_template_string, redirect, send_file, url_for, abort
import pandas as pd
import qrcode
from werkzeug.utils import secure_filename

# ---------------- Configuration ----------------
EXCEL_PATH = Path("Smart.xlsx")   # ไฟล์ Excel ของคุณ
OUTPUT_DIR = Path("qr_images")    # โฟลเดอร์สำหรับ QR images
ZIP_PATH = Path("qr_codes.zip")   # ไฟล์ ZIP สำหรับดาวน์โหลด

QR_BOX_SIZE = 8
QR_BORDER = 4
QR_ERROR = qrcode.constants.ERROR_CORRECT_M

TARGET_COL = "รหัสเครื่องมือ"
PORT = 5000

# ---------------- Helpers ----------------
def get_pc_ip():
    """ดึง IP ของเครื่อง PC อัตโนมัติ"""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        # connect ไป Google DNS เพื่อหา IP ภายใน
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = "127.0.0.1"
    finally:
        s.close()
    return ip

def clean_filename(name: str) -> str:
    name = str(name)
    name = secure_filename(name)
    name = re.sub(r"\s+", "_", name)
    return name[:120]

def read_excel(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"ไม่พบไฟล์ Excel ที่ {path}")
    df = pd.read_excel(path, dtype=str)
    return df

def ensure_target_col(df: pd.DataFrame, target_col: str) -> str:
    candidate_cols = [
        "รหัสเครื่องมือ",
        "รหัสเครื่องมือห้องปฏิบัติการ",
        "AssetID"
    ]
    for col in candidate_cols:
        for df_col in df.columns:
            if df_col.strip().replace(" ", "").lower() == col.replace(" ", "").lower():
                logging.info("ใช้คอลัมน์หลัก: %s", df_col)
                return df_col
    raise ValueError(f"ไม่พบคอลัมน์หลัก! คอลัมน์ที่มี: {df.columns.tolist()}")

def atomic_save_excel(df: pd.DataFrame, path: Path):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp_name = tmp.name
    try:
        df.to_excel(tmp_name, index=False)
        os.replace(tmp_name, str(path))
    finally:
        if os.path.exists(tmp_name):
            try:
                os.remove(tmp_name)
            except OSError:
                pass

def generate_qr_image(url: str):
    qr = qrcode.QRCode(
        version=1,
        error_correction=QR_ERROR,
        box_size=QR_BOX_SIZE,
        border=QR_BORDER
    )
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    return img

def create_all_qr(df: pd.DataFrame, target_col: str, base_url: str):
    qr_files = []
    for i, row in df.iterrows():
        code = row.get(target_col, "")
        if pd.isna(code) or str(code).strip() == "":
            filename = f"{i+1}_empty.png"
            img = generate_qr_image(base_url + "EMPTY")
        else:
            code_str = str(code).strip()
            url = f"{base_url}{code_str}"
            img = generate_qr_image(url)
            filename = f"{i+1}_{clean_filename(code_str)}.png"
        outpath = OUTPUT_DIR / filename
        img.save(outpath)
        qr_files.append(str(outpath))
    return qr_files

def make_zip(file_paths, zip_path: Path):
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in file_paths:
            zf.write(p, arcname=os.path.basename(p))
    return zip_path

# ---------------- Templates ----------------
INDEX_TEMPLATE = """<!doctype html>
<html>
<head><title>QR Tools</title></head>
<body>
<h2>รายชื่อเครื่องมือ</h2>
<a href="{{ url_for('regenerate') }}">Regenerate QR / ZIP</a> |
<a href="{{ url_for('download_zip') }}">Download ZIP</a>
<table border="1" cellpadding="4" cellspacing="0">
<tr>
<th>{{ target_col }}</th>
{% for col in extra_cols %}<th>{{ col }}</th>{% endfor %}
<th>QR Code</th>
<th>แก้ไข</th>
</tr>
{% for row in rows %}
<tr>
<td>{{ row[target_col] }}</td>
{% for col in extra_cols %}<td>{{ row[col] }}</td>{% endfor %}
<td>
{% if row._qr_file %}
<img src="{{ url_for('serve_image', filename=row._qr_file) }}" width="100">
{% else %}None{% endif %}
</td>
<td><a href="{{ url_for('tool_view') }}?id={{ row[target_col] }}">Edit</a></td>
</tr>
{% endfor %}
</table>
</body>
</html>
"""

TOOL_TEMPLATE = """<!doctype html>
<html>
<head><title>Edit Tool {{ tool_id }}</title></head>
<body>
<h2>แก้ไขเครื่องมือ {{ tool_id }}</h2>
<form method="post">
<table border="1" cellpadding="4" cellspacing="0">
{% for k, v in row.items() %}
<tr><td>{{ k }}</td><td><input type="text" name="{{ k }}" value="{{ v }}"></td></tr>
{% endfor %}
</table>
<button type="submit">Save</button>
</form>
{% if img_src %}
<h3>QR Code</h3>
<img src="{{ img_src }}" width="150">
<p>URL: <a href="{{ qr_url }}">{{ qr_url }}</a></p>
{% endif %}
<p><a href="{{ url_for('index') }}">Back</a></p>
</body>
</html>
"""

# ---------------- Setup ----------------
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
app = Flask(__name__)
PC_IP = get_pc_ip()
BASE_URL = f"http://{PC_IP}:{PORT}/tool?id="

# ---------------- Routes ----------------
@app.route("/")
def index():
    try:
        df = read_excel(EXCEL_PATH)
        actual_col = ensure_target_col(df, TARGET_COL)
    except Exception as e:
        return f"<h3>❌ Error: {e}</h3>", 500

    extra_cols = [c for c in df.columns if c != actual_col]
    rows = []
    for _, row in df.iterrows():
        rowd = row.to_dict()
        code = str(rowd.get(actual_col, "")).strip()
        if code == "" or code.lower() == "nan":
            rowd["_qr_file"] = None
        else:
            possible = list(OUTPUT_DIR.glob(f"*{clean_filename(code)}*.png"))
            rowd["_qr_file"] = Path(possible[0]).name if possible else None
        rows.append(rowd)

    return render_template_string(INDEX_TEMPLATE, rows=rows, target_col=actual_col, extra_cols=extra_cols)

@app.route("/regenerate")
def regenerate():
    try:
        df = read_excel(EXCEL_PATH)
        actual_col = ensure_target_col(df, TARGET_COL)
    except Exception as e:
        return f"❌ อ่านไฟล์ล้มเหลว: {e}", 500

    file_paths = create_all_qr(df, actual_col, BASE_URL)
    make_zip(file_paths, ZIP_PATH)
    return redirect(url_for("index"))

@app.route("/download_zip")
def download_zip():
    if not ZIP_PATH.exists():
        return "<h3>❌ ยังไม่มีไฟล์ ZIP</h3>", 404
    return send_file(str(ZIP_PATH), as_attachment=True, download_name=ZIP_PATH.name)

@app.route("/images/<path:filename>")
def serve_image(filename):
    path = OUTPUT_DIR / filename
    if not path.exists():
        matches = list(OUTPUT_DIR.glob(f"*{filename}*"))
        if matches:
            path = matches[0]
        else:
            abort(404)
    return send_file(str(path), mimetype="image/png")

@app.route("/tool", methods=["GET", "POST"])
def tool_view():
    tool_id = request.args.get("id", "")
    if not tool_id:
        return "<h3>❌ กรุณาระบุ ?id=...</h3>", 400
    try:
        df = read_excel(EXCEL_PATH)
        actual_col = ensure_target_col(df, TARGET_COL)
    except Exception as e:
        return f"<h3>❌ อ่านไฟล์ล้มเหลว: {e}</h3>", 500

    matches = df[df[actual_col].astype(str) == str(tool_id)]
    if matches.empty:
        return f"<h3>❌ ไม่พบข้อมูลรหัส {tool_id}</h3>", 404
    idx = matches.index[0]

    if request.method == "POST":
        for col in df.columns:
            if col in request.form:
                df.at[idx, col] = request.form[col]
        atomic_save_excel(df, EXCEL_PATH)
        code_val = str(df.at[idx, actual_col]).strip()
        if code_val:
            img = generate_qr_image(BASE_URL + code_val)
            filename = f"{idx+1}_{clean_filename(code_val)}.png"
            img.save(OUTPUT_DIR / filename)
            make_zip([str(p) for p in OUTPUT_DIR.glob("*.png")], ZIP_PATH)
        return redirect(f"/tool?id={tool_id}")

    row = df.loc[idx].to_dict()
    code_val = str(row.get(actual_col, "")).strip()
    qr_file = None
    qr_url = None
    img_src = None
    if code_val:
        matches = list(OUTPUT_DIR.glob(f"*{clean_filename(code_val)}*.png"))
        if matches:
            qr_file = Path(matches[0]).name
            qr_url = BASE_URL + code_val
            img_src = url_for("serve_image", filename=qr_file)

    return render_template_string(TOOL_TEMPLATE, row=row, tool_id=tool_id, qr_url=qr_url, img_src=img_src)

# ---------------- Run ----------------
if __name__ == "__main__":
    logging.info("Starting Flask app. Excel path = %s", EXCEL_PATH)
    try:
        df0 = read_excel(EXCEL_PATH)
        actual_col = ensure_target_col(df0, TARGET_COL)
        if not list(OUTPUT_DIR.glob("*.png")):
            logging.info("สร้าง QR images จาก Excel ครั้งแรก...")
            create_all_qr(df0, actual_col, BASE_URL)
            make_zip([str(p) for p in OUTPUT_DIR.glob("*.png")], ZIP_PATH)
    except Exception as e:
        logging.warning("เตรียมไฟล์เริ่มต้นพบปัญหา: %s", e)

    app.run(debug=True, host="0.0.0.0", port=PORT)
