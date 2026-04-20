from flask import Flask, render_template, request, redirect, url_for, send_file, flash
from openpyxl import load_workbook
import os
from datetime import datetime

app = Flask(__name__)
app.secret_key = "simple-secret-key"

UPLOAD_FOLDER = "uploads"
SYSTEMS = [
    "SAP","AD","Email","VPN","CRM","HR","ERP","NAS","BO","MES",
    "OA","Portal","BI","Payroll","EIP","DMS","WMS","POS","Helpdesk","Others"
]

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
for s in SYSTEMS:
    os.makedirs(os.path.join(UPLOAD_FOLDER, s), exist_ok=True)

def read_excel_preview(filepath, max_rows=100):
    wb = load_workbook(filepath, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        return "<p>Excel 沒有資料</p>"

    headers = ["" if h is None else str(h) for h in rows[0]]
    body_rows = rows[1:max_rows+1]

    html = ['<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;width:100%;">']
    html.append("<tr>" + "".join(f"<th>{h}</th>" for h in headers) + "</tr>")
    for row in body_rows:
        html.append("<tr>" + "".join(f"<td>{'' if v is None else v}</td>" for v in row) + "</tr>")
    html.append("</table>")
    return "".join(html)

@app.route("/")
def index():
    systems = []
    for s in SYSTEMS:
        path = os.path.join(UPLOAD_FOLDER, s)
        files = sorted([f for f in os.listdir(path) if f.lower().endswith(".xlsx")])
        systems.append({
            "name": s,
            "count": len(files),
            "latest": files[-1] if files else "-"
        })
    return render_template("index.html", systems=systems)

@app.route("/system/<name>", methods=["GET", "POST"])
def system(name):
    if name not in SYSTEMS:
        return "System not found", 404

    path = os.path.join(UPLOAD_FOLDER, name)

    if request.method == "POST":
        file = request.files.get("file")
        if file and file.filename:
            filename = datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"
            file.save(os.path.join(path, filename))
            flash("上傳成功")
            return redirect(url_for("system", name=name))

    files = sorted([f for f in os.listdir(path) if f.lower().endswith(".xlsx")], reverse=True)
    preview_html = None
    latest_file = files[0] if files else None

    if latest_file:
        preview_html = read_excel_preview(os.path.join(path, latest_file))

    return render_template("system.html", name=name, files=files, latest_file=latest_file, preview_html=preview_html)

@app.route("/download/<system>/<filename>")
def download(system, filename):
    return send_file(os.path.join(UPLOAD_FOLDER, system, filename), as_attachment=True)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
