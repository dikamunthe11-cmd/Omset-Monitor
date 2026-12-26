import os, io, csv
from datetime import datetime, time
from zoneinfo import ZoneInfo
from functools import wraps

import requests
from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "change-this-secret-before-deploy")
DASHBOARD_PASSWORD = os.environ.get("DASHBOARD_PASSWORD", "")
LAST_RESULTS = []
LAST_START = ""
LAST_END = ""

PROVIDERS = {
    "LunaQRIS": ("https://lunaqris.com/api/adm-super/transaction/summary", "LUNAQRIS_TOKEN"),
    "QRIS Elite": ("https://qriselite.com/api/adm-super/transaction/summary", "QRISELITE_TOKEN"),
    "QRIS MVP": ("https://qrismvp.com/api/adm-super/transaction/summary", "QRISMVP_TOKEN"),
    "QRIS KD": ("https://qriskd.com/api/adm-super/transaction/summary", "QRISKD_TOKEN"),
}

def login_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapped

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if DASHBOARD_PASSWORD and request.form.get("password") == DASHBOARD_PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("index"))
        flash("Password salah atau DASHBOARD_PASSWORD belum diatur.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def index():
    configured = {name: bool(os.environ.get(env_name)) for name, (_, env_name) in PROVIDERS.items()}
    return render_template("index.html", providers=PROVIDERS.keys(), configured=configured)

def parse_users(upload):
    if not upload or not upload.filename:
        raise ValueError("Upload file CSV daftar toko terlebih dahulu.")
    content = upload.read().decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(content))
    if not reader.fieldnames or not {"user_id", "nama_toko"}.issubset(set(reader.fieldnames)):
        raise ValueError("Header CSV wajib: user_id,nama_toko")
    users = []
    for row in reader:
        uid = (row.get("user_id") or "").strip()
        name = (row.get("nama_toko") or "").strip()
        if not uid or not name:
            continue
        users.append({"user_id": int(uid), "nama_toko": name})
    if not users:
        raise ValueError("Tidak ada data toko valid di CSV.")
    return users

@app.route("/run", methods=["POST"])
@login_required
def run_report():
    try:
        users = parse_users(request.files.get("stores"))
        start_date = datetime.strptime(request.form["date_start"], "%Y-%m-%d").date()
        end_date = datetime.strptime(request.form["date_end"], "%Y-%m-%d").date()
        if end_date < start_date:
            raise ValueError("Tanggal akhir tidak boleh lebih awal dari tanggal mulai.")
    except Exception as exc:
        flash(str(exc), "error")
        return redirect(url_for("index"))

    tz = ZoneInfo("Asia/Jakarta")
    start_ts = int(datetime.combine(start_date, time.min, tzinfo=tz).timestamp())
    end_ts = int(datetime.combine(end_date, time.max, tzinfo=tz).timestamp())
    results = []
    for provider, (base_url, token_env) in PROVIDERS.items():
        token = os.environ.get(token_env, "").strip()
        if not token:
            for user in users:
                results.append({"provider": provider, **user, "revenue": None, "status": "TOKEN BELUM DIATUR", "detail": f"Environment {token_env} kosong"})
            continue
        for user in users:
            payload = {
                "field": "", "orderedIdList": None, "page": 1, "size": 20,
                "search": None, "user_id": user["user_id"], "user_name": user["nama_toko"],
                "dateEnd": end_ts, "dateEndString": end_date.strftime("%-d-%m-%Y") if os.name != "nt" else end_date.strftime("%#d-%m-%Y"),
                "dateStart": start_ts, "dateStartString": start_date.strftime("%-d-%m-%Y") if os.name != "nt" else start_date.strftime("%#d-%m-%Y"),
                "qrisAccountId": None, "qrisAccountName": None, "sortBy": "",
                "pending": None, "success": None, "status": None, "transactionIds": None,
                "filterEnum": None, "tokoId": None, "status_db": None, "cutoff": None
            }
            try:
                response = requests.post(
                    f"{base_url}?user_id={user['user_id']}",
                    headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
                    json=payload, timeout=30
                )
                if response.status_code != 200:
                    results.append({"provider": provider, **user, "revenue": None, "status": f"HTTP {response.status_code}", "detail": response.text[:300]})
                    continue
                data = response.json()
                revenue = data["content"]["revenue"]
                revenue_int = int(float(revenue))
                results.append({"provider": provider, **user, "revenue": revenue_int, "status": "BERHASIL", "detail": ""})
            except Exception as exc:
                results.append({"provider": provider, **user, "revenue": None, "status": "ERROR", "detail": str(exc)[:300]})

    wb = Workbook()
    ws = wb.active
    ws.title = "Revenue"
    ws.append(["Provider", "User ID", "Nama Toko", "Revenue", "Status", "Detail"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for item in results:
        ws.append([item["provider"], item["user_id"], item["nama_toko"], item["revenue"], item["status"], item["detail"]])
        ws.cell(ws.max_row, 4).number_format = '#,##0'
    for col, width in {"A":18, "B":14, "C":30, "D":20, "E":22, "F":55}.items():
        ws.column_dimensions[col].width = width
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    global LAST_RESULTS, LAST_START, LAST_END
    LAST_RESULTS = results
    LAST_START = start_date.strftime("%d-%m-%Y")
    LAST_END = end_date.strftime("%d-%m-%Y")
    return render_template("results.html", results=results, providers=list(PROVIDERS.keys()),
                           date_start=LAST_START, date_end=LAST_END)

@app.route("/export")
@login_required
def export():
    results = LAST_RESULTS
    if not results:
        flash("Belum ada hasil untuk diekspor.", "error")
        return redirect(url_for("index"))
    wb = Workbook()
    ws = wb.active
    ws.title = "Revenue"
    ws.append(["Provider", "User ID", "Nama Toko", "Revenue", "Status", "Detail"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for item in results:
        ws.append([item["provider"], item["user_id"], item["nama_toko"], item["revenue"], item["status"], item["detail"]])
        ws.cell(ws.max_row, 4).number_format = '#,##0'
    for col, width in {"A":18, "B":14, "C":30, "D":20, "E":22, "F":55}.items():
        ws.column_dimensions[col].width = width
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name="omset-multi-provider.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/sample.csv")
@login_required
def sample_csv():
    data = "user_id,nama_toko\\n10001,PATENJITU\\n10002,RANSJITU\\n"
    return send_file(io.BytesIO(data.encode("utf-8")), as_attachment=True,
                     download_name="daftar-toko-template.csv", mimetype="text/csv")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))
