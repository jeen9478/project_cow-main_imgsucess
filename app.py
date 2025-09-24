from flask import Flask, render_template, request, redirect, url_for, session, send_file, Response, jsonify
import sqlite3, json, os, io, requests, time
from datetime import datetime
import xlsxwriter
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Image as RLImage
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from PIL import Image
from reportlab.pdfbase.cidfonts import UnicodeCIDFont


# ✅ ลงทะเบียนฟอนต์ไทย
pdfmetrics.registerFont(TTFont('Sarabun', 'fonts/Sarabun-Regular.ttf'))
pdfmetrics.registerFont(TTFont('Sarabun-Bold', 'fonts/Sarabun-Bold.ttf'))

# Register ฟอนต์ไทย


app = Flask(__name__)
app.secret_key = 'secret_key'

DB = "cow_data.db"
USERS_FILE = "users.json"
PI_STREAM_BASE = os.getenv("PI_STREAM_BASE", "http://172.20.10.2:5001")

# ---------------- Telegram Config ----------------
TELEGRAM_TOKEN = "8319289537:AAHFg85Qv1dtVNh9M1F8d6uaoqwS_sF2yIg"
TELEGRAM_CHAT_ID = "6316752016"
TEMP_THRESHOLD = 41.0  # เกณฑ์อุณหภูมิ (°C)

def send_telegram_alert(temp, image_path=None):
    """ส่งข้อความแจ้งเตือน + แนบรูป (ถ้ามี) ไป Telegram"""
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    msg = f"แจ้งเตือน! พบอุณหภูมิสูงเกินเกณฑ์\n{temp:.2f} °C"

    try:
        r1 = requests.post(url, data={"chat_id": TELEGRAM_CHAT_ID, "text": msg})
        print(" sendMessage:", r1.status_code, r1.text)

        if image_path and os.path.exists(image_path):
            url_photo = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendPhoto"
            with open(image_path, "rb") as f:
                r2 = requests.post(url_photo, data={"chat_id": TELEGRAM_CHAT_ID}, files={"photo": f})
                print("sendPhoto:", r2.status_code, r2.text)

        print("ส่งแจ้งเตือน Telegram แล้ว")
    except Exception as e:
        print("ส่งแจ้งเตือนไม่สำเร็จ:", e)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "cow_data.db")

conn = sqlite3.connect(DB_PATH)

def calc_age(birthdate_str):
    try:
        birthdate = datetime.strptime(birthdate_str, "%Y-%m-%d")
        today = datetime.today()
        years = today.year - birthdate.year - ((today.month, today.day) < (birthdate.month, birthdate.day))
        return years
    except:
        return "ไม่ทราบ"

def get_latest_temp(rfid_tag):
    conn = sqlite3.connect("cow_data.db")
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("""
        SELECT temperature, timestamp
        FROM cow_data
        WHERE rfid_tag = ?
        ORDER BY timestamp DESC
        LIMIT 1
    """, (rfid_tag,))
    record = cur.fetchone()
    conn.close()
    return record

# -------------------- DB helpers -------------------------
def get_db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def get_cow_data(start_date=None, end_date=None):
    conn = get_db()
    query = "SELECT id, temperature, timestamp, image_path FROM cow_data WHERE 1=1"
    params = []

    if start_date:
        query += " AND date(timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        query += " AND date(timestamp) <= date(?)"
        params.append(end_date)

    query += " ORDER BY timestamp DESC"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    return rows

def get_report_data(start_date=None, end_date=None):
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    query = """
        SELECT c.id, c.rfid_tag, c.temperature, c.timestamp, c.image_path,
               a.cow_name, a.gender, a.breed
        FROM cow_data c
        LEFT JOIN animals a ON c.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []

    if start_date:
        query += " AND date(c.timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        query += " AND date(c.timestamp) <= date(?)"
        params.append(end_date)

    query += " ORDER BY c.timestamp DESC"

    rows = conn.execute(query, params).fetchall()
    conn.close()

    data = []
    count_normal, count_high = 0, 0

    for r in rows:
        status = "สูง" if r["temperature"] > 41 else "ปกติ"
        if status == "สูง":
            count_high += 1
        else:
            count_normal += 1

    data.append({
    "rfid_tag": r["rfid_tag"],
    "cow_name": r["cow_name"],   # ✅ ใช้ cow_name
    "gender": r["gender"],
    "breed": r["breed"],
    "temperature": r["temperature"],
    "status": status,
    "timestamp": r["timestamp"],
    "image_path": r["image_path"]
})


    return data, count_normal, count_high


def get_data(date=None, temp_min=None, start_time=None, end_time=None):
    conn = get_db()
    q = "SELECT * FROM cow_data WHERE temperature >= ?"
    params = [TEMP_THRESHOLD]  # ดึงเฉพาะที่ ≥ 41
    if date:
        q += " AND DATE(timestamp)=?"
        params.append(date)
    if temp_min:
        q += " AND temperature>=?"
        params.append(temp_min)
    if start_time:
        q += " AND time(timestamp)>=?"
        params.append(start_time)
    if end_time:
        q += " AND time(timestamp)<=?"
        params.append(end_time)
    q += " ORDER BY id DESC"
    rows = conn.execute(q, params).fetchall()
    conn.close()
    return rows

def load_users():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_users(users):
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=4)

# -------------------- Routes: auth ------------------------
@app.route("/view/<int:id>")
def view_details(id):
    if 'user' not in session:
        return redirect(url_for('login'))

    conn = get_db()
    cow = conn.execute("SELECT * FROM cow_data WHERE id=?", (id,)).fetchone()
    conn.close()

    if not cow:
        return "ไม่พบข้อมูลวัว", 404

    return render_template("view.html", cow=cow, active_page="dashboard")

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        u = request.form['username'].strip()
        p = request.form['password']
        users = load_users()
        if u in users and users[u]['password'] == p:
            session['user'] = u
            session['role'] = users[u]['role']
            return redirect(url_for('dashboard'))
        return "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง"
    return render_template('login.html')

@app.route('/report')
def report():
    cow_name = request.args.get('cow_name', '')
    gender = request.args.get('gender', '')
    rfid_tag = request.args.get('rfid_tag', '')
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    breed = request.args.get('breed', '')
    age_filter = request.args.get('age', '')

    query = """
        SELECT cd.id, cd.rfid_tag, cd.temperature, cd.status, cd.timestamp,
               a.cow_name, a.gender, a.breed, a.birthdate, a.weight
        FROM cow_data cd
        LEFT JOIN animals a ON cd.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []

    if cow_name:
        query += " AND a.cow_name = ?"
        params.append(cow_name)
    if gender:
        query += " AND a.gender = ?"
        params.append(gender)
    if rfid_tag:
        query += " AND cd.rfid_tag = ?"
        params.append(rfid_tag)
    if start_date:
        query += " AND date(cd.timestamp) >= ?"
        params.append(start_date)
    if end_date:
        query += " AND date(cd.timestamp) <= ?"
        params.append(end_date)
    if breed:
        query += " AND a.breed = ?"
        params.append(breed)

    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute(query, params)
    results = cur.fetchall()

    # หาชื่อวัวและพันธุ์ทั้งหมดสำหรับ dropdown
    cow_names = [row["cow_name"] for row in cur.execute("SELECT DISTINCT cow_name FROM animals WHERE cow_name IS NOT NULL")]
    breeds = [row["breed"] for row in cur.execute("SELECT DISTINCT breed FROM animals WHERE breed IS NOT NULL")]

    # คำนวณอายุ + นับอุณหภูมิ
    final_results = []
    high_temp_count = 0
    normal_temp_count = 0

    for r in results:
        row_dict = dict(r)  # แปลง Row → dict
        birth = row_dict.get("birthdate")
        age = None
        if birth:
            try:
                birthdate = datetime.strptime(birth, '%Y-%m-%d')
                age = int((datetime.now() - birthdate).days / 365.25)
            except:
                pass

        # กรองตามอายุ
        if age_filter:
            try:
                if int(age_filter) != age:
                    continue
            except:
                continue

        # นับอุณหภูมิ (ตามค่า temp/status)
        try:
            temp = float(row_dict["temperature"])
            if temp >= 41.0:
                high_temp_count += 1
            else:
                normal_temp_count += 1
        except:
            if row_dict.get("status") == "ปกติ":
                normal_temp_count += 1

        row_dict["age"] = age
        final_results.append(row_dict)

    conn.close()

    return render_template("report.html",
                           results=final_results,
                           cow_names=cow_names,
                           breeds=breeds,
                           cow_name=cow_name,
                           gender=gender,
                           rfid_tag=rfid_tag,
                           start_date=start_date,
                           end_date=end_date,
                           age=age_filter,
                           breed=breed,
                           high_temp_count=high_temp_count,
                           normal_temp_count=normal_temp_count)


@app.route("/rfid_result/<rfid_tag>")
def rfid_result(rfid_tag):
    conn = sqlite3.connect("cow_data.db")
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM animals WHERE rfid_tag = ?", (rfid_tag,))
    cow = cur.fetchone()
    conn.close()

    temp_record = get_latest_temp(rfid_tag)
    temperature = temp_record["temperature"] if temp_record else "ไม่มีข้อมูล"
    timestamp = temp_record["timestamp"] if temp_record else "-"

    if cow:
        age = calc_age(cow["birthdate"])
        return render_template("rfid_result.html",
                               cow=cow,
                               temperature=temperature,
                               timestamp=timestamp,
                               age=age)
    else:
        return f"ไม่พบข้อมูลวัวสำหรับแท็ก {rfid_tag}"
    
@app.route('/rfid_upload', methods=['POST'])
def rfid_upload():
    global last_rfid
    rfid_tag = request.form.get("rfid_tag")
    temperature = request.form.get("temperature")
    status = request.form.get("status", None)

    if not rfid_tag:
        return "Missing RFID", 400

    last_rfid = rfid_tag  # เก็บค่า RFID ล่าสุด
    conn = sqlite3.connect("cow_data.db")

    if temperature:   # ✅ ถ้ามีค่าอุณหภูมิส่งมา
        try:
            temp_val = float(temperature)
        except ValueError:
            temp_val = None

        conn.execute("""
            INSERT INTO cow_data (rfid_tag, temperature, status, timestamp)
            VALUES (?, ?, ?, datetime('now','localtime'))
        """, (
            rfid_tag,
            temp_val,
            "สูง" if (temp_val is not None and temp_val >= TEMP_THRESHOLD) else "ปกติ"
        ))

    else:  # ✅ ถ้าไม่มี temperature → ใช้ status ที่ส่งมา
        if not status:
            status = "รอผลตรวจ"
        conn.execute("""
            INSERT INTO cow_data (rfid_tag, temperature, status, timestamp)
            VALUES (?, ?, ?, datetime('now','localtime'))
        """, (rfid_tag, None, status))

    conn.commit()
    conn.close()

    print(f"✅ RFID saved: {rfid_tag} (status={status})")
    return "RFID saved", 200

@app.route('/pi_upload', methods=['POST'])
def pi_upload():
    temperature = request.form.get("temperature")
    status = request.form.get("status", None)

    # 📌 อาจจะรับภาพด้วย (thermal + visible)
    thermal_file = request.files.get("image")
    visible_file = request.files.get("visible_image")

    image_path, visible_image_path = None, None

    # ==== จัดการไฟล์ภาพ ====
    if thermal_file:
        filename = f"uploads/thermal_{int(time.time())}.jpg"
        os.makedirs("uploads", exist_ok=True)
        thermal_file.save(filename)
        image_path = filename

    if visible_file:
        filename2 = f"uploads/visible_{int(time.time())}.jpg"
        os.makedirs("uploads", exist_ok=True)
        visible_file.save(filename2)
        visible_image_path = filename2

    # ==== จัดการอุณหภูมิ + สถานะ ====
    conn = sqlite3.connect(DB)

    if temperature:
        try:
            temp_val = float(temperature)
        except ValueError:
            temp_val = None

        conn.execute("""
            INSERT INTO cow_data (temperature, status, image_path, visible_image_path, timestamp)
            VALUES (?, ?, ?, ?, datetime('now','localtime'))
        """, (
            temp_val,
            "สูง" if (temp_val is not None and temp_val >= 41) else "ปกติ",
            image_path,
            visible_image_path
        ))
    else:
        if not status:
            status = "ปกติ"
        conn.execute("""
            INSERT INTO cow_data (temperature, status, image_path, visible_image_path, timestamp)
            VALUES (?, ?, ?, ?, datetime('now','localtime'))
        """, (None, status, image_path, visible_image_path))

    conn.commit()
    conn.close()

    return "Pi data saved", 200



@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/register', methods=['POST'])
def register():
    username = request.form.get('new_username', '').strip()
    password = request.form.get('new_password', '').strip()
    if not username or not password:
        return "กรุณากรอกชื่อผู้ใช้และรหัสผ่านให้ครบถ้วน", 400
    users = load_users()
    if username in users:
        return "ชื่อผู้ใช้นี้ถูกใช้งานแล้ว", 400
    users[username] = {"password": password, "role": "user"}
    save_users(users)
    return redirect(url_for('login'))
#add cow
@app.route("/add_cow", methods=["GET", "POST"])
def add_cow():
    if request.method == "POST":
        rfid_tag = request.form["rfid_tag"]
        cow_name = request.form["cow_name"]
        gender = request.form.get("gender")
        breed = request.form.get("breed")
        birthdate = request.form.get("birthdate")
        weight = request.form.get("weight")

        conn = sqlite3.connect(DB)
        c = conn.cursor()

        # เช็คก่อนว่า rfid_tag นี้มีอยู่แล้วหรือไม่
        c.execute("SELECT id FROM animals WHERE rfid_tag=?", (rfid_tag,))
        existing = c.fetchone()

        if existing:
            conn.close()
            return "❌ RFID นี้ถูกลงทะเบียนแล้ว", 400

        c.execute("""
            INSERT INTO animals (rfid_tag, cow_name, gender, breed, birthdate, weight)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (rfid_tag, cow_name, gender, breed, birthdate, weight))

        conn.commit()
        conn.close()
        return redirect(url_for("dashboard"))

    return render_template("add_cow.html")

# -------------------- Dashboard ---------------------------
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect(url_for('login'))

    date = request.args.get('date')
    start_hour = request.args.get('start_hour')
    start_min = request.args.get('start_min')
    end_hour = request.args.get('end_hour')
    end_min = request.args.get('end_min')

    # รวมเวลา
    start_time = f"{start_hour}:{start_min}" if start_hour and start_min else None
    end_time   = f"{end_hour}:{end_min}" if end_hour and end_min else None

    # ดึงข้อมูลจาก DB
    data = get_data(date=date, start_time=start_time, end_time=end_time)

    return render_template(
        'dashboard.html',
        data=data,                     # ✅ ส่ง data ไป template
        active_page='dashboard',
        role=session.get('role'),
        username=session.get('user'),
        date_val=date,
        start_hour_val=start_hour,
        start_min_val=start_min,
        end_hour_val=end_hour,
        end_min_val=end_min
    )

@app.route('/export')
def export_excel():
    # ใช้ logic filter แบบเดียวกับ /report
    cow_name = request.args.get('cow_name', '')
    gender = request.args.get('gender', '')
    rfid_tag = request.args.get('rfid_tag', '')
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')

    query = """
        SELECT cd.*, a.cow_name, a.gender, a.breed, a.birthdate, a.weight
        FROM cow_data cd
        LEFT JOIN animals a ON cd.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []

    if cow_name:
        query += " AND a.cow_name = ?"
        params.append(cow_name)
    if gender:
        query += " AND a.gender = ?"
        params.append(gender)
    if rfid_tag:
        query += " AND cd.rfid_tag = ?"
        params.append(rfid_tag)
    if start_date:
        query += " AND date(cd.timestamp) >= ?"
        params.append(start_date)
    if end_date:
        query += " AND date(cd.timestamp) <= ?"
        params.append(end_date)

    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute(query, params)
    results = cur.fetchall()
    conn.close()

    # สร้างไฟล์ Excel ชั่วคราวในหน่วยความจำ
    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output, {'in_memory': True})
    ws = workbook.add_worksheet("Report")

    headers = ['ชื่อวัว', 'RFID', 'อุณหภูมิ', 'วันเวลา', 'เพศ', 'พันธุ์', 'น้ำหนัก', 'อายุ (ปี)']
    for col, h in enumerate(headers):
        ws.write(0, col, h)

    for row_idx, row in enumerate(results, start=1):
        birth = row['birthdate']
        age = None
        if birth:
            birthdate = datetime.strptime(birth, '%Y-%m-%d')
            age = int((datetime.now() - birthdate).days / 365.25)
        ws.write(row_idx, 0, row['cow_name'])
        ws.write(row_idx, 1, row['rfid_tag'])
        ws.write(row_idx, 2, row['temperature'])
        ws.write(row_idx, 3, row['timestamp'])
        ws.write(row_idx, 4, row['gender'])
        ws.write(row_idx, 5, row['breed'])
        ws.write(row_idx, 6, row['weight'])
        ws.write(row_idx, 7, age)

    workbook.close()
    output.seek(0)

    return send_file(output, download_name="cow_report.xlsx", as_attachment=True)



@app.route("/download_xlsx")
def download_xlsx():
    start_date = request.args.get("start_date")
    end_date = request.args.get("end_date")

    cows, count_normal, count_high = get_report_data(start_date, end_date)

    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output, {'in_memory': True})
    worksheet = workbook.add_worksheet("รายงานวัว")

    # ===== ฟอร์แมต =====
    title_fmt = workbook.add_format({
        "bold": True, "font_size": 12,
        "align": "left", "valign": "vcenter",
        "bg_color": "#D9EAD3", "border": 1
    })
    label_fmt = workbook.add_format({
        "bold": True, "align": "right",
        "bg_color": "#E2EFDA", "border": 1
    })
    value_fmt = workbook.add_format({
        "align": "left", "valign": "vcenter", "border": 1
    })

    row = 0
    cow_number = 1

    for cow in cows:
        # หัวบล็อก
        worksheet.merge_range(row, 0, row, 7, f"🐮 รายงานวัว #{cow_number}", title_fmt)
        row += 1

        # แท็ก + ชื่อ
        worksheet.write(row, 0, "แท็ก", label_fmt)
        worksheet.write(row, 1, cow["rfid_tag"] or "-", value_fmt)
        worksheet.write(row, 2, "ชื่อ", label_fmt)
        worksheet.write(row, 3, cow["cow_name"] or "-", value_fmt)
        row += 1

        # เพศ + พันธุ์
        worksheet.write(row, 0, "เพศ", label_fmt)
        worksheet.write(row, 1, cow["gender"] or "-", value_fmt)
        worksheet.write(row, 2, "พันธุ์", label_fmt)
        worksheet.write(row, 3, cow["breed"] or "-", value_fmt)
        row += 1

        # อุณหภูมิ + สถานะ
        worksheet.write(row, 0, "อุณหภูมิ (°C)", label_fmt)
        worksheet.write(row, 1, f"{cow['temperature']:.2f}" if cow["temperature"] else "-", value_fmt)
        worksheet.write(row, 2, "สถานะ", label_fmt)
        worksheet.write(row, 3, cow["status"], value_fmt)
        row += 1

        # เวลา
        worksheet.write(row, 0, "เวลา", label_fmt)
        worksheet.write(row, 1, cow["timestamp"], value_fmt)
        row += 1

        # แทรกรูปถ้ามี
        if cow["image_path"] and os.path.exists(cow["image_path"]):
            try:
                from PIL import Image
                with Image.open(cow["image_path"]) as img:
                    w, h = img.size
                x_scale, y_scale = 120 / w, 100 / h
                worksheet.set_row(row, 100)
                worksheet.insert_image(row, 4, cow["image_path"], {
                    "x_scale": min(x_scale, y_scale),
                    "y_scale": min(x_scale, y_scale)
                })
            except:
                worksheet.write(row, 4, "-", value_fmt)
        row += 2  # เว้นบรรทัดก่อนวัวถัดไป
        cow_number += 1

    # ==== สรุปท้ายไฟล์ ====
    worksheet.write(row, 0, f"🐮 จำนวนวัวอุณหภูมิปกติ: {count_normal}")
    worksheet.write(row+1, 0, f"🔥 จำนวนวัวอุณหภูมิสูง: {count_high}")

    workbook.close()
    output.seek(0)

    return send_file(output,
                     as_attachment=True,
                     download_name="cow_report.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")



# -------------------- Users -------------------------------
@app.route('/users')
def users_page():
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    return render_template('users.html', users=load_users(), active_page='users')

@app.route('/add_user', methods=['GET','POST'])
def add_user():
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if request.method == 'POST':
        u = request.form['username'].strip()
        p = request.form['password']
        r = request.form['role']
        users = load_users()
        if u in users:
            return "ผู้ใช้นี้มีอยู่แล้ว"
        users[u] = {'password': p, 'role': r}
        save_users(users)
        return redirect(url_for('users_page'))
    return render_template('add_user.html', active_page='users')

@app.route('/edit_user/<username>', methods=['GET','POST'])
def edit_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    users = load_users()
    if username not in users:
        return "ไม่พบผู้ใช้"
    if request.method == 'POST':
        users[username]['password'] = request.form['password']
        users[username]['role'] = request.form['role']
        save_users(users)
        return redirect(url_for('users_page'))
    return render_template('edit_user.html', username=username, user=users[username], active_page='users')

@app.route('/delete_user/<username>')
def delete_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if username == session.get('user'):
        return "ลบตัวเองไม่ได้"
    users = load_users()
    if username in users:
        del users[username]
        save_users(users)
    return redirect(url_for('users_page'))

@app.route('/upload', methods=['POST'])
def upload():
    image = request.files.get('image')            # thermal image
    visible_image = request.files.get('visible_image')  # กล้องปกติ
    temperature = request.form.get('temperature')
    rfid_tag = request.form.get('rfid_tag')       # RFID จาก Pi

    if not image or not visible_image or not temperature:
        return "Missing image or temperature", 400

    try:
        temp_val = float(temperature.strip())
    except ValueError:
        return "Invalid temperature", 400

    # ถ้าอุณหภูมิต่ำกว่าเกณฑ์ -> ไม่บันทึก
    if temp_val < TEMP_THRESHOLD:
        print(f"ℹ Temp {temp_val:.2f} °C < {TEMP_THRESHOLD}, not saved")
        return "ต่ำกว่าเกณฑ์ ไม่บันทึก", 200

    # ====== ตั้งชื่อไฟล์แยก thermal/visible ======
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    thermal_fname = f"thermal_{ts}.jpg"
    visible_fname = f"visible_{ts}.jpg"

    # ====== path ที่จะเก็บใน DB (ใช้ static/uploads/...) ======
    rel_thermal = f"static/uploads/{thermal_fname}"
    rel_visible = f"static/uploads/{visible_fname}"

    # ====== path ที่จะ save จริงลงเครื่อง ======
    abs_thermal = os.path.join(os.getcwd(), rel_thermal).replace("\\", "/")
    abs_visible = os.path.join(os.getcwd(), rel_visible).replace("\\", "/")

    # ====== สร้างโฟลเดอร์ถ้ายังไม่มี ======
    os.makedirs(os.path.dirname(abs_thermal), exist_ok=True)

    # ====== บันทึกไฟล์ ======
    image.save(abs_thermal)
    visible_image.save(abs_visible)

    # ====== ดึงข้อมูลวัวจาก animals.db ======
    cow_name = gender = breed = birthdate = None
    weight = None
    try:
        conn = sqlite3.connect(ANIMALS_DB)
        cur = conn.cursor()
        cur.execute("""
            SELECT cow_name, gender, breed, birthdate, weight 
            FROM animals WHERE rfid_tag = ?
        """, (rfid_tag,))
        cow_info = cur.fetchone()
        conn.close()
        if cow_info:
            cow_name, gender, breed, birthdate, weight = cow_info
    except Exception as e:
        print("⚠️ animals.db query error:", e)

    # ====== บันทึกลง cow_data.db ======
    try:
        conn = sqlite3.connect(COW_DB)
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO cow_data (
                temperature, timestamp, image_path, visible_image_path,
                rfid_tag, cow_name, gender, breed, birthdate, weight
            ) VALUES (?, datetime('now','localtime'), ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            temp_val, rel_thermal, rel_visible,
            rfid_tag, cow_name, gender, breed, birthdate, weight
        ))
        conn.commit()
        conn.close()
    except Exception as e:
        print("❌ cow_data insert error:", e)
        return "DB error", 500

    # ====== ส่งแจ้งเตือน Telegram ======
    send_telegram_alert(temp_val, abs_thermal)
    print(f"✅ Saved + Alert: {temp_val} °C (RFID: {rfid_tag})")

    return "บันทึกสำเร็จ", 200




# -------------------- Delete Image ------------------------
@app.route('/delete_image/<int:image_id>', methods=['POST'])
def delete_image(image_id):
    if 'user' not in session:
        return jsonify({'ok': False, 'error': 'unauthorized'}), 401

    conn = get_db()
    row = conn.execute("SELECT image_path FROM cow_data WHERE id=?", (image_id,)).fetchone()
    if not row:
        conn.close()
        return jsonify({'ok': False, 'error': 'not_found'}), 404

    img_path = row['image_path']
    try:
        if img_path and os.path.exists(img_path):
            os.remove(img_path)
    except Exception:
        pass

    conn.execute("DELETE FROM cow_data WHERE id=?", (image_id,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# -------------------- Realtime ----------------------------
@app.route('/realtime')
def realtime_camera():
    if 'user' not in session:
        return redirect(url_for('login'))
    return render_template('realtime.html', active_page='realtime', pi_stream_base=PI_STREAM_BASE)

@app.route("/report", methods=["GET", "POST"])
def report_page():
    start_date = request.form.get("start_date") if request.method == "POST" else request.args.get("start_date")
    end_date = request.form.get("end_date") if request.method == "POST" else request.args.get("end_date")

    cows, count_normal, count_high = get_report_data(start_date, end_date)

    return render_template("report.html",
                           cows=cows,
                           count_normal=count_normal,
                           count_high=count_high,
                           start_date=start_date,
                           end_date=end_date,
                           active_page="report")

@app.route("/download_pdf")
def download_pdf():
    start_date = request.args.get("start_date")
    end_date = request.args.get("end_date")

    cows, count_normal, count_high = get_report_data(start_date, end_date)

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    styles = getSampleStyleSheet()
    th_style = styles["Normal"]
    th_style.fontName = "Sarabun"   # ✅ ใช้ฟอนต์ Sarabun
    th_style.fontSize = 11

    story = []
    story.append(Paragraph("📑 รายงานข้อมูลวัว", th_style))
    story.append(Spacer(1, 12))

    # ==== หัวตารางครบ ====
    data = [["แท็ก", "ชื่อ", "เพศ", "พันธุ์", "อุณหภูมิ (°C)", "สถานะ", "เวลา"]]

    for cow in cows:
        data.append([
            cow["rfid_tag"] or "-",
            cow["cow_name"] or "-",
            cow["gender"] or "-",
            cow["breed"] or "-",
            f"{cow['temperature']:.2f}" if cow["temperature"] else "-",
            cow["status"],
            cow["timestamp"]
        ])

    table = Table(data, colWidths=[60, 70, 40, 70, 80, 50, 120])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgreen),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 0), (-1, -1), "Sarabun"),  # ✅ ใช้ Sarabun
        ("FONTSIZE", (0, 0), (-1, -1), 10),
    ]))

    story.append(table)
    story.append(Spacer(1, 12))

    # ==== สรุปผล ====
    story.append(Paragraph(f"🐮 จำนวนวัวอุณหภูมิปกติ: {count_normal}", th_style))
    story.append(Paragraph(f"🔥 จำนวนวัวอุณหภูมิสูง: {count_high}", th_style))

    doc.build(story)
    buffer.seek(0)

    return send_file(buffer,
                     as_attachment=True,
                     download_name="cow_report.pdf",
                     mimetype="application/pdf")

@app.route('/export_pdf')
def export_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors
    import io

    # --- สมัครฟอนต์ภาษาไทย (Sarabun) ---
    font_path = os.path.join(os.path.dirname(__file__), 'fonts', 'Sarabun-Regular.ttf')
    bold_font_path = os.path.join(os.path.dirname(__file__), 'fonts', 'Sarabun-Bold.ttf')
    pdfmetrics.registerFont(TTFont('Sarabun', font_path))
    pdfmetrics.registerFont(TTFont('Sarabun-Bold', bold_font_path))

    # --- สร้าง Styles ที่ใช้ฟอนต์ Sarabun ---
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name='ThaiTitle', fontName='Sarabun-Bold', fontSize=18, leading=22))
    styles.add(ParagraphStyle(name='ThaiNormal', fontName='Sarabun', fontSize=14, leading=18))

    # --- ดึงข้อมูลจากฐานข้อมูล SQLite ---
    conn = sqlite3.connect('cow_data.db')
    c = conn.cursor()
    query = "SELECT cow_name, rfid_tag, temperature, timestamp FROM cow_data"
    c.execute(query)
    data = c.fetchall()
    conn.close()

    # --- เตรียมข้อมูลสำหรับใส่ในตาราง ---
    table_data = [['ชื่อวัว', 'รหัสแท็ก', 'อุณหภูมิ (°C)', 'วัน-เวลา']]
    for row in data:
        table_data.append(list(row))

    # --- สร้าง PDF ลงในหน่วยความจำ (memory) ---
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    elements = []

    # --- หัวเรื่อง ---
    title = Paragraph("รายงานอุณหภูมิของวัว", styles['ThaiTitle'])
    elements.append(title)
    elements.append(Spacer(1, 16))

    # --- ตาราง ---
    table = Table(table_data, colWidths=[100, 100, 100, 160])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Sarabun-Bold'),
        ('FONTNAME', (0, 1), (-1, -1), 'Sarabun'),
        ('FONTSIZE', (0, 0), (-1, -1), 12),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    elements.append(table)

    # --- สร้าง PDF และส่งออก ---
    doc.build(elements)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='cow_report.pdf', mimetype='application/pdf')




@app.route('/')
def home():
    if 'user' in session:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))


# -------------------- Run App -----------------------------
if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
