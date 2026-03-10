from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, date
import os
import json
import threading

app = Flask(__name__)
lock = threading.Lock()

DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
os.makedirs(DATA_DIR, exist_ok=True)

STUDENTS_FILE = os.path.join(DATA_DIR, 'students.json')

DEFAULT_STUDENTS = {
    "CS-A": ["Alice Johnson", "Bob Smith", "Carol White", "David Lee", "Emma Davis",
             "Frank Miller", "Grace Wilson", "Henry Moore", "Iris Taylor", "Jack Brown"],
    "CS-B": ["Karen Anderson", "Liam Thomas", "Mia Jackson", "Noah Martin", "Olivia Garcia",
             "Paul Martinez", "Quinn Robinson", "Rachel Clark", "Sam Rodriguez", "Tina Lewis"],
    "ME-A": ["Uma Hall", "Victor Allen", "Wendy Young", "Xander King", "Yara Wright",
             "Zoe Scott", "Aaron Green", "Bella Adams", "Carl Baker", "Diana Nelson"],
    "ME-B": ["Ethan Carter", "Fiona Mitchell", "George Perez", "Hannah Roberts", "Ian Turner",
             "Julia Phillips", "Kevin Campbell", "Laura Parker", "Mike Evans", "Nina Edwards"],
}

def load_students_db():
    if os.path.exists(STUDENTS_FILE):
        with open(STUDENTS_FILE) as f:
            return json.load(f)
    return DEFAULT_STUDENTS.copy()

def save_students_db(data):
    with open(STUDENTS_FILE, 'w') as f:
        json.dump(data, f, indent=2)

def get_students():
    return load_students_db()

# ── Management API Routes ──

@app.route('/api/manage/classes', methods=['GET'])
def api_get_classes():
    db = load_students_db()
    result = []
    for cls, students in db.items():
        result.append({'name': cls, 'count': len(students)})
    return jsonify(result)

@app.route('/api/manage/class', methods=['POST'])
def api_add_class():
    body = request.json
    name = body.get('name', '').strip()
    if not name:
        return jsonify({'success': False, 'error': 'Class name is required'}), 400
    db = load_students_db()
    if name in db:
        return jsonify({'success': False, 'error': 'Class already exists'}), 400
    db[name] = []
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>', methods=['DELETE'])
def api_delete_class(cls_name):
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    del db[cls_name]
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>/rename', methods=['POST'])
def api_rename_class(cls_name):
    body = request.json
    new_name = body.get('name', '').strip()
    if not new_name:
        return jsonify({'success': False, 'error': 'New name required'}), 400
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    if new_name in db and new_name != cls_name:
        return jsonify({'success': False, 'error': 'Name already taken'}), 400
    db[new_name] = db.pop(cls_name)
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>/students', methods=['GET'])
def api_get_students(cls_name):
    db = load_students_db()
    return jsonify(db.get(cls_name, []))

@app.route('/api/manage/class/<cls_name>/student', methods=['POST'])
def api_add_student(cls_name):
    body = request.json
    name = body.get('name', '').strip()
    if not name:
        return jsonify({'success': False, 'error': 'Student name required'}), 400
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    if name in db[cls_name]:
        return jsonify({'success': False, 'error': 'Student already in class'}), 400
    db[cls_name].append(name)
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>/student', methods=['DELETE'])
def api_remove_student(cls_name):
    body = request.json
    name = body.get('name', '').strip()
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    if name not in db[cls_name]:
        return jsonify({'success': False, 'error': 'Student not found'}), 404
    db[cls_name].remove(name)
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>/student/rename', methods=['POST'])
def api_rename_student(cls_name):
    body = request.json
    old_name = body.get('old_name', '').strip()
    new_name = body.get('new_name', '').strip()
    if not new_name:
        return jsonify({'success': False, 'error': 'New name required'}), 400
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    if old_name not in db[cls_name]:
        return jsonify({'success': False, 'error': 'Student not found'}), 404
    idx = db[cls_name].index(old_name)
    db[cls_name][idx] = new_name
    save_students_db(db)
    return jsonify({'success': True})

@app.route('/api/manage/class/<cls_name>/import', methods=['POST'])
def api_import_students(cls_name):
    """Import students from pasted text (one per line)"""
    body = request.json
    text = body.get('text', '')
    names = [n.strip() for n in text.strip().splitlines() if n.strip()]
    if not names:
        return jsonify({'success': False, 'error': 'No names found'}), 400
    db = load_students_db()
    if cls_name not in db:
        return jsonify({'success': False, 'error': 'Class not found'}), 404
    added = 0
    skipped = 0
    for name in names:
        if name not in db[cls_name]:
            db[cls_name].append(name)
            added += 1
        else:
            skipped += 1
    save_students_db(db)
    return jsonify({'success': True, 'added': added, 'skipped': skipped})

PERIODS = [
    {"period": 1, "label": "Period 1", "start": "08:00", "end": "09:00"},
    {"period": 2, "label": "Period 2", "start": "09:00", "end": "10:00"},
    {"period": 3, "label": "Period 3", "start": "10:00", "end": "11:00"},
    {"period": 4, "label": "Period 4", "start": "11:00", "end": "12:00"},
    {"period": 5, "label": "Period 5", "start": "12:00", "end": "13:00"},
    {"period": 6, "label": "Period 6", "start": "13:00", "end": "14:00"},
    {"period": 7, "label": "Period 7", "start": "14:00", "end": "15:00"},
    {"period": 8, "label": "Period 8", "start": "15:00", "end": "16:00"},
]

def get_current_period():
    now = datetime.now().strftime("%H:%M")
    for p in PERIODS:
        if p["start"] <= now < p["end"]:
            return p["period"]
    return 1

def get_csv_path(class_name, date_str):
    safe = class_name.replace(" ", "_").replace("-", "_")
    return os.path.join(DATA_DIR, f"{safe}_{date_str}.csv")

def get_excel_path():
    return os.path.join(DATA_DIR, "attendance_master.xlsx")

def load_attendance(class_name, date_str, period):
    path = get_csv_path(class_name, date_str)
    students = get_students().get(class_name, [])
    if os.path.exists(path):
        df = pd.read_csv(path)
        df = df[df['period'] == period]
        result = {}
        for _, row in df.iterrows():
            result[row['student']] = row['status']
        for s in students:
            if s not in result:
                result[s] = 'present'
        return result
    return {s: 'present' for s in students}

def save_attendance(class_name, date_str, period, records):
    path = get_csv_path(class_name, date_str)
    with lock:
        if os.path.exists(path):
            df = pd.read_csv(path)
            df = df[df['period'] != period]
        else:
            df = pd.DataFrame(columns=['date', 'class', 'period', 'student', 'status', 'timestamp'])

        new_rows = []
        for student, status in records.items():
            new_rows.append({
                'date': date_str,
                'class': class_name,
                'period': period,
                'student': student,
                'status': status,
                'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })

        new_df = pd.DataFrame(new_rows)
        df = pd.concat([df, new_df], ignore_index=True)
        df.to_csv(path, index=False)
        update_excel(df, class_name, date_str)

def update_excel(df, class_name, date_str):
    excel_path = get_excel_path()
    wb = openpyxl.load_workbook(excel_path) if os.path.exists(excel_path) else openpyxl.Workbook()

    sheet_name = f"{class_name}_{date_str}"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name[:31])

    header_fill = PatternFill(start_color="1a1a2e", end_color="1a1a2e", fill_type="solid")
    present_fill = PatternFill(start_color="d4edda", end_color="d4edda", fill_type="solid")
    absent_fill = PatternFill(start_color="f8d7da", end_color="f8d7da", fill_type="solid")
    late_fill = PatternFill(start_color="fff3cd", end_color="fff3cd", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, name="Calibri")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ['Student'] + [f'P{p}' for p in range(1, 9)]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')
        cell.border = border
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15

    students = get_students().get(class_name, [])
    for row_idx, student in enumerate(students, 2):
        ws.cell(row=row_idx, column=1, value=student).border = border
        for p_num in range(1, 9):
            p_df = df[(df['student'] == student) & (df['period'] == p_num)]
            status = p_df.iloc[0]['status'] if not p_df.empty else '-'
            cell = ws.cell(row=row_idx, column=p_num + 1, value=status.upper() if status != '-' else '-')
            cell.alignment = Alignment(horizontal='center')
            cell.border = border
            if status == 'present':
                cell.fill = present_fill
            elif status == 'absent':
                cell.fill = absent_fill
            elif status == 'late':
                cell.fill = late_fill

    if 'Sheet' in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb['Sheet']

    wb.save(excel_path)

def get_all_data():
    all_dfs = []
    for f in os.listdir(DATA_DIR):
        if f.endswith('.csv'):
            try:
                df = pd.read_csv(os.path.join(DATA_DIR, f))
                all_dfs.append(df)
            except:
                pass
    if all_dfs:
        return pd.concat(all_dfs, ignore_index=True)
    return pd.DataFrame(columns=['date', 'class', 'period', 'student', 'status', 'timestamp'])

@app.route('/')
def index():
    return render_template('index.html',
                           classes=list(get_students().keys()),
                           periods=PERIODS,
                           current_period=get_current_period(),
                           today=date.today().isoformat())

@app.route('/api/attendance/load')
def api_load():
    class_name = request.args.get('class')
    date_str = request.args.get('date', date.today().isoformat())
    period = int(request.args.get('period', get_current_period()))
    data = load_attendance(class_name, date_str, period)
    return jsonify({'students': data, 'period': period})

@app.route('/api/attendance/save', methods=['POST'])
def api_save():
    body = request.json
    class_name = body.get('class')
    date_str = body.get('date', date.today().isoformat())
    period = int(body.get('period', get_current_period()))
    records = body.get('records', {})
    save_attendance(class_name, date_str, period, records)
    return jsonify({'success': True, 'message': 'Saved and Excel updated!'})

@app.route('/api/analytics')
def api_analytics():
    df = get_all_data()
    if df.empty:
        return jsonify({})

    df['day_of_week'] = pd.to_datetime(df['date']).dt.day_name()

    # Absences by day
    day_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    day_abs = df[df['status'] == 'absent'].groupby('day_of_week').size().reindex(day_order, fill_value=0)

    # Absences by period
    period_abs = df[df['status'] == 'absent'].groupby('period').size().reindex(range(1, 9), fill_value=0)

    # Absences by class
    class_abs = df[df['status'] == 'absent'].groupby('class').size()
    class_total = df.groupby('class').size()
    class_rate = (class_abs / class_total * 100).fillna(0).round(1)

    # Per-student summary
    student_total = df.groupby('student').size()
    student_abs = df[df['status'] == 'absent'].groupby('student').size().reindex(student_total.index, fill_value=0)
    student_rate = (student_abs / student_total * 100).round(1)
    top_absent = student_rate.nlargest(10).to_dict()

    # Recent trend (last 7 dates)
    dates = sorted(df['date'].unique())[-7:]
    trend = []
    for d in dates:
        sub = df[df['date'] == d]
        absent_pct = (sub[sub['status'] == 'absent'].shape[0] / sub.shape[0] * 100) if sub.shape[0] > 0 else 0
        trend.append({'date': d, 'absent_pct': round(absent_pct, 1)})

    return jsonify({
        'by_day': day_abs.to_dict(),
        'by_period': {str(k): v for k, v in period_abs.to_dict().items()},
        'by_class': class_rate.to_dict(),
        'top_absent_students': top_absent,
        'trend': trend,
        'total_records': len(df),
        'overall_absence_rate': round(df[df['status'] == 'absent'].shape[0] / len(df) * 100, 1) if len(df) > 0 else 0
    })

@app.route('/download/excel')
def download_excel():
    path = get_excel_path()
    if not os.path.exists(path):
        return "No data yet", 404
    return send_file(path, as_attachment=True, download_name='attendance_master.xlsx')

@app.route('/download/csv')
def download_csv():
    class_name = request.args.get('class', '')
    date_str = request.args.get('date', date.today().isoformat())
    path = get_csv_path(class_name, date_str)
    if not os.path.exists(path):
        return "No data yet", 404
    return send_file(path, as_attachment=True, download_name=f'attendance_{class_name}_{date_str}.csv')

@app.route('/seed')
def seed():
    """Seed demo data"""
    import random
    from datetime import timedelta
    today = date.today()
    students_db = get_students()
    for offset in range(14):
        d = (today - timedelta(days=offset)).isoformat()
        for cls in students_db:
            records = {}
            for s in students_db[cls]:
                for p in range(1, 9):
                    records[s] = random.choices(['present', 'absent', 'late'], weights=[75, 20, 5])[0]
            save_attendance(cls, d, random.randint(1, 8), records)
    return jsonify({'success': True, 'message': 'Demo data seeded!'})

if __name__ == '__main__':
    app.run(debug=True, port=5000)
