# 🎓 Attendify — Smart Attendance Management System

A full-stack Python web app for teachers to take and analyze student attendance in real time.

---

## 🚀 Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Run the app
```bash
python app.py
```

### 3. Open in browser
```
http://localhost:5000
```

---

## ✨ Features

### 📋 Take Attendance
- Select class, date, and period — **period auto-detects** based on current time
- Mark students as **Present / Absent / Late** with one click
- **Auto-saves** to CSV and Excel after every change (1.5s debounce)
- Bulk actions: Mark all Present, Absent, or Late instantly
- Live stats (P / A / L counts update in real time)

### 📊 Analytics Dashboard
- **Absences by Day of Week** — see which days students bunk most
- **Absences by Period** — which time slots have most absenteeism
- **Class-wise Absence Rate** — which class is most bunked
- **7-Day Trend** — rolling absence rate over last week
- **Top Absent Students** — ranked leaderboard with visual bars
- KPI cards: total records, overall absence rate, worst day/period

### 💾 Data Export
- CSV per class per date (live-updating)
- Master Excel file with color-coded sheets per class/date
- Download from UI anytime

---

## 🗂 Project Structure

```
attendify/
├── app.py              ← Flask backend, all routes & logic
├── requirements.txt    ← Python dependencies
├── templates/
│   └── index.html      ← Full frontend (single file)
└── data/               ← Auto-created, stores CSV + Excel files
    ├── CS_A_2025-01-15.csv
    ├── CS_B_2025-01-15.csv
    └── attendance_master.xlsx
```

---

## ⏰ Period Schedule

| Period | Time         |
|--------|--------------|
| 1      | 8:00 – 9:00  |
| 2      | 9:00 – 10:00 |
| 3      | 10:00 – 11:00|
| 4      | 11:00 – 12:00|
| 5      | 12:00 – 13:00|
| 6      | 13:00 – 14:00|
| 7      | 14:00 – 15:00|
| 8      | 15:00 – 16:00|

---

## 🏫 Pre-loaded Classes

- **CS-A**, **CS-B** — Computer Science sections (10 students each)
- **ME-A**, **ME-B** — Mechanical Engineering sections (10 students each)

To customize, edit the `STUDENTS` and `PERIODS` dictionaries in `app.py`.

---

## 🌱 Demo Data

Click **"Load Demo Data"** in the Analytics tab to seed 14 days of realistic attendance data across all classes.

---

## 🛠 Tech Stack

| Layer     | Technology                     |
|-----------|-------------------------------|
| Backend   | Python, Flask                  |
| Data      | pandas, openpyxl               |
| Frontend  | HTML/CSS/JS (no frameworks)    |
| Charts    | Chart.js 4                     |
| Fonts     | DM Serif Display, DM Mono      |
