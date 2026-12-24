# 🌸 Smart Timetable System: Google Sheets + Apps Script

An automated, self-updating personal timetable built entirely in Google Sheets and Apps Script. It syncs from a master institute schedule, plans which clashing classes to attend across the whole term, tracks real attendance, and presents everything in a clean pastel UI.

---

## ✨ Features

- **Live Sync**: reads the master institute timetable directly, so there is no manual copy-pasting
- **Whole-Term Conflict Planner**: when courses clash, it first locks in skips that cannot change (days off, marked attendance, exam slots), then decides every clash together with a matching algorithm so as few courses as possible go over budget. Each decision is explained ("MAM ends at 3/3 skips, PFSA A ends at 1/2 skips")
- **80% Attendance Rule**: each course gets a skip budget of 20% of its sessions, rounded down so it can never drop below 80%
- **Exams Come First**: a class in the same slot as a quiz or end-term exam is skipped automatically and counted against its budget
- **Manual Attendance Override**: mark what was actually attended via a dropdown. Marks are matched by course and session number, so they survive reschedules
- **Budget Alerts**: Today's Classes shows a one-line status (courses over budget, no skips left, unmarked past classes), with details in the Conflicts tab
- **Real Attendance %**: held so far, attended so far, current % and projected final % per course
- **Weekly Summary with Charts**: one row per week, current week highlighted, plus a stacked column chart with a total line and a whole-term donut chart
- **Easy Days Off**: type `14/12` or `4/2` (day first) and it converts to DD/MM/YYYY with the weekday, picking the year that falls inside the term
- **Daily Line**: a short motivational line under the date, changing every day
- **Auto Refresh**: around 6am and 6pm daily, and on open if the data is more than 3 hours old. A lock prevents two refreshes overlapping
- **🌸 Timetable Menu**: Refresh now and Set up automatic refresh, right inside the sheet
- **Safety Net**: if a refresh finds zero sessions (broken link, renamed tab), it aborts before touching any existing data
- **Issues Log**: rebuilt every refresh with only the current warnings, plus a short history of the last 10 refreshes. Always kept as the last tab
- **Pretty Pastel UI**: blush pink, lavender and mint, Quicksand font, hidden gridlines, and color-coded attend/skip states

---

## 📋 Tabs

| Tab | Purpose |
|---|---|
| 📌 Today's Classes | Today's schedule, daily line and budget status |
| ✏️ Mark Attendance | Dropdown to mark Attended / Skipped for past classes |
| My Courses | Full term calendar grid: dates × slots |
| ⚠️ Conflicts | Skip budget, real attendance and clash-by-clash decisions |
| 📊 Weekly Summary | Classes to attend per week, with charts |
| Personal Days Off | Dates you will be absent entirely (DD/MM) |
| 🩺 Issues Log | Latest refresh diagnostics and recent history |

---

## 🛠️ Tools & Technologies

| Tool | Usage |
|---|---|
| Google Sheets | UI, data storage, tab rendering |
| Google Apps Script (JavaScript) | Parsing, planning, styling |
| Spreadsheet Service | Reading the master sheet, writing all output tabs |
| Rich Text, Data Validation | Strikethrough and colored text, attendance dropdowns |
| Embedded Charts | Weekly stacked chart and term donut |
| Triggers | Daily time-based refresh, refresh on open, onEdit date parsing |
| Lock and Properties Services | No overlapping runs, refresh history, term dates |

---

## ⚙️ How It Works

```
Master Institute Sheet (read-only)
        ↓
  Parse sessions, quizzes and exams
        ↓
  Phase 1: lock in fixed skips
     (days off, marked attendance, exam slots)
        ↓
  Phase 2: decide all open clashes together
     (matching keeps courses within budget where possible,
      leftovers go to the course with fewest skips left)
        ↓
  Rebuild all tabs and charts
        ↓
  Write the Issues Log
```

---

## 🚀 Setup

1. Open the Google Sheet, then **Extensions → Apps Script**
2. Paste the contents of `code.gs`
3. Fill in the settings at the top:
```javascript
const MASTER_URL = 'YOUR_MASTER_SHEET_URL_HERE';
const MASTER_TAB = 'YOUR_TAB_NAME_HERE';
const MY_COURSES = ['COURSE1', 'COURSE2'];
const EXAM_COURSE_MAP = {
  'Q1-COURSE1': { course: 'COURSE1', type: 'quiz' },
  'ET-COURSE1': { course: 'COURSE1', type: 'exam' },
};
```
4. In **Project Settings**, set the time zone to your own (for example India Standard Time)
5. Save, then **Run → `refreshTimetable`** and approve permissions
6. Reload the sheet and choose **🌸 Timetable → Set up automatic refresh**

Course codes are matched loosely, so `PFSA-A`, `PFSA A` and `pfsa a` all match.

---

## 📁 Repository Structure

```
├── code.gs          # Full Apps Script source
├── README.md        # This file
└── screenshots/     # Tab screenshots
```

---

## 💡 Key Design Decisions

- **Abort before overwrite**: a failed refresh never clears good data
- **Plan the whole term, not day by day**: a greedy day-by-day choice can spend a course's budget early and push it over later. Deciding all clashes together avoids that
- **Exams excluded from budgets**: quizzes and end-terms are compulsory and never counted as classes
- **Manual marks persist**: the attendance tab is rebuilt on every refresh, but marks are read first and written back
- **Locale-proof dates**: day-off dates are stored as DD/MM/YYYY text and labels are written as English text, so the sheet's region setting cannot change them

---

## 📸 Screenshots

### 📌 Today's Classes
![Today's Classes](screenshots/Today.jpg)

### My TT
![My Courses](screenshots/tt.jpg)

### Original TT
![Original](screenshots/main.jpg)

### ⚠️ Conflicts
![Conflicts](screenshots/conflicts.jpg)

### 📊 Weekly Summary
![Weekly Summary](screenshots/weekly.jpg)

### ✏️ Mark Attendance
![Mark Attendance](screenshots/attendance.jpg)

---

## 👩‍💻 Author

Built by Shobhit Arora for a friend, to manage a full-term MBA/PGP timetable with many concurrent courses, daily schedule updates and an 80% attendance requirement.
