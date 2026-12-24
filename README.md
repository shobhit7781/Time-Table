# 🌸 Smart Timetable

A Google Sheets + Apps Script tool that turns an institute's master timetable into a personal one. It picks your courses, decides which class to attend when two clash, and keeps every course above 80% attendance.

## What it does

- Pulls your classes, quizzes and exams from the master sheet automatically
- When classes clash, plans the whole term at once so as few courses as possible go over the 20% skip budget
- Skips a class automatically if a quiz or exam is in the same slot
- Lets you mark what you actually attended, and adjusts the plan
- Lets you add days off by typing just `14/12` or `4/2`
- Refreshes itself every morning and evening

## Tabs

| Tab | What it shows |
|---|---|
| 📌 Today's Classes | Today's schedule and a quick budget status |
| ✏️ Mark Attendance | Mark past classes as Attended or Skipped |
| My Courses | Full term grid: dates × time slots |
| ⚠️ Conflicts | Skip budgets, attendance % and every clash decision |
| 📊 Weekly Summary | Classes per week, with charts |
| Personal Days Off | Dates you will be away |
| 🩺 Issues Log | Anything that needs fixing after a refresh |

## Setup

1. In your Google Sheet, open **Extensions → Apps Script** and paste in `code.gs`
2. Fill in the settings at the top: master sheet URL, tab name, your courses and exam codes
3. Run `refreshTimetable` once and allow access
4. Reload the sheet and choose **🌸 Timetable → Set up automatic refresh**

## Screenshots

### 📌 Today's Classes
![Today's Classes](screenshots/Today.jpg)

### My Courses
![My Courses](screenshots/tt.jpg)

### ⚠️ Conflicts
![Conflicts](screenshots/conflicts.jpg)

### 📊 Weekly Summary
![Weekly Summary](screenshots/weekly.jpg)

### ✏️ Mark Attendance
![Mark Attendance](screenshots/attendance.jpg)

## Author

Built by Shobhit Arora for a friend's MBA/PGP timetable.
