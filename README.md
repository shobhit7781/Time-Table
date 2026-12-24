<div align="center">

# 🌸 Smart Timetable

**An automated timetable planner built in Google Sheets that decides which clashing classes to attend, so every course stays above 80% attendance.**

![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-4285F4?style=for-the-badge&logo=google&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black)
![Google Sheets](https://img.shields.io/badge/Google%20Sheets-34A853?style=for-the-badge&logo=googlesheets&logoColor=white)

### [🌸 Open the Live Demo](https://docs.google.com/spreadsheets/d/1cWQevzpAMjwAqMRn7fj5Zlo5yCtBlmMV__0nCGJQumE/edit?usp=sharing)
<sub>A view-only copy with made-up courses that refreshes itself every day</sub>

![Weekly Summary](screenshots/weekly.jpg)

</div>

---

## 💡 The Problem

An MBA student takes 8 courses from a master timetable shared by the whole batch. Classes clash, the schedule changes often, and dropping below **80% attendance** in any course has consequences. Working out by hand which class to attend in every clash, all term long, is slow and error prone.

## ✅ The Solution

A self-updating Google Sheet that reads the master timetable, builds a personal schedule, and **plans every clash across the whole term**, with a clear reason for each decision.

---

## ✨ Highlights

| | |
|---|---|
| 🧠 **Whole-term planning** | Decides all clashes together using bipartite matching, instead of greedy day-by-day choices |
| 📏 **80% rule built in** | Each course gets a 20% skip budget, and the planner keeps as many courses within it as possible |
| 📝 **Exams first** | Classes that clash with a quiz or exam are skipped automatically |
| ✏️ **Learns from reality** | Mark what was actually attended and the plan recalculates |
| 🔄 **Hands-free** | Refreshes every morning and evening, and when the sheet is opened |
| 🛡️ **Safe by design** | A refresh that finds bad data stops before overwriting anything |
| 📊 **Visual summary** | Weekly stacked chart with a trend line, plus a term split donut |

---

## 🧠 How the Planner Works

1. **Lock in the fixed skips:** days off, attendance already marked, and classes clashing with exams.
2. **Work out each course's need:** how many clashes it must attend to stay within its skip budget.
3. **Match clashes to courses** with an augmenting-path algorithm, so every course gets the attendance it needs wherever that is possible.
4. **Assign the rest** to the course with the fewest skips left.

> Tested against brute force on **400 random timetables**: it never left more courses over budget than the best possible answer.

---

## 📸 Screenshots

<table>
<tr>
<td width="50%"><b>📌 Today's Classes</b><br><img src="screenshots/Today.jpg"></td>
<td width="50%"><b>✏️ Mark Attendance</b><br><img src="screenshots/attendance.jpg"></td>
</tr>
</table>

**⚠️ Conflicts: skip budgets and every clash decision explained**
![Conflicts](screenshots/conflicts.jpg)

**🗓️ My Courses: the full term at a glance**
![My Courses](screenshots/tt.jpg)

<sub>Course names and rooms are blurred for privacy.</sub>

---

## 🛠️ Built With

**Google Apps Script (JavaScript)** · Spreadsheet Service · Embedded Charts · Time and Edit Triggers · Lock and Properties Services

<details>
<summary><b>⚙️ Setup</b></summary>

<br>

1. In your Google Sheet, open **Extensions → Apps Script** and paste in `code.gs`
2. Fill in the settings at the top: master sheet URL, tab name, courses and exam codes
3. Run `refreshTimetable` once and allow access
4. Reload the sheet and choose **🌸 Timetable → Set up automatic refresh**

To try it without a real timetable, paste `demo/demo.gs` instead and run `setupDemo`. It builds a full term of made-up classes.

</details>

---

<div align="center">

Built by **Shobhit Arora** for a friend's MBA/PGP timetable

</div>
