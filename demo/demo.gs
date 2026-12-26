// ====================== SETTINGS ======================
const MASTER_URL = ''; // empty = read the demo tab inside this spreadsheet
const MASTER_TAB = 'Post-Bid TT Demo';

const MY_COURSES = ['FIN A', 'MKT B', 'OPS', 'STRAT A', 'DATA', 'HRM', 'ECO B', 'LEAD'];
const SKIP_BUDGET_PCT = 0.20;
const STUDENT_NAME = ''; // shown in the greeting on Today's Classes, e.g. 'Riya'

// Quizzes and end-terms like Q1-XYZ, Q2-XYZ, ET-XYZ are detected automatically for your courses.
// Only add codes here if they use some other format. Example:
//   'Q1-COURSE1': { course: 'COURSE1', type: 'quiz' },
//   'ET-COURSE1': { course: 'COURSE1', type: 'exam' },
const EXAM_COURSE_MAP = {
  'Q1-FIN':   { course: 'FIN A',   type: 'quiz' },
  'Q1-DATA':  { course: 'DATA',    type: 'quiz' },
  'Q2-DATA':  { course: 'DATA',    type: 'quiz' },
  'ET-OPS':   { course: 'OPS',     type: 'exam' },
  'ET-STRAT': { course: 'STRAT A', type: 'exam' },
  'ET-MKT':   { course: 'MKT B',   type: 'exam' }
};
// ======================================================

// Daily line shown under the date on Today's Classes. Edit or add your own; one is picked per day.
const DAILY_LINES = [
  'Small steps every day add up to big things 🌷',
  'You are doing better than you think ✨',
  'One class at a time, one day at a time 🌸',
  'Coffee first, then conquer the day ☕',
  'Be proud of how far you have come 💫',
  'Progress, not perfection 🌿',
  'Today is a good day to have a good day 🌼',
  'Your future self will thank you for today 💌',
  'Breathe in, show up, shine ✨',
  'Hard work looks good on you 💖',
  'Stay curious, stay kind, stay you 🌙',
  'Rest is part of the plan too 🛁',
  'You have survived every hard day so far 🌻',
  'Make today a little bit lovely 🎀',
  'Done is better than perfect 📝',
  'Believe in the version of you that is still growing 🌱',
  'Good things take time, and so do degrees 🎓',
  'A little progress each day is still progress 🐾',
  'You are capable of amazing things 🌈',
  'Romanticise the little wins today 🍓',
  'Focus on what you can control 🕊️',
  'Drink water, stay calm, keep going 💧',
  'Your pace is the right pace 🐢',
  'Learning is a gift you give yourself 🎁',
  'Big dreams, small steps 🌟',
  'Be gentle with yourself today 🧸',
  'You bring something nobody else can 💐',
  'Sunshine mindset, even on cloudy days ☀️',
  'Show up for yourself today 💪',
  'Almost there. Keep blooming 🌺'
];

const DATE_COL_INDEX = 0;
const ROOM_COL_INDEX = 1;
const SLOT_COL_INDEXES = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
const LUNCH_SLOT = 3;
const SLOT_LABELS = [
  'S1  9:00-10:15am', 'S2  10:30-11:45am', 'S3  12:00-1:15pm',
  'Lunch/Break',
  'S4  2:30-3:45pm', 'S5  4:00-5:15pm', 'S6  5:30-6:45pm',
  'S7  7:00-8:15pm', 'S8  8:45-10:00pm', 'S9  10:15-11:30pm'
];
const LAST_COL_TO_READ = 12;

const SHEET_TODAY = "📌 Today's Classes";
const SHEET_ATTENDANCE = '✏️ Mark Attendance';
const SHEET_MY_COURSES = '🗓️ My Courses';
const SHEET_CONFLICTS = '⚠️ Conflicts';
const SHEET_WEEKLY = '📊 Weekly Summary';
const SHEET_DAYS_OFF = '🌴 Personal Days Off';
// Older tab names, renamed automatically so nothing typed there is lost
const OLD_TAB_NAMES = { 'My Courses': SHEET_MY_COURSES, 'Personal Days Off': SHEET_DAYS_OFF };
const SHEET_ISSUES = '🩺 Issues Log';

const ATT_STATUS = { ATTENDED: 'Attended', SKIPPED: 'Skipped' };
const STALE_HOURS_ON_OPEN = 3;      // refresh on open if last refresh is older than this

const FONT = 'Quicksand';
const C = {
  titleBg: '#C9A0C2', titleText: '#FFFFFF',
  headerBg: '#B9A4D1', headerText: '#FFFFFF',
  legendText: '#9C7FA8',
  bandPink: '#FDF1F6', bandLavender: '#F3EEFB',
  attendBg: '#E2F4EA', attendText: '#1B4332',
  skipBg: '#FBE3EC', skipText: '#B36A8C',
  emptyBg: '#FFFFFF',
  safeBg: '#E2F4EA', safeText: '#3F7D5E',
  overBg: '#F8CBD6', overText: '#9C3F57',
  warnBg: '#FBEFC9', warnText: '#7B5800',
  border: '#E6D3E3',
  totalBg: '#D9C3E0', totalText: '#5B3D6B',
  daysOffHeaderBg: '#F7E8C9', daysOffText: '#8A6A2E',
  issuesHeaderBg: '#D8CCEB',
  issuesOk: '#E2F4EA', issuesWarn: '#FBEFC9', issuesInfo: '#E6E1F7', issuesErr: '#F8CBD6',
  quizBg: '#FFFBEA', quizText: '#7B5800',
  examBg: '#FFF0E6', examText: '#8B3500',
  lunchBg: '#FFF5E6', lunchText: '#A0622A'
};
const TAB_COLORS = {
  myCourses: '#F3B6CE', conflicts: '#C7AEDD', weekly: '#A8DCC3',
  daysOff: '#F4D58D', issues: '#C9C2DA', today: '#F2A9C4', attendance: '#B9D4E8'
};

// ====================== MENU & TRIGGERS ======================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌸 Timetable')
    .addItem('🔄 Refresh now', 'refreshTimetable')
    .addSeparator()
    .addItem('⏰ Set up automatic refresh', 'setupTriggers')
    .addToUi();
}

// Refreshes daily at ~6am and ~6pm, and on open if data is older than STALE_HOURS_ON_OPEN.
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'refreshTimetable' || f === 'autoRefreshOnOpen') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refreshTimetable').timeBased().everyDays(1).atHour(6).create();
  ScriptApp.newTrigger('refreshTimetable').timeBased().everyDays(1).atHour(18).create();
  ScriptApp.newTrigger('autoRefreshOnOpen').forSpreadsheet(SpreadsheetApp.getActive()).onOpen().create();
  try {
    SpreadsheetApp.getUi().alert('Automatic refresh is set: every day around 6am and 6pm, and when you open the sheet if the data is more than ' + STALE_HOURS_ON_OPEN + ' hours old.');
  } catch (e) { /* no UI when run from editor */ }
}

function autoRefreshOnOpen() {
  const last = Number(PropertiesService.getDocumentProperties().getProperty('lastRefresh') || 0);
  if (Date.now() - last < STALE_HOURS_ON_OPEN * 3600 * 1000) return;
  SpreadsheetApp.getActive().toast('Updating your timetable...', '🌸 Timetable', 10);
  refreshTimetable();
}

// ====================== MAIN ======================
function refreshTimetable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    addHistory('⚠️ Skipped', 'Another refresh was already running.');
    return;
  }
  try { doRefresh(ss); } finally { lock.releaseLock(); }
}

function doRefresh(ss) {
  Object.keys(OLD_TAB_NAMES).forEach(oldName => {
    const old = ss.getSheetByName(oldName);
    if (old && !ss.getSheetByName(OLD_TAB_NAMES[oldName])) old.setName(OLD_TAB_NAMES[oldName]);
  });
  const tz = Session.getScriptTimeZone();
  let issues = [];

  try {
    const cfg = { masterUrl: MASTER_URL, masterTab: MASTER_TAB, courses: MY_COURSES, skipPct: SKIP_BUDGET_PCT, exams: EXAM_COURSE_MAP };
    const sessions = readMasterSessions(cfg, tz, issues);

    if (sessions.length === 0) {
      issues.push({ type: 'ERROR', detail: 'No matching sessions found. Refresh ABORTED, existing tabs left untouched. Check MASTER_URL, MASTER_TAB and MY_COURSES at the top of the script.' });
      logIssues(ss, issues); return;
    }

    PropertiesService.getDocumentProperties().setProperties({ termStart: sessions[0].dateKey, termEnd: sessions[sessions.length - 1].dateKey });
    const overrideMap = readAttendanceOverrides(ss);
    const daysOff = readDaysOff(ss, tz);
    const todayKey = formatDateKey(new Date(), tz);

    const plan = computePlan(sessions, cfg.courses, cfg.skipPct, overrideMap, daysOff, todayKey);
    issues = issues.concat(plan.issues);
    cfg.courses.forEach(c => { if (plan.totals[c] === 0) issues.push({ type: 'WARNING', detail: `No regular sessions found for "${c}". Check its spelling in MY_COURSES against the master sheet.` }); });
    plan.alerts.forEach(a => issues.push({ type: 'WARNING', detail: a }));

    writeMyCoursesGrid(ss, sessions, tz);
    writeAttendanceTab(ss, sessions, tz, overrideMap, todayKey);
    writeConflicts(ss, cfg.courses, plan, tz);
    writeWeeklySummary(ss, sessions, cfg.courses, plan, tz);
    styleDaysOffTab(ss);
    writeTodayClasses(ss, sessions, tz, todayKey, plan);

    PropertiesService.getDocumentProperties().setProperty('lastRefresh', String(Date.now()));
    const nClass = sessions.filter(s => s.type === 'class').length;
    issues.push({ type: 'OK', detail: `Refreshed successfully. ${nClass} classes + ${sessions.length - nClass} exams/quizzes found.` });
    logIssues(ss, issues);

  } catch (err) {
    logIssues(ss, issues.concat([{ type: 'ERROR', detail: 'Refresh failed: ' + err.message + '. Existing tabs were left untouched.' }]));
    throw err;
  }
}

// ====================== READ MASTER ======================
function readMasterSessions(cfg, tz, issues) {
  // Leave MASTER_URL empty to read the timetable from a tab in this same spreadsheet
  const masterSS = cfg.masterUrl ? SpreadsheetApp.openByUrl(cfg.masterUrl) : SpreadsheetApp.getActiveSpreadsheet();
  const master = masterSS.getSheetByName(cfg.masterTab);
  if (!master) {
    const names = masterSS.getSheets().map(s => '"' + s.getName() + '"').join(', ');
    throw new Error(`Tab "${cfg.masterTab}" not found in the master spreadsheet. Tabs available: ${names}`);
  }

  const lastRow = master.getLastRow();
  const startRow = findDataStartRow(master, lastRow);
  if (startRow === -1) throw new Error('Could not find any date rows in column A of the master tab.');
  const data = master.getRange(startRow, 1, lastRow - startRow + 1, LAST_COL_TO_READ).getValues();

  const courseByNorm = {};
  cfg.courses.forEach(c => courseByNorm[normalizeCourseCode(c)] = c);
  const examByNorm = {};
  Object.keys(cfg.exams).forEach(code => examByNorm[normalizeCourseCode(code)] = code);
  const fuzzy = {};
  const noteFuzzy = (raw, to) => { const k = raw + '→' + to; fuzzy[k] = fuzzy[k] || { raw, to, n: 0 }; fuzzy[k].n++; };
  const findExam = text => cfg.exams[text] ? text : examByNorm[normalizeCourseCode(text)];

  const sessions = [];
  data.forEach(row => {
    const date = parseDateFromCell(row[DATE_COL_INDEX]);
    if (!date) return;
    const dateKey = formatDateKey(date, tz);
    const room = String(row[ROOM_COL_INDEX] || '').trim();

    SLOT_COL_INDEXES.forEach((colIdx, slotIdx) => {
      const text = String(row[colIdx] || '').trim();
      if (!text) return;
      const base = { date, dateKey, slotIndex: slotIdx, slotLabel: SLOT_LABELS[slotIdx], room, skipped: false, override: '' };

      const m = text.match(/^(.+?)\s+(\d+)$/);
      const examCode = findExam(text) || (m ? findExam(m[1].trim()) : null);
      if (examCode) {
        if (examCode !== text) noteFuzzy(text, examCode);
        const info = cfg.exams[examCode];
        sessions.push(Object.assign(base, { course: info.course, sessionNum: 0, type: info.type, examCode }));
        return;
      }
      const auto = autoExam(text, cfg.courses);
      if (auto) {
        sessions.push(Object.assign(base, { course: auto.course, sessionNum: 0, type: auto.type, examCode: auto.code }));
        return;
      }
      if (!m) return;
      const raw = m[1].trim();
      const course = cfg.courses.indexOf(raw) !== -1 ? raw : courseByNorm[normalizeCourseCode(raw)];
      if (!course) return;
      if (course !== raw) noteFuzzy(raw, course);
      sessions.push(Object.assign(base, { course, sessionNum: parseInt(m[2], 10), type: 'class', examCode: null }));
    });
  });

  Object.keys(fuzzy).forEach(k => {
    const f = fuzzy[k];
    issues.push({ type: 'INFO', detail: `Matched "${f.raw}" in the master sheet to "${f.to}" (${f.n} cells). Spelling differed slightly.` });
  });

  sessions.sort((a, b) => (a.dateKey < b.dateKey ? -1 : a.dateKey > b.dateKey ? 1 : 0) || a.slotIndex - b.slotIndex);
  return sessions;
}

// ====================== PLANNING (pure logic, no Sheets calls) ======================
// Whole-term planner:
//  Phase 1: lock in skips that can't change (days off, manual marks, quiz/exam slots).
//  Phase 2: decide every open clash at once. A matching step first guarantees each course
//           attends enough clashes to stay within budget wherever that is possible; any
//           clashes left over go to the course with the fewest skips left (ties: the
//           smaller course, where each skip costs more attendance %).
function attKey(s) { return s.course + '|' + s.sessionNum; }

function computePlan(sessions, courses, skipPct, overrideMap, daysOff, todayKey) {
  const issues = [];
  const classes = sessions.filter(s => s.type === 'class');
  const totals = {}, budget = {}, used = {};
  courses.forEach(c => { totals[c] = 0; used[c] = 0; });
  classes.forEach(s => { if (totals[s.course] !== undefined) totals[s.course]++; });
  courses.forEach(c => budget[c] = Math.floor(totals[c] * skipPct));
  classes.forEach(s => { s.override = overrideMap[attKey(s)] || ''; s.skipped = false; });

  const slots = {};
  sessions.forEach(s => {
    const k = s.dateKey + '|' + s.slotIndex;
    if (!slots[k]) slots[k] = { dateKey: s.dateKey, slotLabel: s.slotLabel, slotIndex: s.slotIndex, classes: [], exams: [] };
    (s.type === 'class' ? slots[k].classes : slots[k].exams).push(s);
  });
  const keys = Object.keys(slots).sort((a, b) => {
    const [da, sa] = a.split('|'), [db, sb] = b.split('|');
    return da < db ? -1 : da > db ? 1 : Number(sa) - Number(sb);
  });

  const decisions = [], dayOffDecision = {}, open = [];
  const setSkip = (s, val) => { s.skipped = val; if (val && used[s.course] !== undefined) used[s.course]++; };
  const lbl = s => `${s.course} (${s.room})`;
  const skipList = g => g.classes.filter(s => s.skipped).map(s => '🚫 ' + s.course).join(' + ') || '-';

  // ---------- Phase 1 ----------
  keys.forEach(k => {
    const g = slots[k];
    if (!g.classes.length) return;

    if (daysOff.has(g.dateKey)) {
      g.classes.forEach(s => setSkip(s, s.override !== ATT_STATUS.ATTENDED));
      let d = dayOffDecision[g.dateKey];
      if (!d) {
        d = dayOffDecision[g.dateKey] = { date: g.dateKey, slot: 'Full day', set: new Set(), attend: '(Day off)', reason: 'Personal day off, all classes skipped.' };
        decisions.push(d);
      }
      g.classes.forEach(s => d.set.add(s.course));
      return;
    }

    if (g.exams.length) {
      const ex = g.exams.map(e => `${e.type === 'exam' ? '📋' : '📝'} ${e.examCode}`).join(' + ');
      g.classes.forEach(s => {
        if (s.override === ATT_STATUS.ATTENDED) {
          setSkip(s, false);
          issues.push({ type: 'WARNING', detail: `${s.course} #${s.sessionNum} on ${g.dateKey} is marked Attended, but ${ex} (compulsory) is in the same slot. Please double check.` });
        } else setSkip(s, true);
      });
      decisions.push({ date: g.dateKey, slot: g.slotLabel, courses: g.exams.map(e => e.examCode).concat(g.classes.map(lbl)).join(' / '), attend: `${ex} (compulsory)`, skip: skipList(g), reason: 'A compulsory quiz/exam is in this slot, so the class is skipped.' });
      return;
    }

    const attended = g.classes.filter(s => s.override === ATT_STATUS.ATTENDED);
    const undecided = g.classes.filter(s => !s.override);
    g.classes.forEach(s => { if (s.override) setSkip(s, s.override === ATT_STATUS.SKIPPED); });

    if (g.classes.length === 1) { if (undecided.length) setSkip(undecided[0], false); return; }

    const base = { date: g.dateKey, slot: g.slotLabel, courses: g.classes.map(lbl).join(' / ') };
    if (attended.length > 1) {
      issues.push({ type: 'WARNING', detail: `You marked ${attended.map(s => s.course).join(' and ')} both as Attended on ${g.dateKey} (${g.slotLabel}), which is an impossible clash. Please double check.` });
    }
    if (attended.length) {
      undecided.forEach(s => setSkip(s, true));
      decisions.push(Object.assign(base, { attend: `✅ ${lbl(attended[0])}`, skip: skipList(g), reason: 'You manually marked your actual attendance for this clash.' }));
      return;
    }
    if (!undecided.length) {
      decisions.push(Object.assign(base, { attend: '(none)', skip: skipList(g), reason: 'You manually marked all as Skipped.' }));
      return;
    }
    if (undecided.length === 1) {
      setSkip(undecided[0], false);
      decisions.push(Object.assign(base, { attend: `✅ ${lbl(undecided[0])}`, skip: skipList(g), reason: 'Only one option left after your manual entries.' }));
      return;
    }
    const d = Object.assign(base, { attend: '', skip: '', reason: '' });
    decisions.push(d);
    open.push({ g, U: undecided, d, keep: null });
  });

  const fixedUsed = Object.assign({}, used);

  // ---------- Phase 2 ----------
  const nClash = {}, need = {}, load = {};
  open.forEach(o => o.U.forEach(s => { nClash[s.course] = (nClash[s.course] || 0) + 1; }));
  Object.keys(nClash).forEach(c => {
    const cap = (budget[c] !== undefined ? budget[c] : 0) - (fixedUsed[c] || 0);
    need[c] = Math.min(nClash[c], Math.max(0, nClash[c] - cap)); // clashes this course must attend
    load[c] = [];
  });

  // Matching (augmenting paths): give each course the attends it needs, if at all possible
  function augment(i, visited) {
    for (const s of open[i].U) {
      const c = s.course;
      if (visited.has(c) || !need[c]) continue;
      visited.add(c);
      if (load[c].length < need[c]) { load[c].push(i); open[i].keep = s; return true; }
      for (let j = 0; j < load[c].length; j++) {
        if (augment(load[c][j], visited)) { load[c][j] = i; open[i].keep = s; return true; }
      }
    }
    return false;
  }
  open.forEach((o, i) => augment(i, new Set()));

  // Leftover clashes: attend the course with the fewest skips left (projected over the whole term)
  const proj = {};
  Object.keys(nClash).forEach(c => proj[c] = (fixedUsed[c] || 0) + nClash[c] - load[c].length);
  open.forEach(o => {
    if (o.keep) return;
    const left = s => (budget[s.course] !== undefined ? budget[s.course] : 0) - proj[s.course];
    const best = o.U.slice().sort((a, b) => left(a) - left(b) || (totals[a.course] || 0) - (totals[b.course] || 0))[0];
    o.keep = best;
    proj[best.course]--;
  });

  open.forEach(o => o.U.forEach(s => setSkip(s, s !== o.keep)));

  // Explanations use the final numbers
  const tally = c => `${used[c]}/${budget[c]} skips`;
  open.forEach(o => {
    const others = o.U.filter(s => s !== o.keep);
    o.d.attend = `✅ ${lbl(o.keep)}`;
    o.d.skip = skipList(o.g);
    o.d.reason = `Best plan for the whole term: ${o.keep.course} ends at ${tally(o.keep.course)}, ` +
      others.map(s => `${s.course} ends at ${tally(s.course)}`).join(', ') + '.';
  });
  decisions.forEach(d => {
    if (d.set) { const list = [...d.set]; d.courses = list.join(' / '); d.skip = list.map(c => '🚫 ' + c).join(' + '); delete d.set; }
  });

  // ---------- Stats + alerts ----------
  const stats = {}, alerts = [];
  let unmarkedTotal = 0;
  const minPct = Math.round((1 - skipPct) * 100);
  courses.forEach(c => {
    const held = classes.filter(s => s.course === c && s.dateKey <= todayKey);
    const unmarked = held.filter(s => !s.override && s.dateKey < todayKey).length;
    unmarkedTotal += unmarked;
    stats[c] = { held: held.length, attended: held.filter(s => !s.skipped).length, unmarked };
    const left = budget[c] - used[c];
    if (left < 0) {
      const why = fixedUsed[c] > budget[c] ? 'Your days off / marked skips alone already use more than the budget.'
        : 'This timetable has more clashes than the budget can absorb, so it cannot be avoided.';
      alerts.push(`${c} is over its skip budget (${used[c]} skips, budget ${budget[c]}), so attendance drops below ${minPct}%. ${why}`);
    } else if (left === 0 && budget[c] > 0 && classes.some(s => s.course === c && s.dateKey > todayKey)) {
      alerts.push(`${c} has no skips left. Attend every remaining ${c} class.`);
    }
  });

  return { totals, budget, used, decisions, stats, alerts, unmarkedTotal, issues };
}

// ====================== HELPERS ======================
// Recognises quiz / exam cells automatically: Q1-MAM, Q2- PFSA, ET-LeOp, MT-DPS (any spacing or case).
// The subject is matched to your course, so "PFSA" finds "PFSA A". Q = quiz, ET/MT = exam.
// Cells for courses you are not taking are ignored. EXAM_COURSE_MAP still works for odd codes.
function autoExam(text, courses) {
  const m = String(text).trim().match(/^(Q\d+|ET|MT)\s*-\s*(.+?)(?:\s+\d+)?$/i);
  if (!m) return null;
  const subject = normalizeCourseCode(m[2]);
  const course = courses.find(c => normalizeCourseCode(c) === subject) ||
                 courses.find(c => normalizeCourseCode(c).startsWith(subject + ' '));
  if (!course) return null;
  const kind = m[1].toUpperCase();
  return { course, type: kind.charAt(0) === 'Q' ? 'quiz' : 'exam', code: kind + '-' + m[2].trim() };
}

function normalizeCourseCode(s) { return String(s).trim().toUpperCase().replace(/[-_]+/g, ' ').replace(/\s+/g, ' '); }

function findDataStartRow(sheet, lastRow) {
  const colA = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (let i = 0; i < colA.length; i++) { if (parseDateFromCell(colA[i][0])) return i + 1; }
  return -1;
}

function parseDateFromCell(cell) {
  if (cell instanceof Date) return cell;
  const text = String(cell).trim();
  if (!text) return null;
  let d = new Date(text);
  if (!isNaN(d)) return d;
  const m = text.match(/(\w+\s+\d{1,2},?\s+\d{4})/);
  if (m) { d = new Date(m[1]); if (!isNaN(d)) return d; }
  return null;
}

// Wipes a tab completely: values, formats, dropdowns, merges, hidden rows/columns, freezes, row heights.
function resetSheet(sheet) {
  const r = sheet.getMaxRows(), c = sheet.getMaxColumns();
  const all = sheet.getRange(1, 1, r, c);
  sheet.setFrozenRows(0); sheet.setFrozenColumns(0);
  sheet.getCharts().forEach(ch => sheet.removeChart(ch));
  all.breakApart();
  all.clearDataValidations();
  sheet.clear();
  sheet.clearConditionalFormatRules();
  sheet.showColumns(1, c);
  sheet.showRows(1, r);
  sheet.setRowHeights(1, r, 21);
  sheet.setHiddenGridlines(true);
}

function formatDateKey(date, tz) { return Utilities.formatDate(date, tz, 'yyyy-MM-dd'); }
function keyToDate(dateKey) { const p = dateKey.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function formatDateDisplay(dateKey, tz) { return Utilities.formatDate(keyToDate(dateKey), tz, 'EEE, d MMM yyyy'); }
function pct(a, b) { return b ? Math.round((a / b) * 100) + '%' : '-'; }

// Personal Days Off: column A is plain text so typing is never misread as US MM/DD.
// Accepts 14/12, 4/2, 4-2, 04.02, 4/2/27, 4/2/2027 (always DAY first). No year = the year inside the current term.
function readDaysOff(ss, tz) {
  let sheet = ss.getSheetByName(SHEET_DAYS_OFF);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DAYS_OFF);
    sheet.getRange(1, 1, 1, 2).setValues([['Date (DD/MM)', 'Day']]);
  }
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, 1).setNumberFormat('@');
  const set = new Set();
  const last = sheet.getLastRow();
  for (let row = 2; row <= last; row++) {
    const d = normalizeDayOffCell(sheet, row, tz);
    if (d) set.add(formatDateKey(d, tz));
  }
  return set;
}

// Reads one cell, rewrites it as DD/MM/YYYY text, puts the weekday in column B. Returns the Date or null.
function normalizeDayOffCell(sheet, row, tz) {
  const cell = sheet.getRange(row, 1), info = sheet.getRange(row, 2);
  const v = cell.getValue();
  if (v === '' || v === null) { info.setValue(''); return null; }
  const d = parseDayOff(v, tz);
  if (!d) {
    info.setValue('⚠️ Type it like 14/12 or 4/2').setFontColor(C.overText).setFontStyle('normal');
    return null;
  }
  const text = Utilities.formatDate(d, tz, 'dd/MM/yyyy');
  if (String(v) !== text) cell.setNumberFormat('@').setValue(text);
  info.setValue(Utilities.formatDate(d, tz, 'EEE, d MMM yyyy')).setFontColor(C.legendText).setFontStyle('italic');
  return d;
}

function parseDayOff(v, tz) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate()); // older entries
  const m = String(v).trim().match(/^(\d{1,2})\s*[\/\-. ]\s*(\d{1,2})(?:\s*[\/\-. ]\s*(\d{2}|\d{4}))?$/);
  if (!m) return null;
  const day = Number(m[1]), mon = Number(m[2]);
  let year = m[3] ? Number(m[3]) : null;
  if (year !== null && year < 100) year += 2000;
  if (mon < 1 || mon > 12 || day < 1 || day > 31) return null;
  const make = y => { const d = new Date(y, mon - 1, day); return d.getMonth() === mon - 1 ? d : null; };
  if (year) return make(year);

  const now = new Date(), y0 = now.getFullYear();
  const cands = [y0 - 1, y0, y0 + 1].map(make).filter(Boolean);
  const props = PropertiesService.getDocumentProperties();
  const ts = props.getProperty('termStart'), te = props.getProperty('termEnd');
  if (ts && te) {
    const inTerm = cands.find(d => { const k = formatDateKey(d, tz); return k >= ts && k <= te; });
    if (inTerm) return inTerm;
  }
  const cutoff = new Date(y0, now.getMonth(), now.getDate() - 45);
  return cands.find(d => d >= cutoff) || make(y0);
}

// Converts dates as soon as they are typed (no refresh needed for the conversion itself).
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_DAYS_OFF || e.range.getColumn() !== 1) return;
  const tz = Session.getScriptTimeZone();
  for (let i = 0; i < e.range.getNumRows(); i++) {
    const row = e.range.getRow() + i;
    if (row > 1) normalizeDayOffCell(sheet, row, tz);
  }
}

// ====================== ✏️ Mark Attendance ======================
// Marks are matched by course + session number, so they survive reschedules.
function readAttendanceOverrides(ss) {
  const sheet = ss.getSheetByName(SHEET_ATTENDANCE);
  const map = {};
  if (sheet && sheet.getLastRow() > 3) {
    sheet.getRange(4, 1, sheet.getLastRow() - 3, 8).getValues().forEach(r => {
      const status = r[3], course = r[6], sessionNum = r[7];
      if (!course) return;
      if (status === ATT_STATUS.ATTENDED || status === ATT_STATUS.SKIPPED) map[course + '|' + sessionNum] = status;
    });
  }
  return map;
}

function writeAttendanceTab(ss, sessions, tz, overrideMap, todayKey) {
  const sheet = ss.getSheetByName(SHEET_ATTENDANCE) || ss.insertSheet(SHEET_ATTENDANCE);
  resetSheet(sheet);

  const relevant = sessions.filter(s => s.type === 'class' && s.dateKey <= todayKey);

  sheet.getRange(1, 1, 1, 4).merge().setValue('✏️  Mark What You Actually Attended  ✏️')
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(14)
    .setHorizontalAlignment('center').setFontFamily(FONT);
  sheet.getRange(2, 1, 1, 4).merge().setValue('Only today + past classes shown. Exams & quizzes are compulsory, so not listed here.')
    .setFontColor(C.legendText).setFontStyle('italic').setFontSize(9)
    .setHorizontalAlignment('center').setFontFamily(FONT);

  if (!relevant.length) {
    sheet.getRange(3, 1, 1, 4).merge().setValue('🌸  Nothing to mark yet. Check back once classes start!  🌸')
      .setBackground(C.bandLavender).setFontColor(C.legendText).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily(FONT);
    sheet.setRowHeight(3, 40);
    sheet.setColumnWidth(1, 110); sheet.setColumnWidth(2, 170);
    sheet.setColumnWidth(3, 90); sheet.setColumnWidth(4, 110);
    sheet.setTabColor(TAB_COLORS.attendance);
    return;
  }

  const headerRow = 3;
  sheet.getRange(headerRow, 1, 1, 4).setValues([['Date', 'Class', 'Room', 'Status']])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setFontFamily(FONT).setHorizontalAlignment('center');

  let lastDateKey = null, band = 0;
  const values = [], bgs = [], colors = [], weights = [];
  relevant.forEach(s => {
    if (s.dateKey !== lastDateKey) { band = 1 - band; lastDateKey = s.dateKey; }
    const status = overrideMap[attKey(s)] || '';
    const bg = band ? C.bandPink : C.bandLavender;
    values.push([Utilities.formatDate(s.date, tz, 'EEE, d MMM'), `${s.slotLabel.split(' ')[0]} · ${s.course} #${s.sessionNum}`, s.room, status, s.date, s.slotIndex, s.course, s.sessionNum]);
    bgs.push([bg, bg, bg, bg]);
    colors.push([status === ATT_STATUS.ATTENDED ? C.attendText : status === ATT_STATUS.SKIPPED ? C.skipText : '#000000']);
    weights.push([status ? 'bold' : 'normal']);
  });

  const first = headerRow + 1, n = values.length;
  sheet.getRange(first, 1, n, 3).setNumberFormat('@'); // keep date labels as English text in any locale
  sheet.getRange(first, 1, n, 8).setValues(values);
  sheet.getRange(first, 1, n, 4).setBackgrounds(bgs).setFontFamily(FONT);
  sheet.getRange(first, 4, n, 1).setFontColors(colors).setFontWeights(weights)
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([ATT_STATUS.ATTENDED, ATT_STATUS.SKIPPED], true).setAllowInvalid(true).build());

  sheet.getRange(headerRow, 1, n + 1, 4).setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
  // Colour the Status cell the moment a choice is made, without waiting for a refresh
  const statusCells = sheet.getRange(first, 4, n, 1);
  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(ATT_STATUS.ATTENDED)
      .setBackground(C.attendBg).setFontColor(C.attendText).setBold(true).setRanges([statusCells]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(ATT_STATUS.SKIPPED)
      .setBackground(C.skipBg).setFontColor(C.skipText).setBold(true).setRanges([statusCells]).build()
  ]);
  sheet.hideColumns(5, 4);
  sheet.setColumnWidth(1, 110); sheet.setColumnWidth(2, 170);
  sheet.setColumnWidth(3, 90); sheet.setColumnWidth(4, 110);
  sheet.setFrozenRows(headerRow);
  sheet.setTabColor(TAB_COLORS.attendance);
}

// ====================== 📌 Today's Classes ======================
function writeTodayClasses(ss, sessions, tz, todayKey, plan) {
  const sheet = ss.getSheetByName(SHEET_TODAY) || ss.insertSheet(SHEET_TODAY, 0);
  resetSheet(sheet);

  const todaySessions = sessions.filter(s => s.dateKey === todayKey).slice().sort((a, b) => a.slotIndex - b.slotIndex);
  const todayDisplay = Utilities.formatDate(new Date(), tz, 'EEEE, d MMMM yyyy');

  const hour = Number(Utilities.formatDate(new Date(), tz, 'H'));
  const greet = hour < 12 ? ['Good morning', '🌷'] : hour < 17 ? ['Good afternoon', '☀️'] : ['Good evening', '🌙'];
  const who = STUDENT_NAME ? ', ' + STUDENT_NAME : '';
  sheet.getRange(1, 1, 1, 4).merge().setValue(`${greet[1]}  ${greet[0]}${who}  ·  ${Utilities.formatDate(new Date(), tz, 'EEE, d MMM')}`)
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setFontFamily(FONT);

  // One quiet status line; details live in the Conflicts tab
  const over = plan.alerts.filter(a => a.indexOf('over its skip budget') !== -1).length;
  const none = plan.alerts.length - over;
  const notes = [];
  if (over) notes.push(`${over} course${over > 1 ? 's' : ''} over skip budget`);
  if (none) notes.push(`${none} with no skips left`);
  if (plan.unmarkedTotal) notes.push(`${plan.unmarkedTotal} past class${plan.unmarkedTotal > 1 ? 'es' : ''} unmarked`);
  const note = notes.length ? '⚠️ ' + notes.join('  ·  ') + '  ·  details in ' + SHEET_CONFLICTS : '✅ All courses within skip budget';
  const dayNum = Math.floor(keyToDate(todayKey).getTime() / 86400000);
  const line = DAILY_LINES.length ? DAILY_LINES[((dayNum % DAILY_LINES.length) + DAILY_LINES.length) % DAILY_LINES.length] : '';
  sheet.getRange(2, 1, 1, 4).merge().setValue(line)
    .setBackground(C.bandPink).setFontColor(C.titleBg).setFontWeight('bold')
    .setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily(FONT);
  sheet.setRowHeight(2, 30);

  // Countdown: next quiz/exam and end of term
  const daysTo = k => Math.round((keyToDate(k) - keyToDate(todayKey)) / 86400000);
  const inDays = n => n === 0 ? 'today' : n === 1 ? 'tomorrow' : `in ${n} days`;
  const nextExam = sessions.find(s => s.type !== 'class' && s.dateKey >= todayKey);
  const lastKey = sessions[sessions.length - 1].dateKey;
  const countdown = [];
  if (nextExam) countdown.push(`${nextExam.type === 'exam' ? '📋' : '📝'} ${nextExam.examCode} ${inDays(daysTo(nextExam.dateKey))}`);
  if (lastKey >= todayKey) countdown.push(`🎓 Term ends ${inDays(daysTo(lastKey))}`);
  sheet.getRange(3, 1, 1, 4).merge().setValue(countdown.join('   ·   ') || '🎓 Term complete')
    .setBackground(C.bandPink).setFontColor(C.totalText).setFontSize(10)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily(FONT);
  sheet.setRowHeight(3, 26);

  sheet.getRange(4, 1, 1, 4).merge().setValue(note)
    .setBackground(C.bandLavender).setFontColor(notes.length ? C.overText : C.safeText)
    .setFontStyle('italic').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily(FONT);
  sheet.setRowHeight(4, 24);

  const headerRow = 5;
  if (!todaySessions.length) {
    sheet.getRange(headerRow, 1, 1, 4).merge().setValue('🌸  No classes today. Enjoy the day off!  🌸')
      .setBackground(C.attendBg).setFontColor(C.attendText).setFontWeight('bold').setFontSize(12)
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily(FONT);
    sheet.setRowHeight(headerRow, 40);
  } else {
    sheet.getRange(headerRow, 1, 1, 4).setValues([['Slot', 'Course', 'Room', 'Status']])
      .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setFontFamily(FONT).setHorizontalAlignment('center');
    let row = headerRow + 1;
    todaySessions.forEach(s => {
      let bg, statusText, textColor;
      if (s.type === 'exam') { bg = C.examBg; statusText = '📋 COMPULSORY'; textColor = C.examText; }
      else if (s.type === 'quiz') { bg = C.quizBg; statusText = '📝 COMPULSORY'; textColor = C.quizText; }
      else {
        bg = s.skipped ? C.skipBg : C.attendBg;
        statusText = s.skipped ? '🚫 Skip' : '✓ Attend';
        textColor = s.skipped ? C.skipText : C.attendText;
      }
      const courseLabel = s.type !== 'class' ? (s.examCode || s.course) : `${s.course} #${s.sessionNum}`;
      sheet.getRange(row, 1, 1, 4).setValues([[s.slotLabel, courseLabel, s.room, statusText]]).setBackground(bg).setFontFamily(FONT);
      sheet.getRange(row, 4).setFontColor(textColor).setFontWeight('bold');
      if (s.type === 'class') {
        const label = '● ' + courseLabel;
        let rest = SpreadsheetApp.newTextStyle().setForegroundColor(s.skipped ? C.skipText : C.attendText);
        if (s.skipped) rest = rest.setStrikethrough(true);
        sheet.getRange(row, 2).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(label)
          .setTextStyle(0, 1, SpreadsheetApp.newTextStyle().setForegroundColor(courseDot(s.course)).setFontSize(13).build())
          .setTextStyle(2, label.length, rest.build()).build());
      }
      row++;
    });
    sheet.getRange(headerRow, 1, row - headerRow, 4).setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
    sheet.setFrozenRows(headerRow);
  }
  sheet.setColumnWidth(1, 160); sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 120); sheet.setColumnWidth(4, 130);
  sheet.setTabColor(TAB_COLORS.today);
  ss.setActiveSheet(sheet); ss.moveActiveSheet(1);
}

// ====================== 🌸 My Courses grid ======================
function writeMyCoursesGrid(ss, sessions, tz) {
  const sheet = ss.getSheetByName(SHEET_MY_COURSES) || ss.insertSheet(SHEET_MY_COURSES);
  resetSheet(sheet);
  if (!sessions.length) return;

  const nSlots = SLOT_LABELS.length;
  const numCols = 1 + nSlots;

  sheet.getRange(1, 1).setBackground(C.titleBg);
  sheet.getRange(1, 2, 1, numCols - 1).merge().setValue('🌸  My Courses Timetable  🌸')
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setFontFamily(FONT);
  sheet.getRange(2, 1).setBackground(C.bandLavender);
  sheet.getRange(2, 2, 1, numCols - 1).merge()
    .setValue('✓ = attend  ·  🚫 = skip  ·  📝 = quiz (compulsory)  ·  📋 = end term (compulsory)')
    .setFontColor(C.legendText).setFontStyle('italic').setFontSize(9)
    .setHorizontalAlignment('center').setFontFamily(FONT);

  const headerRow = 3;
  const header = ['Date'].concat(SLOT_LABELS.map((l, i) => i === LUNCH_SLOT ? '🍽️ Lunch' : l));
  sheet.getRange(headerRow, 1, 1, numCols).setValues([header])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setHorizontalAlignment('center').setFontFamily(FONT).setWrap(true);

  const grid = {};
  sessions.forEach(s => { const k = s.dateKey + '|' + s.slotIndex; (grid[k] = grid[k] || []).push(s); });

  const minKey = sessions[0].dateKey, maxKey = sessions[sessions.length - 1].dateKey;
  const dateLabels = [], richRows = [], bgRows = [], dateBand = [];
  const cursor = keyToDate(minKey), end = keyToDate(maxKey);
  let dayCount = 0;
  while (cursor <= end) {
    const dateKey = formatDateKey(cursor, tz);
    dateLabels.push([Utilities.formatDate(cursor, tz, 'EEEE') + '\n' + Utilities.formatDate(cursor, tz, 'd MMM yyyy')]);
    const richRow = [], bgRow = [];
    for (let slot = 0; slot < nSlots; slot++) {
      const cell = buildSlotCell(grid[dateKey + '|' + slot] || [], slot === LUNCH_SLOT);
      richRow.push(cell.richText); bgRow.push(cell.background);
    }
    richRows.push(richRow); bgRows.push(bgRow);
    dateBand.push([dayCount % 2 === 0 ? C.bandPink : C.bandLavender]);
    cursor.setDate(cursor.getDate() + 1);
    dayCount++;
  }

  const dataStart = headerRow + 1;
  sheet.getRange(dataStart, 1, dayCount, 1).setValues(dateLabels).setBackgrounds(dateBand)
    .setFontWeight('bold').setFontFamily(FONT).setVerticalAlignment('middle');
  sheet.getRange(dataStart, 2, dayCount, nSlots).setRichTextValues(richRows).setBackgrounds(bgRows)
    .setFontFamily(FONT).setFontSize(9).setWrap(true).setVerticalAlignment('middle');
  sheet.getRange(headerRow, 1, dayCount + 1, numCols)
    .setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);

  sheet.setColumnWidth(1, 115);
  for (let slot = 0; slot < nSlots; slot++) sheet.setColumnWidth(2 + slot, slot === LUNCH_SLOT ? 70 : 125);
  sheet.setRowHeights(dataStart, dayCount, 46);
  sheet.setFrozenRows(headerRow);
  sheet.setFrozenColumns(1);
  sheet.setTabColor(TAB_COLORS.myCourses);
}

function buildSlotCell(cellSessions, isLunch) {
  if (!cellSessions.length) {
    return { richText: SpreadsheetApp.newRichTextValue().setText('').build(), background: isLunch ? C.lunchBg : C.emptyBg };
  }
  const sorted = cellSessions.slice().sort((a, b) => {
    const order = s => s.type === 'exam' ? 0 : s.type === 'quiz' ? 1 : s.skipped ? 3 : 2;
    return order(a) - order(b);
  });
  const hasExam = sorted.some(s => s.type === 'exam');
  const hasQuiz = sorted.some(s => s.type === 'quiz');
  const classItems = sorted.filter(s => s.type === 'class');
  const allSkipped = classItems.length > 0 && classItems.every(s => s.skipped);

  const bg = hasExam ? C.examBg : hasQuiz ? C.quizBg : allSkipped ? C.skipBg : C.attendBg;
  const multi = sorted.length > 1;

  const parts = [];
  sorted.forEach(s => {
    if (s.type === 'exam' || s.type === 'quiz') {
      const col = s.type === 'exam' ? C.examText : C.quizText;
      parts.push({ text: `${s.type === 'exam' ? '📋' : '📝'} ${s.examCode}`, skipped: false, color: col, bold: true });
      parts.push({ text: `(${s.room})`, skipped: false, color: col, bold: false });
    } else {
      const marker = multi ? (s.skipped ? '🚫 ' : '✓ ') : '';
      const col = s.skipped ? C.skipText : C.attendText;
      parts.push({ text: `${marker}● ${s.course} #${s.sessionNum}`, skipped: s.skipped, color: col, bold: false, dotAt: marker.length, dot: courseDot(s.course) });
      parts.push({ text: `(${s.room})`, skipped: s.skipped, color: col, bold: false });
    }
  });

  const builder = SpreadsheetApp.newRichTextValue().setText(parts.map(p => p.text).join('\n'));
  let pos = 0;
  parts.forEach(p => {
    let style = SpreadsheetApp.newTextStyle().setForegroundColor(p.color);
    if (p.skipped) style = style.setStrikethrough(true);
    if (p.bold) style = style.setBold(true);
    builder.setTextStyle(pos, pos + p.text.length, style.build());
    if (p.dot) builder.setTextStyle(pos + p.dotAt, pos + p.dotAt + 1, SpreadsheetApp.newTextStyle().setForegroundColor(p.dot).setStrikethrough(false).build());
    pos += p.text.length + 1;
  });
  return { richText: builder.build(), background: bg };
}

// ====================== ⚠️ Conflicts ======================
function writeConflicts(ss, courses, plan, tz) {
  const sheet = ss.getSheetByName(SHEET_CONFLICTS) || ss.insertSheet(SHEET_CONFLICTS);
  resetSheet(sheet);
  const W = 10;
  let row = 1;

  sheet.getRange(row, 1, 1, W).merge().setValue('⚠️  Conflict Resolutions: Smart Skip Plan  ⚠️')
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(14)
    .setHorizontalAlignment('center').setFontFamily(FONT);
  row += 2;

  sheet.getRange(row, 1).setValue('📊  Skip Budget & Attendance').setFontWeight('bold').setFontColor(C.legendText).setFontFamily(FONT); row++;
  const hdr = ['Course', 'Total Classes', 'Skip Budget', 'Skips Planned', 'Remaining', 'Status', 'Projected Final %', 'Held So Far', 'Attended So Far', 'Current %'];
  const STATUS_COL = 6;
  sheet.getRange(row, 1, 1, W).setValues([hdr])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setFontFamily(FONT).setHorizontalAlignment('center').setWrap(true);
  row++;
  const budgetStart = row;
  const rows = [], bgs = [], statusStyle = [];
  courses.forEach((c, i) => {
    const t = plan.totals[c], b = plan.budget[c], u = plan.used[c], rem = b - u, st = plan.stats[c];
    const status = rem < 0 ? '❗ Over Budget' : rem === 0 ? '⚠️ No skips left' : '✅ Safe';
    rows.push([c, t, b, u, rem, status, pct(t - u, t), st.held, st.attended, pct(st.attended, st.held)]);
    const band = i % 2 === 0 ? C.bandPink : C.bandLavender;
    const rowBg = new Array(W).fill(band);
    rowBg[STATUS_COL - 1] = rem < 0 ? C.overBg : rem === 0 ? C.warnBg : C.safeBg;
    bgs.push(rowBg);
    statusStyle.push([rem < 0 ? C.overText : rem === 0 ? C.warnText : C.safeText]);
  });
  if (rows.length) {
    // Fixed number formats so old formats can never leak in (e.g. 2 showing as 200%)
    const fmtRow = ['@', '0', '0', '0', '0', '@', '@', '0', '0', '@'];
    sheet.getRange(budgetStart, 1, rows.length, W).setNumberFormats(rows.map(() => fmtRow));
    sheet.getRange(budgetStart, 1, rows.length, W).setValues(rows).setBackgrounds(bgs).setFontFamily(FONT).setHorizontalAlignment('center');
    sheet.getRange(budgetStart, 1, rows.length, 1).setFontWeight('bold').setHorizontalAlignment('left');
    sheet.getRange(budgetStart, STATUS_COL, rows.length, 1).setFontColors(statusStyle).setFontWeight('bold');
    row += rows.length;
  }
  sheet.getRange(budgetStart - 1, 1, rows.length + 1, W).setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
  row++;

  sheet.getRange(row, 1).setValue('📋  Conflict-by-Conflict Decisions').setFontWeight('bold').setFontColor(C.legendText).setFontFamily(FONT); row++;
  sheet.getRange(row, 1, 1, 6).setValues([['Date', 'Time Slot', 'Conflicting Classes', 'Attend', 'Skip', 'Why This Decision']])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setFontFamily(FONT).setHorizontalAlignment('center');
  row++;
  const decStart = row;
  if (plan.decisions.length) {
    const dv = plan.decisions.map(d => [formatDateDisplay(d.date, tz), d.slot, d.courses, d.attend, d.skip, d.reason]);
    const dbg = plan.decisions.map((d, i) => new Array(6).fill(i % 2 === 0 ? C.bandPink : C.bandLavender));
    sheet.getRange(decStart, 1, dv.length, 1).setNumberFormat('@'); // plain text: same in any locale
    sheet.getRange(decStart, 1, dv.length, 6).setValues(dv).setBackgrounds(dbg).setFontFamily(FONT).setWrap(true).setVerticalAlignment('middle');
    sheet.getRange(decStart, 1, dv.length, 1).setWrap(false).setHorizontalAlignment('left');
    sheet.getRange(decStart, 4, dv.length, 1).setFontColor(C.attendText).setFontWeight('bold');
    sheet.getRange(decStart, 5, dv.length, 1).setFontColor(C.skipText).setFontWeight('bold');
    sheet.getRange(decStart - 1, 1, dv.length + 1, 6).setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
  } else {
    sheet.getRange(decStart, 1, 1, 6).merge().setValue('No clashes this term 🎉').setBackground(C.attendBg).setFontColor(C.attendText).setHorizontalAlignment('center').setFontFamily(FONT);
  }

  sheet.setColumnWidth(1, 130); sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 220); sheet.setColumnWidth(4, 200); sheet.setColumnWidth(5, 160); sheet.setColumnWidth(6, 340);
  for (let c = 7; c <= W; c++) sheet.setColumnWidth(c, 95);
  sheet.setFrozenRows(1);
  sheet.setTabColor(TAB_COLORS.conflicts);
}

// ====================== 📊 Weekly Summary ======================
// One row per week, one column per course: how many classes to attend. Current week highlighted.
// A stacked column chart below shows the same thing visually.
// Deeper shades of the same colours, used for the small course dots in Today's Classes and My Courses
const COURSE_DOTS = ['#E0709A', '#9B7BCB', '#4FA97F', '#E08A45', '#4E8FD0', '#C99A1C', '#C45C92', '#6FA34A', '#A86BBE', '#E8735C'];
function courseDot(course) { const i = MY_COURSES.indexOf(course); return i === -1 ? '#B9A4D1' : COURSE_DOTS[i % COURSE_DOTS.length]; }

const COURSE_COLORS = ['#F4A6C1', '#C3A6E0', '#A8DCC3', '#F7C59F', '#9FC9F0', '#F3D27A', '#E8A0BF', '#B5D99C', '#D8B4E2', '#FFB4A2'];

function writeWeeklySummary(ss, sessions, courses, plan, tz) {
  const sheet = ss.getSheetByName(SHEET_WEEKLY) || ss.insertSheet(SHEET_WEEKLY);
  resetSheet(sheet);
  if (!sessions.length || !courses.length) return;

  const todayKey = formatDateKey(new Date(), tz);
  const first = keyToDate(sessions[0].dateKey);
  first.setDate(first.getDate() - ((first.getDay() + 6) % 7)); // back to Monday
  const last = keyToDate(sessions[sessions.length - 1].dateKey);
  const weeks = [];
  for (const d = new Date(first); d <= last; d.setDate(d.getDate() + 7)) {
    const end = new Date(d); end.setDate(end.getDate() + 6);
    weeks.push({ start: formatDateKey(d, tz), end: formatDateKey(end, tz),
      label: Utilities.formatDate(d, tz, 'd MMM') + ' - ' + Utilities.formatDate(end, tz, 'd MMM') });
  }

  const counts = weeks.map(() => courses.map(() => 0));
  sessions.forEach(s => {
    if (s.type !== 'class' || s.skipped) return;
    const ci = courses.indexOf(s.course); if (ci === -1) return;
    const wi = weeks.findIndex(w => s.dateKey >= w.start && s.dateKey <= w.end);
    if (wi !== -1) counts[wi][ci]++;
  });

  const W = courses.length + 2;
  sheet.getRange(1, 1, 1, W).merge().setValue('📊  Weekly Summary  📊')
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center');
  sheet.getRange(2, 1, 1, W).merge()
    .setValue('Number of classes to attend each week, after skips. 📍 = this week. Skip budgets are in ' + SHEET_CONFLICTS + '.')
    .setFontColor(C.legendText).setFontStyle('italic').setFontSize(9).setHorizontalAlignment('center');

  const headerRow = 3, dataStart = 4;
  sheet.getRange(headerRow, 1, 1, W).setValues([['Week'].concat(courses).concat(['Total'])])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);

  let currentIdx = -1;
  const rows = weeks.map((w, i) => {
    const isNow = todayKey >= w.start && todayKey <= w.end;
    if (isNow) currentIdx = i;
    return [(isNow ? '📍 ' : '') + w.label].concat(counts[i]).concat([counts[i].reduce((a, b) => a + b, 0)]);
  });
  const bgs = rows.map((r, i) => new Array(W).fill(i === currentIdx ? C.attendBg : i % 2 === 0 ? C.bandPink : C.bandLavender));
  sheet.getRange(dataStart, 1, rows.length, W).setValues(rows).setBackgrounds(bgs)
    .setHorizontalAlignment('center').setNumberFormat('0;-0;""');
  sheet.getRange(dataStart, 1, rows.length, 1).setHorizontalAlignment('left').setFontWeight('bold').setFontColor(C.totalText);
  sheet.getRange(dataStart, W, rows.length, 1).setFontWeight('bold').setFontColor(C.totalText);
  if (currentIdx !== -1) sheet.getRange(dataStart + currentIdx, 1, 1, W).setFontWeight('bold').setFontColor(C.attendText);

  const totalRow = dataStart + rows.length;
  const colTotals = courses.map((c, ci) => counts.reduce((a, r) => a + r[ci], 0));
  sheet.getRange(totalRow, 1, 1, W).setValues([['Whole term'].concat(colTotals).concat([colTotals.reduce((a, b) => a + b, 0)])])
    .setBackground(C.totalBg).setFontColor(C.totalText).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(totalRow, 1).setHorizontalAlignment('left');
  sheet.getRange(headerRow, 1, totalRow - headerRow + 1, W)
    .setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(1, 1, totalRow, W).setFontFamily(FONT).setVerticalAlignment('middle');
  sheet.setColumnWidth(1, 140);
  for (let c = 2; c < W; c++) sheet.setColumnWidth(c, 78);
  sheet.setColumnWidth(W, 70);
  sheet.setRowHeight(headerRow, 32);
  sheet.setFrozenRows(headerRow);

  // ---------- Charts ----------
  const colors = courses.map((c, i) => COURSE_COLORS[i % COURSE_COLORS.length]);
  const plum = '#5B3D6B', mauve = '#9C7FA8', blush = '#FFF7FB';
  const txt = (size, bold) => ({ color: mauve, fontName: FONT, fontSize: size, bold: !!bold });

  // Small helper table for the donut (whole-term split), styled to match
  const helpCol = W + 2;
  sheet.getRange(headerRow, helpCol, 1, 2).setValues([['Course', 'Classes']])
    .setBackground(C.headerBg).setFontColor(C.headerText).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(dataStart, helpCol, courses.length, 2).setValues(courses.map((c, i) => [c, colTotals[i]]))
    .setBackgrounds(courses.map((c, i) => [colors[i], i % 2 === 0 ? C.bandPink : C.bandLavender]))
    .setFontColor(plum).setHorizontalAlignment('center');
  sheet.getRange(headerRow, helpCol, courses.length + 1, 2)
    .setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(headerRow, helpCol, courses.length + 1, 2).setFontFamily(FONT);
  sheet.setColumnWidth(W + 1, 24); sheet.setColumnWidth(helpCol, 90); sheet.setColumnWidth(helpCol + 1, 70);

  SpreadsheetApp.flush(); // make sure the table is saved before the charts read it

  // 1) Stacked bars per course + smooth total line with labels
  const totalSeries = courses.length; // index of the Total series
  const series = {};
  courses.forEach((c, i) => series[i] = { type: 'bars', color: colors[i] });
  series[totalSeries] = {
    type: 'line', color: plum, lineWidth: 2, pointSize: 7, curveType: 'function', dataLabel: 'value'
  };
  const tableWidth = 140 + 78 * courses.length + 70;
  const weekly = sheet.newChart()
    .setChartType(Charts.ChartType.COMBO)
    .addRange(sheet.getRange(headerRow, 1, rows.length + 1, courses.length + 2))
    .setNumHeaders(1)
    .setOption('seriesType', 'bars')
    .setOption('isStacked', true)
    .setOption('series', series)
    .setOption('title', '🌸  Classes to attend each week')
    .setOption('titleTextStyle', { color: plum, fontName: FONT, fontSize: 15, bold: true })
    .setOption('fontName', FONT)
    .setOption('backgroundColor', blush)
    .setOption('legend', { position: 'top', textStyle: txt(11) })
    .setOption('hAxis', { textStyle: txt(10), slantedText: true, slantedTextAngle: 30 })
    .setOption('vAxis', { format: '0', minValue: 0, textStyle: txt(10), gridlines: { color: '#F3E4EE' } })
    .setOption('bar', { groupWidth: '55%' })
    .setOption('width', tableWidth)
    .setOption('height', 420)
    .setPosition(totalRow + 2, 1, 0, 0)
    .build();
  sheet.insertChart(weekly);

  // 2) Donut: whole-term split by course
  const donut = sheet.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(sheet.getRange(headerRow, helpCol, courses.length + 1, 2))
    .setNumHeaders(1)
    .setOption('pieHole', 0.55)
    .setOption('colors', colors)
    .setOption('title', '💖  Whole term split')
    .setOption('titleTextStyle', { color: plum, fontName: FONT, fontSize: 15, bold: true })
    .setOption('fontName', FONT)
    .setOption('backgroundColor', blush)
    .setOption('pieSliceText', 'value')
    .setOption('pieSliceTextStyle', { color: plum, fontName: FONT, fontSize: 12, bold: true })
    .setOption('pieSliceBorderColor', '#FFFFFF')
    .setOption('legend', { position: 'right', textStyle: txt(11) })
    .setOption('width', 420)
    .setOption('height', 420)
    .setPosition(totalRow + 2, helpCol, 0, 0)
    .build();
  sheet.insertChart(donut);

  sheet.setTabColor(TAB_COLORS.weekly);
}

// ====================== 🌸 Personal Days Off ======================
function styleDaysOffTab(ss) {
  const sheet = ss.getSheetByName(SHEET_DAYS_OFF);
  if (!sheet) return;
  sheet.getRange(1, 1, 1, 2).setValues([['Date (DD/MM)', 'Day']])
    .setBackground(C.daysOffHeaderBg).setFontColor(C.daysOffText).setFontWeight('bold').setFontFamily(FONT);
  sheet.setHiddenGridlines(true);
  const rows = Math.max(sheet.getLastRow(), 1) + 20;
  const bands = [];
  for (let r = 2; r <= rows; r++) { const b = r % 2 === 0 ? C.bandLavender : C.bandPink; bands.push([b, b]); }
  sheet.getRange(2, 1, rows - 1, 2).setBackgrounds(bands).setFontFamily(FONT);
  sheet.getRange(2, 1, rows - 1, 1).setHorizontalAlignment('center');
  sheet.getRange(1, 1, rows, 2).setBorder(true, true, true, true, true, true, C.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setColumnWidth(1, 120); sheet.setColumnWidth(2, 150);
  sheet.setFrozenRows(1);
  sheet.setTabColor(TAB_COLORS.daysOff);
}

// ====================== 🩺 Issues Log ======================
// Rebuilt on every refresh: shows only the latest refresh's issues, plus the last 10 refreshes.
// Always kept as the last tab.
const HISTORY_SIZE = 10;

function addHistory(status, summary) {
  const props = PropertiesService.getDocumentProperties();
  let hist = [];
  try { hist = JSON.parse(props.getProperty('refreshHistory') || '[]'); } catch (e) { hist = []; }
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM, h:mm a');
  hist.unshift([now, status, summary]);
  hist = hist.slice(0, HISTORY_SIZE);
  props.setProperty('refreshHistory', JSON.stringify(hist));
  return hist;
}

function logIssues(ss, issues) {
  const LABEL = { OK: '✅ OK', INFO: 'ℹ️ Info', WARNING: '⚠️ Warning', ERROR: '❌ Error' };
  const BG = { OK: C.issuesOk, INFO: C.issuesInfo, WARNING: C.issuesWarn, ERROR: C.issuesErr };

  const errors = issues.filter(i => i.type === 'ERROR');
  const warns = issues.filter(i => i.type === 'WARNING');
  const okLine = issues.filter(i => i.type === 'OK').map(i => i.detail).join(' ');
  const status = errors.length ? '❌ Failed' : warns.length ? `⚠️ ${warns.length} warning${warns.length > 1 ? 's' : ''}` : '✅ OK';
  const hist = addHistory(status, errors.length ? errors[0].detail : (okLine || 'Refreshed.'));

  const sheet = ss.getSheetByName(SHEET_ISSUES) || ss.insertSheet(SHEET_ISSUES);
  resetSheet(sheet);
  let row = 1;
  sheet.getRange(row, 1, 1, 3).merge().setValue(`🩺  Last refresh: ${hist[0][0]}  ·  ${status}`)
    .setBackground(C.titleBg).setFontColor(C.titleText).setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center');
  row += 2;

  const current = issues.filter(i => i.type === 'WARNING' || i.type === 'ERROR'); // harmless INFO lines are not shown
  sheet.getRange(row, 1).setValue('Issues found').setFontWeight('bold').setFontColor(C.legendText); row++;
  if (current.length) {
    sheet.getRange(row, 1, 1, 3).setValues([['Type', 'Detail', '']]).setBackground(C.issuesHeaderBg).setFontColor('#4A3B63').setFontWeight('bold');
    sheet.getRange(row, 2, 1, 2).merge();
    row++;
    current.forEach(i => {
      sheet.getRange(row, 1, 1, 2).setValues([[LABEL[i.type] || i.type, i.detail]]).setBackground(BG[i.type] || C.issuesInfo);
      sheet.getRange(row, 2, 1, 2).merge().setBackground(BG[i.type] || C.issuesInfo).setWrap(true);
      row++;
    });
  } else {
    sheet.getRange(row, 1, 1, 3).merge().setValue('✅ Nothing to fix. ' + okLine).setBackground(C.issuesOk).setFontColor(C.safeText);
    row++;
  }
  row++;

  sheet.getRange(row, 1).setValue('Recent refreshes').setFontWeight('bold').setFontColor(C.legendText); row++;
  sheet.getRange(row, 1, 1, 3).setValues([['When', 'Result', 'Summary']]).setBackground(C.issuesHeaderBg).setFontColor('#4A3B63').setFontWeight('bold');
  row++;
  sheet.getRange(row, 1, hist.length, 3).setValues(hist).setFontColor(C.legendText).setFontSize(9).setWrap(true);
  hist.forEach((h, i) => sheet.getRange(row + i, 1, 1, 3).setBackground(i % 2 === 0 ? C.bandPink : C.bandLavender));

  sheet.getRange(1, 1, row + hist.length, 3).setFontFamily(FONT).setVerticalAlignment('middle');
  sheet.setColumnWidth(1, 120); sheet.setColumnWidth(2, 130); sheet.setColumnWidth(3, 460);
  sheet.setTabColor(TAB_COLORS.issues);

  // Keep it as the last tab, then go back to Today's Classes
  ss.setActiveSheet(sheet); ss.moveActiveSheet(ss.getNumSheets());
  const today = ss.getSheetByName(SHEET_TODAY);
  if (today) ss.setActiveSheet(today);
}

// ====================== 🧪 DEMO DATA ======================
// Builds a fake master timetable tab (made-up courses) so the demo works on its own.
// Run setupDemo once from the Apps Script editor.
const DEMO_CELLS = [[0,2,"Registration"],[0,7,"NEGO A 1"],[5,11,"SCM 1"],[10,9,"LUX B 1"],[11,4,"FIN A 1"],[11,6,"NEGO A 2"],[11,9,"LEAD 1"],[13,6,"BCT 1"],[14,4,"MKT B 1"],[14,9,"DM A 2"],[15,6,"DM A 1"],[16,2,"NEGO A 3"],[16,4,"STRAT A 1"],[18,3,"LUX B 2"],[18,4,"BCT 2"],[19,2,"DATA 1"],[20,2,"DM A 3"],[26,6,"NEGO A 4"],[26,11,"SCM 2"],[28,10,"BCT 4"],[29,4,"BCT 3"],[31,10,"MKT B 2"],[34,2,"IPR 1"],[34,8,"IPR 2"],[36,4,"BCT 5"],[36,9,"LUX B 3"],[39,10,"ECO B 1"],[40,11,"NEGO A 5"],[41,11,"IPR 3"],[44,3,"FIN A 2"],[45,3,"LUX B 4"],[46,11,"STRAT A 2"],[47,2,"NEGO A 6"],[47,11,"DATA 2"],[49,7,"NEGO A 7"],[49,11,"DM A 4"],[51,8,"HRM 1"],[52,4,"DM A 5"],[53,10,"BCT 6"],[54,9,"DM A 6"],[56,6,"NEGO A 8"],[56,11,"DM A 7"],[57,9,"SCM 3"],[58,3,"MKT B 3"],[59,3,"OPS 1"],[60,4,"HRM 2"],[63,4,"BCT 7"],[65,2,"FIN A 3"],[67,9,"SCM 4"],[68,11,"OPS 2"],[69,2,"LUX B 5"],[72,11,"DM A 8"],[74,6,"LEAD 2"],[75,2,"NEGO A 9"],[76,11,"STRAT A 3"],[77,3,"IPR 4"],[77,6,"DM A 9"],[79,3,"BCT 8"],[80,7,"SCM 5"],[80,9,"HRM 3"],[82,6,"ECO B 2"],[83,3,"DM A 10"],[83,9,"FIN A 4"],[83,10,"LUX B 6"],[84,6,"SCM 6"],[85,7,"NEGO A 10"],[86,4,"BCT 9"],[89,3,"DM A 11"],[91,2,"BCT 10"],[91,11,"OPS 3"],[94,7,"LUX B 7"],[95,8,"MKT B 4"],[95,10,"NEGO A 11"],[96,10,"BCT 11"],[97,10,"SCM 7"],[98,6,"NEGO A 12"],[100,6,"SCM 8"],[103,7,"IPR 5"],[106,4,"BCT 12"],[107,3,"DATA 3"],[110,11,"NEGO A 13"],[112,4,"LUX B 8"],[113,8,"LUX B 9"],[115,3,"FIN A 5"],[115,10,"NEGO A 14"],[118,9,"NEGO A 15"],[119,4,"BCT 13"],[119,10,"BCT 14"],[120,9,"IPR 6"],[122,2,"BCT 15"],[124,8,"LEAD 3"],[124,9,"OPS 4"],[124,10,"MKT B 5"],[125,8,"LUX B 10"],[126,2,"BCT 16"],[127,9,"NEGO A 16"],[128,7,"NEGO A 17"],[130,9,"NEGO A 18"],[133,7,"IPR 7"],[133,8,"BCT 17"],[134,7,"SCM 9"],[136,7,"STRAT A 4"],[137,11,"DM A 12"],[139,2,"SCM 10"],[139,6,"DATA 4"],[143,2,"LUX B 11"],[145,2,"IPR 8"],[146,4,"LUX B 12"],[147,10,"BCT 18"],[149,7,"DM A 13"],[150,7,"DM A 14"],[155,7,"SCM 11"],[156,4,"HRM 4"],[156,9,"IPR 10"],[157,4,"IPR 9"],[159,11,"SCM 12"],[162,10,"LUX B 13"],[163,6,"ECO B 3"],[163,7,"MKT B 6"],[164,3,"BCT 19"],[164,9,"OPS 5"],[165,3,"Q1-FIN"],[165,4,"IPR 11"],[168,6,"DM A 15"],[170,3,"IPR 12"],[170,8,"SCM 13"],[173,11,"LUX B 14"],[174,7,"STRAT A 5"],[175,3,"ECO B 4"],[175,9,"DM A 16"],[176,8,"LUX B 15"],[178,7,"IPR 13"],[178,9,"DATA 5"],[181,7,"LUX B 16"],[181,11,"NEGO A 19"],[183,2,"FIN A 6"],[183,9,"LUX B 17"],[184,3,"MKT B 7"],[185,2,"NEGO A 20"],[186,9,"LUX B 18"],[187,9,"DATA 6"],[187,10,"LEAD 4"],[188,6,"IPR 14"],[188,10,"NEGO A 21"],[190,6,"Q1-DATA"],[191,6,"OPS 6"],[191,9,"LUX B 19"],[192,4,"DM A 17"],[192,6,"FIN A 7"],[196,2,"IPR 15"],[196,6,"DM A 18"],[196,10,"SCM 14"],[200,9,"NEGO A 22"],[201,7,"DM A 19"],[203,7,"DM A 20"],[205,7,"LUX B 20"],[208,4,"ECO B 5"],[208,6,"NEGO A 23"],[209,4,"HRM 5"],[210,11,"LUX B 21"],[213,8,"LUX B 22"],[213,11,"SCM 15"],[215,7,"MKT B 8"],[219,2,"DM A 21"],[220,7,"NEGO A 24"],[220,9,"BCT 20"],[223,6,"DM A 22"],[224,8,"OPS 7"],[226,9,"IPR 16"],[229,9,"DM A 24"],[230,2,"DM A 23"],[230,9,"MKT B 9"],[232,6,"BCT 21"],[232,11,"IPR 17"],[233,3,"DATA 7"],[237,6,"IPR 18"],[238,4,"FIN A 8"],[238,6,"IPR 19"],[240,7,"SCM 16"],[241,10,"IPR 20"],[242,11,"STRAT A 6"],[244,9,"SCM 17"],[247,4,"NEGO A 25"],[249,2,"LUX B 23"],[250,10,"MKT B 10"],[253,2,"LUX B 24"],[256,8,"NEGO A 26"],[256,11,"FIN A 10"],[257,9,"FIN A 9"],[257,10,"DATA 8"],[258,4,"IPR 21"],[258,9,"LEAD 5"],[260,4,"OPS 8"],[261,4,"DATA 9"],[263,11,"NEGO A 27"],[265,10,"NEGO A 28"],[266,9,"BCT 22"],[270,3,"NEGO A 29"],[272,9,"SCM 18"],[275,6,"BCT 23"],[276,9,"NEGO A 30"],[277,10,"BCT 24"],[281,6,"STRAT A 7"],[281,9,"DM A 25"],[281,10,"BCT 25"],[283,3,"MKT B 11"],[283,8,"NEGO A 31"],[284,10,"NEGO A 33"],[287,2,"NEGO A 32"],[288,6,"SCM 19"],[290,8,"BCT 26"],[294,2,"DM A 26"],[294,8,"BCT 27"],[295,11,"HRM 6"],[296,3,"IPR 22"],[298,6,"ECO B 6"],[303,10,"LUX B 25"],[304,3,"LEAD 6"],[305,7,"MKT B 12"],[305,10,"NEGO A 34"],[306,6,"FIN A 11"],[307,9,"IPR 23"],[309,7,"SCM 20"],[310,6,"BCT 28"],[310,10,"SCM 21"],[313,11,"LUX B 26"],[318,10,"DATA 10"],[319,6,"NEGO A 35"],[320,9,"NEGO A 36"],[322,11,"IPR 24"],[323,2,"SCM 22"],[325,3,"NEGO A 37"],[325,6,"STRAT A 8"],[327,9,"DM A 27"],[328,2,"OPS 9"],[329,4,"IPR 25"],[331,9,"SCM 23"],[332,3,"FIN A 12"],[332,6,"BCT 29"],[333,7,"BCT 30"],[334,7,"SCM 24"],[336,6,"BCT 31"],[337,6,"IPR 26"],[337,7,"LUX B 27"],[337,11,"DATA 11"],[341,11,"DM A 28"],[342,6,"NEGO A 38"],[342,9,"IPR 27"],[344,10,"NEGO A 39"],[348,8,"STRAT A 9"],[349,10,"LUX B 28"],[351,9,"MKT B 13"],[352,3,"IPR 29"],[354,2,"IPR 28"],[356,6,"BCT 32"],[356,7,"NEGO A 40"],[357,11,"LUX B 29"],[361,2,"BCT 33"],[361,8,"NEGO A 41"],[361,9,"OPS 10"],[362,8,"IPR 30"],[364,6,"BCT 34"],[368,7,"IPR 31"],[369,8,"SCM 25"],[372,3,"HRM 7"],[374,4,"ECO B 7"],[374,10,"LUX B 30"],[375,10,"FIN A 13"],[376,9,"LUX B 31"],[380,11,"DM A 30"],[381,4,"Q2-DATA"],[381,11,"DM A 31"],[382,4,"DM A 29"],[384,6,"LEAD 7"],[384,10,"MKT B 14"],[386,9,"DM A 32"],[387,6,"FIN A 14"],[387,7,"NEGO A 42"],[388,7,"LEAD 8"],[389,8,"LUX B 32"],[390,2,"DM A 33"],[390,8,"OPS 11"],[390,9,"MKT B 15"],[391,9,"STRAT A 10"],[395,4,"ECO B 8"],[395,9,"IPR 32"],[397,9,"LUX B 33"],[400,7,"HRM 8"],[403,3,"SCM 26"],[404,2,"SCM 27"],[404,10,"IPR 33"],[407,7,"STRAT A 11"],[407,10,"FIN A 15"],[408,9,"SCM 28"],[413,4,"BCT 35"],[413,7,"SCM 29"],[414,8,"SCM 30"],[415,8,"STRAT A 12"],[416,3,"LUX B 34"],[421,6,"FIN A 16"],[422,6,"IPR 34"],[423,2,"BCT 36"],[423,3,"OPS 12"],[424,9,"DM A 34"],[429,4,"SCM 31"],[429,9,"LUX B 35"],[431,4,"IPR 35"],[432,6,"DATA 12"],[433,9,"LUX B 36"],[436,6,"SCM 32"],[437,3,"IPR 36"],[438,9,"MKT B 16"],[442,2,"NEGO A 43"],[443,7,"BCT 37"],[443,9,"SCM 33"],[445,10,"NEGO A 44"],[447,6,"LUX B 37"],[447,8,"SCM 34"],[449,7,"DATA 13"],[451,10,"IPR 37"],[452,9,"NEGO A 45"],[453,10,"LUX B 38"],[455,3,"ECO B 9"],[459,8,"BCT 38"],[460,6,"FIN A 17"],[460,10,"NEGO A 46"],[463,8,"MKT B 17"],[464,2,"HRM 9"],[464,4,"DM A 35"],[464,8,"NEGO A 47"],[467,11,"DM A 36"],[468,2,"SCM 35"],[470,8,"STRAT A 13"],[472,6,"BCT 39"],[473,3,"IPR 38"],[474,10,"IPR 39"],[477,7,"BCT 40"],[478,7,"IPR 40"],[479,7,"IPR 41"],[479,10,"OPS 13"],[480,8,"IPR 43"],[481,3,"STRAT A 14"],[481,7,"BCT 41"],[483,4,"IPR 42"],[484,11,"DM A 37"],[486,4,"NEGO A 48"],[486,7,"LUX B 39"],[488,10,"BCT 42"],[490,4,"LEAD 9"],[491,11,"DM A 38"],[492,4,"MKT B 18"],[494,4,"BCT 43"],[495,7,"BCT 44"],[497,3,"OPS 14"],[497,10,"IPR 44"],[500,8,"DM A 40"],[501,6,"MKT B 19"],[502,2,"SCM 36"],[502,7,"DM A 39"],[505,6,"BCT 45"],[506,8,"DATA 14"],[508,8,"IPR 45"],[509,10,"SCM 38"],[511,9,"SCM 37"],[512,2,"NEGO A 49"],[512,7,"SCM 39"],[515,2,"BCT 46"],[517,7,"IPR 46"],[517,11,"LUX B 40"],[518,8,"OPS 15"],[520,10,"IPR 47"],[521,2,"DM A 41"],[521,11,"HRM 10"],[522,10,"FIN A 18"],[524,10,"NEGO A 50"],[525,4,"ET-OPS"],[526,4,"MKT B 20"],[528,7,"NEGO A 51"],[529,7,"ET-STRAT"],[530,4,"LUX B 41"],[530,11,"SCM 40"],[532,2,"LUX B 42"],[532,4,"DATA 15"],[533,4,"NEGO A 52"],[533,8,"STRAT A 15"],[535,10,"IPR 48"],[536,9,"FIN A 19"],[537,6,"NEGO A 53"],[538,4,"ET-MKT"],[538,9,"LEAD 10"],[540,3,"FIN A 20"],[541,2,"IPR 49"],[545,4,"ECO B 10"],[547,4,"BCT 47"],[547,6,"SCM 41"],[548,7,"DM A 42"]];

function setupDemo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetLocale('en_GB');
  ss.setSpreadsheetTimeZone('Asia/Kolkata');
  let sh = ss.getSheetByName(MASTER_TAB);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(MASTER_TAB, ss.getNumSheets());
  const ROOMS = ['F-201', 'F-203', 'F-103', 'SRC-201'];
  const days = [];
  for (let d = new Date(2026, 11, 21); d <= new Date(2027, 4, 29); d.setDate(d.getDate() + 1)) {
    if (d.getDay() !== 0) days.push(new Date(d));
  }
  const n = days.length * ROOMS.length;
  const grid = [];
  days.forEach(d => ROOMS.forEach(r => grid.push([new Date(d), r, '', '', '', '', '', '', '', '', '', ''])));
  DEMO_CELLS.forEach(c => grid[c[0]][c[1]] = c[2]);
  grid[0][2] = 'Registration';

  sh.getRange(1, 1, 1, 12).merge().setValue('Term-VI Time Table (Demo Batch) for AY 2026-27')
    .setFontWeight('bold').setFontStyle('italic').setFontSize(14).setHorizontalAlignment('center');
  const slots = ['Slot 1', 'Slot 2', 'Slot3', 'Break', 'Slot4', 'Slot 5', 'Slot 6', 'Slot7', 'Slot 8', 'Slot 9'];
  const times = ['09:00 am - 10:15 am', '10:30 am - 11:45 am', '12 noon - 1:15 pm', 'Lunch', '2:30 pm - 3:45 pm',
    '4:00 pm - 5:15 pm', '5:30 pm - 6:45 pm', '7:00 pm - 8:15 pm', '8:45 pm - 10:00 pm', '10:15 pm - 11:30 pm'];
  sh.getRange(2, 1, 2, 12).setValues([['', ''].concat(slots), ['Day, Date', 'Classroom No.'].concat(times)])
    .setBackground('#C6E0B4').setHorizontalAlignment('center').setWrap(true);
  sh.getRange(4, 1, 1, 12).merge().setValue('* Demo data with made-up courses. Exams are scheduled tentatively.')
    .setFontColor('#FF0000').setFontWeight('bold').setBackground('#F4CCCC').setHorizontalAlignment('center');
  sh.getRange(5, 1, n, 12).setValues(grid).setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(5, 1, n, 1).setNumberFormat('dddd, mmmm d, yyyy');
  const blues = grid.map(r => r.map((v, i) => i > 1 && /^(Q1|Q2|ET)-/.test(String(v)) ? '#00B0F0' : null));
  sh.getRange(5, 1, n, 12).setBackgrounds(blues);
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 90);
  sh.setColumnWidths(3, 10, 110);
  sh.setFrozenRows(4);

  // Two sample days off
  const off = ss.getSheetByName(SHEET_DAYS_OFF) || ss.insertSheet(SHEET_DAYS_OFF);
  off.getRange(1, 1, 3, 2).setNumberFormat('@').setValues([['Date (DD/MM)', 'Day'], ['29/01/2027', ''], ['12/03/2027', '']]);

  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
  refreshTimetable();
  setupTriggers();
}
