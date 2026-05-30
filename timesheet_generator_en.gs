/**
 * Timesheet auto-generator for Google Sheets
 *
 * When you change the "Year/Month" cell (e.g. "May 2026" or 2026/05),
 * this script regenerates the table below automatically:
 *   - Renames the sheet (tab) to YYYYMM (e.g. 202606)
 *   - Fills in the date and day of week
 *   - Marks weekends and Japanese public holidays as a day off ("O") with no times
 *   - Fills working days with default Start 9:00 / End 18:00 / Break 1:00
 *   - Sets formulas for Daily (H) and Total (I) working hours
 *
 * [Installable trigger required] Because it reads the holiday calendar,
 * you must add an installable trigger:
 *   Apps Script editor -> Triggers (clock icon) -> Add Trigger
 *     - Choose which function to run        : onEditYearMonth
 *     - Choose which deployment should run  : Head
 *     - Select event source                 : From spreadsheet
 *     - Select event type                   : On edit
 *   -> Save -> Authorize (Calendar / Spreadsheet)
 */

// ===== Settings (adjust to match your sheet) =====
const YEAR_MONTH_CELL = 'E5';   // Cell that holds the year/month (e.g. "May 2026")
const FIRST_ROW = 9;            // Row of "day 1"
const MAX_DAYS = 31;            // Rows for days 1-31 (rows 9-39)

const COL = {        // Column numbers (A=1, B=2, ...)
  day: 2,      // B  Date
  dow: 3,      // C  Day of week
  holiday: 4,  // D  Holiday / Day off ("O")
  start: 5,    // E  Start time
  end: 6,      // F  End time
  brk: 7,      // G  Break
  work: 8,     // H  Working hours (daily)
  cum: 9,      // I  Working hours (total)
  comment: 10  // J  Notes
};

// Work rules (hour, minute)
const START_H = 9,  START_M = 0;    // Start 9:00
const END_H = 18,   END_M = 0;      // End 18:00 (same for all weekdays)
const BREAK_H = 1,  BREAK_M = 0;    // Break 1:00

// Japanese holidays calendar (ID differs by language setting, so try both)
const HOLIDAY_CAL_IDS = [
  'en.japanese#holiday@group.v.calendar.google.com',
  'ja.japanese#holiday@group.v.calendar.google.com'
];

// Comment column behavior
const CLEAR_COMMENTS = true;        // Clear the Notes column before regenerating
const WRITE_HOLIDAY_NAMES = true;   // Write the holiday name into the Notes column

// Sheet (tab) renaming
const RENAME_SHEET = true;          // Rename the tab to match the year/month
// =================================================


/**
 * Regenerate when the "Year/Month" cell is edited.
 * Register as an installable "On edit" trigger. Do NOT rename this to onEdit.
 */
function onEditYearMonth(e) {
  if (!e || !e.range) return;
  if (e.range.getA1Notation() !== YEAR_MONTH_CELL) return;

  const sheet = e.range.getSheet();
  const ym = parseYearMonth(e.range.getValue());
  if (!ym) return;  // Not a recognizable year/month -> do nothing

  buildMonth(sheet, ym.year, ym.month);
}


/** Parse the year/month cell into { year, month } */
function parseYearMonth(v) {
  // Date value (e.g. Google stored "May 2026" as 5/1/2026)
  if (v instanceof Date) return { year: v.getFullYear(), month: v.getMonth() + 1 };

  const s = String(v).trim();

  // Numeric form: 2026/05, 2026-5, 2026.05, etc.
  let m = s.match(/(\d{4})\D+(\d{1,2})/);
  if (m) return { year: +m[1], month: +m[2] };

  // English month name form: "May 2026", "May, 2026"
  const MONTHS = {
    january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
    july: 7, august: 8, september: 9, october: 10, november: 11, december: 12,
    jan: 1, feb: 2, mar: 3, apr: 4, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12
  };
  m = s.match(/([A-Za-z]+)\D*(\d{4})/);
  if (m && MONTHS[m[1].toLowerCase()]) {
    return { year: +m[2], month: MONTHS[m[1].toLowerCase()] };
  }

  return null;
}

/** hour:minute -> fraction of a day (for time-formatted cells) */
function frac(h, m) { return (h * 60 + m) / 1440; }

/** Get the holiday calendar (tries both en / ja IDs) */
function getHolidayCalendar() {
  for (const id of HOLIDAY_CAL_IDS) {
    const cal = CalendarApp.getCalendarById(id);
    if (cal) return cal;
  }
  return null;
}

/** Get this month's holidays as { dayNumber: holidayName } */
function getHolidays(year, month) {
  const map = {};
  try {
    const cal = getHolidayCalendar();
    if (!cal) {
      console.error('Holiday calendar not found (check the calendar ID).');
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Holiday calendar not found. Only weekends will be marked.', 'Notice', 5
      );
      return map;
    }
    const from = new Date(year, month - 1, 1); // 1st of this month
    const to = new Date(year, month, 1);       // 1st of next month (exclusive)
    cal.getEvents(from, to).forEach(function (ev) {
      const d = ev.getAllDayStartDate();        // holidays are all-day events
      if (d.getFullYear() === year && d.getMonth() === month - 1) {
        map[d.getDate()] = ev.getTitle();
      }
    });
  } catch (err) {
    // Keep going even if holidays can't be read; just notify on screen
    console.error('Failed to read holiday calendar: ' + err.message);
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Could not read the holiday calendar. Only weekends will be marked.', 'Notice', 5
    );
  }
  return map;
}

/** Rename the sheet (tab) to YYYYMM (e.g. 202606) */
function renameSheet(sheet, year, month) {
  const newName = year + ('0' + month).slice(-2); // zero-pad the month
  if (sheet.getName() === newName) return;          // already named -> skip

  const ss = sheet.getParent();
  // Renaming fails if a tab with the same name already exists
  if (ss.getSheetByName(newName)) {
    ss.toast('A tab named "' + newName + '" already exists, so the name was not changed.', 'Notice', 5);
    return;
  }
  sheet.setName(newName);
}

/** Main: build the table for the given month */
function buildMonth(sheet, year, month) {
  if (RENAME_SHEET) renameSheet(sheet, year, month);

  const daysInMonth = new Date(year, month, 0).getDate(); // days in this month
  const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const holidays = getHolidays(year, month);

  for (let day = 1; day <= MAX_DAYS; day++) {
    const r = FIRST_ROW + (day - 1); // row for "day" = first row + (day - 1)

    // Day that doesn't exist this month (e.g. the 31st in a 30-day month) -> clear the row
    if (day > daysInMonth) {
      sheet.getRange(r, COL.day, 1, COL.comment - COL.day + 1).clearContent();
      continue;
    }

    const date = new Date(year, month - 1, day);
    const dow = date.getDay();                 // 0=Sun, 6=Sat
    const isWeekend = (dow === 0 || dow === 6);
    const holidayName = holidays[day] || '';
    const isOff = isWeekend || !!holidayName;   // day off?

    sheet.getRange(r, COL.day).setValue(day);
    sheet.getRange(r, COL.dow).setValue(DOW[dow]);

    if (isOff) {
      sheet.getRange(r, COL.holiday).setValue('OFF');      // mark as day off
      sheet.getRange(r, COL.start, 1, 3).clearContent(); // clear E, F, G
    } else {
      sheet.getRange(r, COL.holiday).clearContent();
      sheet.getRange(r, COL.start).setValue(frac(START_H, START_M));
      sheet.getRange(r, COL.end).setValue(frac(END_H, END_M));
      sheet.getRange(r, COL.brk).setValue(frac(BREAK_H, BREAK_M));
    }

    // Daily working hours (H) = End - Start - Break (0 if Start is empty)
    sheet.getRange(r, COL.work).setFormula(
      '=IF(' + cell(COL.start, r) + '="",0,' +
      cell(COL.end, r) + '-' + cell(COL.start, r) + '-' + cell(COL.brk, r) + ')'
    );

    // Total (I)
    sheet.getRange(r, COL.cum).setFormula(
      day === 1
        ? '=' + cell(COL.work, r)
        : '=' + cell(COL.cum, r - 1) + '+' + cell(COL.work, r)
    );

    // Notes
    if (CLEAR_COMMENTS) sheet.getRange(r, COL.comment).clearContent();
    if (WRITE_HOLIDAY_NAMES && holidayName) {
      sheet.getRange(r, COL.comment).setValue(holidayName);
    }
  }
}

/** Column number + row -> A1 notation like "E9" */
function cell(col, row) { return columnToLetter(col) + row; }

/** Column number -> letter (1->A, 5->E, 10->J). Fine for up to 26 columns. */
function columnToLetter(col) {
  return 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[col - 1];
}