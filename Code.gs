/**
 * ==========================================================
 * MUSIC SCHOOL — GOOGLE APPS SCRIPT BACKEND
 * ==========================================================
 * Sheets used in this spreadsheet (auto-created on first use):
 *
 *   1. "Students"   - roster: ID | Student Name | Instrument | Day | Time Slot | Date Added
 *   2. "Attendance" - log: Timestamp | Student ID | Student Name | Instrument | Day | Time Slot | Status | Notes
 *   3. "Timetable"  - occupancy grid: Day | Time Slot | Guitar | Piano | Drums | Vocals | Keyboard
 *      (Each instrument column holds the student's name in that
 *      Day+Time Slot row, used only to block double-booking a slot.)
 *
 * Edit INSTRUMENT_COLUMNS below if you add/rename instruments —
 * keep it in sync with CONFIG.instruments in index.html.
 * ==========================================================
 */

const STUDENTS_SHEET_NAME = 'Students';
const ATTENDANCE_SHEET_NAME = 'Attendance';
const TIMETABLE_SHEET_NAME = 'Timetable';
const INSTRUMENT_COLUMNS = ['Guitar', 'Piano', 'Drums', 'Vocals', 'Keyboard', 'Composition'];


function doGet(e) {
  const action = e.parameter.action;
  try {
    if (action === 'listStudents') {
      return jsonResponse({ success: true, students: listStudents(e.parameter) });
    }
    return jsonResponse({ status: 'Music School API is running' });
  } catch (err) {
    return jsonResponse({ success: false, message: 'Server error: ' + err.message });
  }
}


function doPost(e) {
  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ success: false, message: 'Invalid request payload' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // avoid race conditions on simultaneous submissions

  try {
    switch (payload.action) {
      case 'addStudent':
        return jsonResponse(addStudent(payload));
      case 'deleteStudent':
        return jsonResponse(deleteStudent(payload));
      case 'submitAttendance':
        return jsonResponse(submitAttendance(payload));
      default:
        return jsonResponse({ success: false, message: 'Unknown action: ' + payload.action });
    }
  } catch (err) {
    return jsonResponse({ success: false, message: 'Server error: ' + err.message });
  } finally {
    lock.releaseLock();
  }
}


/**
 * Adds a student to the roster and reserves their Timetable slot.
 * Returns { success: false, message: 'Slot already occupied' } if
 * that Day + Time Slot + Instrument cell is already taken.
 */
function addStudent(data) {
  const required = ['studentName', 'instrument', 'day', 'timeSlot'];
  for (const field of required) {
    if (!data[field]) return { success: false, message: 'Missing required field: ' + field };
  }
  if (INSTRUMENT_COLUMNS.indexOf(data.instrument) === -1) {
    return { success: false, message: 'Unknown instrument: ' + data.instrument };
  }

  const timetableSheet = getOrCreateSheet(TIMETABLE_SHEET_NAME, ['Day', 'Time Slot'].concat(INSTRUMENT_COLUMNS));
  const cell = findSlotCell(timetableSheet, data.day, data.timeSlot, data.instrument);

  if (cell.currentValue && cell.currentValue.toString().trim() !== '') {
    return { success: false, message: 'Slot already occupied' };
  }

  const studentsSheet = getOrCreateSheet(STUDENTS_SHEET_NAME,
    ['ID', 'Student Name', 'Instrument', 'Day', 'Time Slot', 'Date Added']
  );

  const id = Utilities.getUuid();
  studentsSheet.appendRow([id, data.studentName, data.instrument, data.day, data.timeSlot, new Date()]);
  cell.range.setValue(data.studentName);

  return { success: true, message: 'Student added' };
}


/**
 * Removes a student from the roster (by unique ID) and frees up
 * their Timetable cell.
 */
function deleteStudent(data) {
  if (!data.id) return { success: false, message: 'Missing student id' };

  const sheet = getOrCreateSheet(STUDENTS_SHEET_NAME,
    ['ID', 'Student Name', 'Instrument', 'Day', 'Time Slot', 'Date Added']
  );
  const values = sheet.getDataRange().getValues();

  let rowToDelete = -1;
  let studentRecord = null;
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) {
      rowToDelete = i + 1; // 1-indexed sheet row
      studentRecord = values[i];
      break;
    }
  }

  if (rowToDelete === -1) return { success: false, message: 'Student not found' };

  sheet.deleteRow(rowToDelete);

  // Free up the Timetable cell if it still holds this student's name
  const timetableSheet = getOrCreateSheet(TIMETABLE_SHEET_NAME, ['Day', 'Time Slot'].concat(INSTRUMENT_COLUMNS));
  const name = studentRecord[1];
  const instrument = studentRecord[2];
  const day = studentRecord[3];
  const timeSlot = studentRecord[4];

  const cell = findSlotCell(timetableSheet, day, timeSlot, instrument);
  if (cell.currentValue === name) {
    cell.range.setValue('');
  }

  return { success: true, message: 'Student removed' };
}


/**
 * Returns roster entries, optionally filtered by instrument/day/timeSlot
 * query params (all optional, all must match if provided).
 */
function listStudents(params) {
  const sheet = getOrCreateSheet(STUDENTS_SHEET_NAME,
    ['ID', 'Student Name', 'Instrument', 'Day', 'Time Slot', 'Date Added']
  );
  const values = sheet.getDataRange().getValues();
  const students = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;

    const student = {
      id: row[0],
      studentName: row[1],
      instrument: row[2],
      day: row[3],
      timeSlot: row[4]
    };

    if (params) {
      if (params.instrument && student.instrument !== params.instrument) continue;
      if (params.day && student.day !== params.day) continue;
      if (params.timeSlot && student.timeSlot !== params.timeSlot) continue;
    }

    students.push(student);
  }

  return students;
}


/**
 * Appends one Attendance row per student record submitted for a
 * given Instrument + Day + Time Slot session. Each record may
 * include an optional free-text `notes` field (e.g. "came late").
 */
function submitAttendance(data) {
  if (!data.records || !Array.isArray(data.records) || data.records.length === 0) {
    return { success: false, message: 'No attendance records provided' };
  }

  const sheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME,
    ['Timestamp', 'Student ID', 'Student Name', 'Instrument', 'Day', 'Time Slot', 'Status', 'Notes']
  );

  const now = new Date();
  data.records.forEach(function (r) {
    sheet.appendRow([now, r.id || '', r.studentName, data.instrument, data.day, data.timeSlot, r.status, r.notes || '']);
  });

  return { success: true, message: 'Attendance submitted for ' + data.records.length + ' student(s)' };
}


/**
 * Locates (or creates) the row for Day + Time Slot, and returns
 * the Range for the given instrument's column in that row, along
 * with its current value.
 */
function findSlotCell(sheet, day, timeSlot, instrument) {
  const headerRow = 1;
  const lastRow = sheet.getLastRow();
  const headers = sheet.getRange(headerRow, 1, 1, sheet.getLastColumn()).getValues()[0];

  const dayCol = headers.indexOf('Day') + 1;
  const timeCol = headers.indexOf('Time Slot') + 1;
  const instrumentCol = headers.indexOf(instrument) + 1;

  if (dayCol === 0 || timeCol === 0 || instrumentCol === 0) {
    throw new Error('Timetable sheet is missing expected columns (Day / Time Slot / ' + instrument + ')');
  }

  if (lastRow > headerRow) {
    const dayValues = sheet.getRange(headerRow + 1, dayCol, lastRow - headerRow, 1).getValues();
    const timeValues = sheet.getRange(headerRow + 1, timeCol, lastRow - headerRow, 1).getValues();

    for (let i = 0; i < dayValues.length; i++) {
      if (dayValues[i][0] === day && timeValues[i][0] === timeSlot) {
        const rowIndex = headerRow + 1 + i;
        const range = sheet.getRange(rowIndex, instrumentCol, 1, 1);
        return { range: range, currentValue: range.getValue() };
      }
    }
  }

  // No existing row for this Day + Time Slot — create one
  const newRow = lastRow + 1;
  sheet.getRange(newRow, dayCol, 1, 1).setValue(day);
  sheet.getRange(newRow, timeCol, 1, 1).setValue(timeSlot);
  const range = sheet.getRange(newRow, instrumentCol, 1, 1);
  return { range: range, currentValue: '' };
}


/**
 * Returns the named sheet, creating it (with the given header
 * row) if it doesn't already exist.
 */
function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}


/**
 * ONE-TIME SETUP HELPER.
 * Run this manually from the Apps Script editor (select
 * "seedStudents" in the function dropdown, then click Run) to
 * pre-populate four starter students. Safe to run more than
 * once — it skips any name that's already in the roster.
 * Feel free to edit the Instrument/Day/Time Slot values below,
 * or just add/move students afterwards from the Manage Students
 * tab in index.html.
 */
function seedStudents() {
  const starters = [
    { studentName: 'Jackson', instrument: 'Guitar', day: 'Monday', timeSlot: '4–5 PM' },
    { studentName: 'Vedanth', instrument: 'Piano', day: 'Monday', timeSlot: '5–6 PM' },
    { studentName: 'Krupa', instrument: 'Drums', day: 'Monday', timeSlot: '6–7 PM' },
    { studentName: 'Asha', instrument: 'Vocals', day: 'Monday', timeSlot: '7–8 PM' }
  ];

  const existing = listStudents(null).map(function (s) { return s.studentName; });

  starters.forEach(function (s) {
    if (existing.indexOf(s.studentName) === -1) {
      addStudent(s);
    }
  });
}


function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
