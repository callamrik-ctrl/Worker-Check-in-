/**
 * Fateh Worker Hours — Apps Script (v2, Nov 2026)
 *
 * SAFETY RULES this version follows:
 *  - The script NEVER deletes or re-sorts rows in "Time Log".
 *  - Every change to the sheet happens inside one document lock, so two
 *    check-ins at the same moment can no longer damage each other.
 *  - New entries are inserted at their correct place (newest on top,
 *    one empty row between weeks).
 */

const SETTINGS = {
  WORKERS_SHEET: "Workers",
  LOG_SHEET: "Time Log",
  TIMEZONE: "America/Toronto",
};
const SUMMARY_EMAIL = "fatehplumelec@gmail.com";

const COLORS = {
  header: "#0b4ea2",
  nameHeader: "#c62828",
  problem: "#f4cccc", // red: missing check in / missing check out
  warning: "#fce5cd", // orange: duplicate entry / checked in twice
  open: "#fff2cc", // yellow: checked in right now
  weekGap: "#e8eef7", // empty row between weeks in Time Log
  band: "#dbe7f7", // week header rows in worker tabs
  ok: "#d9ead3", // green status
};
const MANAGED_BACKGROUNDS = ["", "#ffffff", COLORS.problem, COLORS.warning, COLORS.open, COLORS.weekGap];

const NOTE_PREFIX = "⚠ ";
const OLD_SCRIPT_NOTE_MARKERS = [
  "Worker forgot to check out. System closed this work date at 11:59 PM.",
  "Manual entry conflict:",
  "Invalid manual date:",
];
const MANUAL_ENTRY_NOTE = "Manual Entry";
const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const DAY_NAMES = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];

// =====================================================================
// Menu
// =====================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("⏱ Worker Hours")
    .addItem("➕ Add manual entry", "showManualEntryForm")
    .addSeparator()
    .addItem("🔄 Refresh all tabs", "refreshEverything")
    .addItem("🎨 Re-apply Time Log design", "setupTimeLogDesign")
    .addToUi();
}

// Run ONCE after pasting this code: design + clean old notes + rebuild tabs.
function setupEverything() {
  setupTimeLogDesign();
  refreshEverything();
}

// Kept so old menu items / buttons keep working.
function repairWorkerTabSync() {
  refreshEverything();
}

function refreshEverything() {
  withLock_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    highlightTimeLog_(spreadsheet);
    const log = readLog_(spreadsheet); // read once, reuse for every tab
    getWorkerNames_(spreadsheet).forEach((name) => rebuildWorkerSheet_(spreadsheet, name, log));
  });
}

// =====================================================================
// Triggers (installable). Function names kept from the old version so the
// triggers that already exist keep working.
// =====================================================================

function installTimeLogMasterTriggers() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach((trigger) => {
    const handler = trigger.getHandlerFunction();
    if (handler === "handleTimeLogMasterEdit" || handler === "handleTimeLogMasterChange") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger("handleTimeLogMasterEdit").forSpreadsheet(spreadsheet).onEdit().create();
  ScriptApp.newTrigger("handleTimeLogMasterChange").forSpreadsheet(spreadsheet).onChange().create();
}

// When someone types in Time Log or Workers, refresh colours and tabs.
function handleTimeLogMasterEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  if (sheetName !== SETTINGS.LOG_SHEET && sheetName !== SETTINGS.WORKERS_SHEET) return;
  if (sheetName === SETTINGS.LOG_SHEET) {
    if (e.range.getLastRow() < 2) return;
    if (e.range.getColumn() > 7) return; // only Date/Time/Action/Name/Job/Notes matter
  }

  withLock_(() => {
    const spreadsheet = sheet.getParent();
    highlightTimeLog_(spreadsheet);

    let names = [];
    if (sheetName === SETTINGS.LOG_SHEET && e.range.getNumRows() <= 5) {
      const values = sheet.getRange(e.range.getRow(), 5, e.range.getNumRows(), 1).getValues();
      values.forEach((row) => names.push(String(row[0] || "").trim()));
      if (e.oldValue && e.range.getColumn() === 5) names.push(String(e.oldValue).trim());
      names = names.filter(Boolean);
    }
    if (!names.length) names = getWorkerNames_(spreadsheet);
    const log = readLog_(spreadsheet);
    uniqueList_(names).forEach((name) => rebuildWorkerSheet_(spreadsheet, name, log));
  });
}

// When someone deletes rows by hand, refresh everything.
function handleTimeLogMasterChange(e) {
  const changeType = e && e.changeType ? String(e.changeType) : "";
  if (changeType !== "REMOVE_ROW" && changeType !== "INSERT_ROW") return;
  refreshEverything();
}

// =====================================================================
// Website (doGet) — kept small and fast
// =====================================================================

function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = sanitizeCallback_(params.callback || "callback");
  const response = handleRequest_(params);
  return ContentService.createTextOutput(`${callback}(${JSON.stringify(response)});`)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function handleRequest_(params) {
  try {
    const action = String(params.action || "").trim();
    const name = String(params.name || "").trim();
    const pin = String(params.pin || "").trim();

    if (action !== "CHECK_IN" && action !== "CHECK_OUT" && action !== "CHECK_STATUS") {
      return fail_("Choose check in or check out.");
    }
    if (!pin) return fail_("Worker PIN is required.");

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const worker = findWorker_(spreadsheet, name, pin);
    if (worker && worker.blocked) return fail_("Your access is blocked. Please contact the company.");
    if (!worker) return fail_("Name or PIN is incorrect.");

    if (action === "CHECK_STATUS") {
      const status = getWorkerStatus_(spreadsheet, worker.name);
      return {
        ok: true,
        name: worker.name,
        lastAction: status.lastAction,
        nextAction: status.lastAction === "Check In" ? "CHECK_OUT" : "CHECK_IN",
        message: status.lastAction === "Check In" ? "Ready to check out." : "Ready to check in.",
      };
    }

    const lock = LockService.getDocumentLock();
    if (!lock.tryLock(25000)) {
      return fail_("The sheet is busy right now. Please tap the button again.");
    }
    try {
      // Check status again inside the lock so double taps cannot create two entries.
      const status = getWorkerStatus_(spreadsheet, worker.name);
      if (action === "CHECK_IN" && status.lastAction === "Check In") {
        return fail_(`${worker.name} is already checked in. Please check out first.`, "CHECK_OUT");
      }
      if (action === "CHECK_OUT" && status.lastAction !== "Check In") {
        return fail_(`${worker.name} is not checked in. Please check in first.`, "CHECK_IN");
      }

      const now = new Date();
      const dateKey = Utilities.formatDate(now, SETTINGS.TIMEZONE, "yyyy-MM-dd");
      const time = Utilities.formatDate(now, SETTINGS.TIMEZONE, "HH:mm:ss");
      const lat = String(params.latitude || "").trim();
      const lng = String(params.longitude || "").trim();

      insertLogEntry_(spreadsheet, {
        timestamp: now,
        dateKey,
        time,
        action: action === "CHECK_IN" ? "Check In" : "Check Out",
        name: worker.name,
        job: String(params.job || "").trim(),
        notes: String(params.notes || "").trim(),
        latitude: lat,
        longitude: lng,
        accuracy: String(params.accuracyMeters || "").trim(),
        mapLink: lat && lng ? `https://www.google.com/maps?q=${lat},${lng}` : "",
        localTime: String(params.clientLocalTime || "").trim(),
        timezone: String(params.timezone || "").trim(),
        device: String(params.userAgent || "").trim(),
      });
      SpreadsheetApp.flush();

      // The entry is saved. Colours and the worker tab are a bonus; never fail the check-in for them.
      try {
        highlightTimeLog_(spreadsheet);
        rebuildWorkerSheet_(spreadsheet, worker.name);
      } catch (refreshError) {
        console.error(refreshError);
      }

      return {
        ok: true,
        name: worker.name,
        action,
        date: Utilities.formatDate(now, SETTINGS.TIMEZONE, "EEE MMM d yyyy"),
        time,
        nextAction: action === "CHECK_IN" ? "CHECK_OUT" : "CHECK_IN",
        message: "Saved.",
      };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return fail_(error.message || "Could not save entry.");
  }
}

// Latest entry of this worker by real date + time (row order does not matter).
function getWorkerStatus_(spreadsheet, workerName) {
  const sheet = spreadsheet.getSheetByName(SETTINGS.LOG_SHEET);
  const cols = getLogColumns_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { lastAction: "" };

  const first = Math.min(cols.date, cols.time, cols.action, cols.name);
  const last = Math.max(cols.date, cols.time, cols.action, cols.name);
  const range = sheet.getRange(2, first, lastRow - 1, last - first + 1);
  const values = range.getValues();
  const display = range.getDisplayValues();
  const target = normalizeName_(workerName);
  let latest = null;

  for (let i = 0; i < values.length; i += 1) {
    if (normalizeName_(values[i][cols.name - first]) !== target) continue;
    const dateKey = parseDateKey_(values[i][cols.date - first], display[i][cols.date - first]);
    const time = parseTimeText_(display[i][cols.time - first]);
    if (!dateKey || !time) continue;
    const sortKey = `${dateKey} ${time}`;
    if (!latest || sortKey > latest.sortKey) {
      latest = { sortKey, dateKey, action: String(values[i][cols.action - first] || "").trim() };
    }
  }

  if (!latest) return { lastAction: "" };
  // A check-in from an earlier day that was never closed does not block today's check-in.
  if (latest.action === "Check In" && latest.dateKey < todayKey_()) return { lastAction: "Check Out", autoClosed: true };
  return { lastAction: latest.action };
}

// =====================================================================
// Inserting entries (never deletes anything)
// =====================================================================

/**
 * Inserts one entry at its correct place: newest first, one empty row
 * between weeks. Must be called inside the document lock.
 */
function insertLogEntry_(spreadsheet, entry) {
  const sheet = spreadsheet.getSheetByName(SETTINGS.LOG_SHEET);
  const cols = getLogColumns_(sheet);
  const width = getLogWidth_(sheet);
  const lastRow = sheet.getLastRow();
  const newKey = `${entry.dateKey} ${entry.time}`;
  const newWeek = weekStartKey_(entry.dateKey);

  // Read only Date + Time to find the spot.
  const model = [];
  if (lastRow >= 2) {
    const range = sheet.getRange(2, 1, lastRow - 1, width);
    const values = range.getValues();
    const display = range.getDisplayValues();
    values.forEach((row, i) => {
      const blank = display[i].every((v) => !String(v || "").trim());
      const dateKey = parseDateKey_(row[cols.date - 1], display[i][cols.date - 1]);
      const time = parseTimeText_(display[i][cols.time - 1]);
      model.push({
        row: i + 2,
        blank,
        data: Boolean(dateKey && time),
        key: dateKey && time ? `${dateKey} ${time}` : "",
        week: dateKey ? weekStartKey_(dateKey) : "",
      });
    });
  }

  const dataRows = model.filter((m) => m.data);
  const target = dataRows.find((m) => m.key < newKey) || null; // first older row
  const prev = target
    ? dataRows.filter((m) => m.row < target.row).pop() || null
    : dataRows[dataRows.length - 1] || null;
  const isBlankRow = (rowNumber) => {
    const m = model[rowNumber - 2];
    return Boolean(m && m.blank);
  };

  let insertAt;
  let gapBefore = false;
  let gapAfter = false;

  if (!target) {
    // Oldest entry of all: goes after the last data row.
    insertAt = prev ? prev.row + 1 : 2;
    gapBefore = Boolean(prev && prev.week !== newWeek);
  } else if (prev && prev.week === newWeek) {
    // Same week as the row above: sit right under it (above any week gap).
    insertAt = prev.row + 1;
    gapAfter = target.week !== newWeek && !isBlankRow(prev.row + 1);
  } else if (target.week === newWeek) {
    // Same week as the row below: sit right above it (under any week gap).
    insertAt = target.row;
    gapBefore = Boolean(prev) && !isBlankRow(target.row - 1);
  } else {
    // A week that has no rows yet.
    insertAt = target.row;
    gapAfter = true;
    gapBefore = Boolean(prev) && !isBlankRow(target.row - 1);
  }

  const count = 1 + (gapBefore ? 1 : 0) + (gapAfter ? 1 : 0);
  if (insertAt <= lastRow) {
    sheet.insertRowsBefore(insertAt, count);
  } else if (insertAt + count - 1 > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), insertAt + count - 1 - sheet.getMaxRows());
  }

  const block = sheet.getRange(insertAt, 1, count, width);
  block.clearFormat(); // new rows would otherwise copy the colour/style of the row above
  block.clearNote();

  const dataRow = insertAt + (gapBefore ? 1 : 0);
  const rowValues = new Array(width).fill("");
  const set = (col, value) => {
    if (col) rowValues[col - 1] = value;
  };
  set(cols.timestamp, entry.timestamp || "");
  set(cols.date, dateFromKey_(entry.dateKey));
  set(cols.time, entry.time);
  set(cols.action, entry.action);
  set(cols.name, entry.name);
  set(cols.job, entry.job || "");
  set(cols.notes, entry.notes || "");
  set(cols.latitude, entry.latitude || "");
  set(cols.longitude, entry.longitude || "");
  set(cols.accuracy, entry.accuracy || "");
  set(cols.mapLink, entry.mapLink || "");
  set(cols.localTime, entry.localTime || "");
  set(cols.timezone, entry.timezone || "");
  set(cols.device, entry.device || "");

  sheet.getRange(dataRow, cols.time).setNumberFormat("@");
  if (cols.timestamp) sheet.getRange(dataRow, cols.timestamp).setNumberFormat("M/d/yyyy HH:mm:ss");
  sheet.getRange(dataRow, cols.date).setNumberFormat("ddd mmm d yyyy");
  sheet.getRange(dataRow, 1, 1, width).setValues([rowValues]);
  return dataRow;
}

// =====================================================================
// Reading + analysing the log
// =====================================================================

function readLog_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(SETTINGS.LOG_SHEET);
  const cols = getLogColumns_(sheet);
  const width = getLogWidth_(sheet);
  const lastRow = sheet.getLastRow();
  const entries = [];
  if (lastRow < 2) return { sheet, cols, width, lastRow, entries, values: [], display: [] };

  const range = sheet.getRange(2, 1, lastRow - 1, width);
  const values = range.getValues();
  const display = range.getDisplayValues();
  values.forEach((row, i) => {
    const name = String(row[cols.name - 1] || "").trim();
    const action = String(row[cols.action - 1] || "").trim();
    const dateKey = parseDateKey_(row[cols.date - 1], display[i][cols.date - 1]);
    const time = parseTimeText_(display[i][cols.time - 1]);
    if (!name || !dateKey || !time || (action !== "Check In" && action !== "Check Out")) return;
    entries.push({
      row: i + 2,
      index: i,
      name,
      action,
      dateKey,
      time,
      sortKey: `${dateKey} ${time}`,
      job: cols.job ? String(row[cols.job - 1] || "").trim() : "",
      notes: cols.notes ? String(row[cols.notes - 1] || "").trim() : "",
      mapLink: cols.mapLink ? String(row[cols.mapLink - 1] || "").trim() : "",
    });
  });
  return { sheet, cols, width, lastRow, entries, values, display };
}

/**
 * Groups entries by worker + day and pairs Check In → Check Out.
 * Each entry gets entry.problem: "NO_IN", "NO_OUT", "DUPLICATE", "DOUBLE_IN", "OPEN" or "".
 * Returns { days: { "<worker>|<date>": day } }.
 */
function analyse_(entries) {
  const today = todayKey_();
  const groups = {};
  entries.forEach((entry) => {
    entry.problem = "";
    const key = `${normalizeName_(entry.name)}|${entry.dateKey}`;
    if (!groups[key]) groups[key] = [];
    groups[key].push(entry);
  });

  const days = {};
  Object.keys(groups).forEach((key) => {
    const list = groups[key].slice().sort((a, b) => (a.sortKey < b.sortKey ? -1 : a.sortKey > b.sortKey ? 1 : a.row - b.row));
    let open = null;
    let lastOut = null;
    const pairs = [];

    list.forEach((entry) => {
      if (entry.action === "Check In") {
        if (open) {
          entry.problem = open.time === entry.time ? "DUPLICATE" : "DOUBLE_IN";
          return;
        }
        open = entry;
        return;
      }
      // Check Out
      if (open) {
        pairs.push({ start: open, end: entry });
        open = null;
        lastOut = entry;
      } else if (lastOut && lastOut.time === entry.time) {
        entry.problem = "DUPLICATE";
      } else {
        entry.problem = "NO_IN";
      }
    });
    if (open) open.problem = list[0].dateKey < today ? "NO_OUT" : "OPEN";

    let minutes = 0;
    pairs.forEach((pair) => {
      minutes += Math.max(0, minutesOf_(pair.end.time) - minutesOf_(pair.start.time));
    });
    const workHours = round2_(minutes / 60);
    const breakHours = workHours > 5 ? 0.5 : 0;
    const payable = round2_(Math.max(workHours - breakHours, 0));

    const problems = list.map((entry) => entry.problem);
    let status = "✅ Complete";
    let statusColor = COLORS.ok;
    if (problems.indexOf("NO_IN") !== -1) {
      status = "❌ Missing Check In";
      statusColor = COLORS.problem;
    } else if (problems.indexOf("NO_OUT") !== -1) {
      status = "❌ Missing Check Out";
      statusColor = COLORS.problem;
    } else if (problems.indexOf("DUPLICATE") !== -1) {
      status = "⚠️ Duplicate entry";
      statusColor = COLORS.warning;
    } else if (problems.indexOf("DOUBLE_IN") !== -1) {
      status = "⚠️ Checked in twice";
      statusColor = COLORS.warning;
    } else if (problems.indexOf("OPEN") !== -1) {
      status = "🟢 Working now";
      statusColor = COLORS.open;
    }

    const ins = list.filter((entry) => entry.action === "Check In" && entry.problem !== "DUPLICATE");
    const outs = list.filter((entry) => entry.action === "Check Out" && entry.problem !== "DUPLICATE");
    days[key] = {
      name: list[0].name,
      dateKey: list[0].dateKey,
      firstIn: ins.length ? ins[0].time : "",
      lastOut: outs.length ? outs[outs.length - 1].time : "",
      workHours: pairs.length ? workHours : "",
      breakHours: pairs.length && breakHours ? breakHours : "",
      payable: pairs.length ? payable : "",
      status,
      statusColor,
      hasProblem: statusColor === COLORS.problem || statusColor === COLORS.warning,
      jobs: uniqueList_(list.map((entry) => entry.job).filter(Boolean)).join("; "),
      notes: uniqueList_(list.map((entry) => entry.notes).filter((n) => n && n !== MANUAL_ENTRY_NOTE)).join("; "),
    };
  });
  return { days };
}

const PROBLEM_TEXT = {
  NO_IN: "Check Out without a Check In — add the Check In time (⏱ Worker Hours → Add manual entry).",
  NO_OUT: "Check In without a Check Out — add the Check Out time (⏱ Worker Hours → Add manual entry).",
  DUPLICATE: "Same entry twice — you can delete this row.",
  DOUBLE_IN: "Checked in again without checking out first.",
  OPEN: "",
};

// =====================================================================
// Time Log colours + notes (one read, one write — fast)
// =====================================================================

function highlightTimeLog_(spreadsheet) {
  const log = readLog_(spreadsheet);
  if (log.lastRow < 2) return;
  analyse_(log.entries);

  const sheet = log.sheet;
  const rowCount = log.lastRow - 1;
  const range = sheet.getRange(2, 1, rowCount, log.width);
  const backgrounds = range.getBackgrounds();
  const actionNotesRange = sheet.getRange(2, log.cols.action, rowCount, 1);
  const actionNotes = actionNotesRange.getNotes();

  const problemByRow = {};
  log.entries.forEach((entry) => {
    problemByRow[entry.index] = entry.problem;
  });

  const newBackgrounds = backgrounds.map((rowColors, i) => {
    const isBlank = log.display[i].every((v) => !String(v || "").trim());
    const problem = problemByRow[i] || "";
    let color = null;
    if (isBlank) color = COLORS.weekGap;
    else if (problem === "NO_IN" || problem === "NO_OUT") color = COLORS.problem;
    else if (problem === "DUPLICATE" || problem === "DOUBLE_IN") color = COLORS.warning;
    else if (problem === "OPEN") color = COLORS.open;

    return rowColors.map((current) => {
      const lower = String(current || "").toLowerCase();
      const managed = MANAGED_BACKGROUNDS.indexOf(lower) !== -1;
      if (color) return color;
      return managed ? null : current; // keep colours you set yourself
    });
  });

  let notesChanged = false;
  const newActionNotes = actionNotes.map((row, i) => {
    const cleaned = cleanNote_(row[0]);
    const problemText = PROBLEM_TEXT[problemByRow[i] || ""] || "";
    const note = problemText ? (cleaned ? `${cleaned}\n${NOTE_PREFIX}${problemText}` : `${NOTE_PREFIX}${problemText}`) : cleaned;
    if (note !== row[0]) notesChanged = true;
    return [note];
  });

  range.setBackgrounds(newBackgrounds);
  if (notesChanged) actionNotesRange.setNotes(newActionNotes);

  // Old script left marker notes in the Notes column too — remove them once.
  if (log.cols.notes) {
    const notesRange = sheet.getRange(2, log.cols.notes, rowCount, 1);
    const notes = notesRange.getNotes();
    let changed = false;
    const cleaned = notes.map((row) => {
      const c = cleanNote_(row[0]);
      if (c !== row[0]) changed = true;
      return [c];
    });
    if (changed) notesRange.setNotes(cleaned);
  }
}

function cleanNote_(note) {
  return String(note || "")
    .split("\n")
    .filter((line) => {
      const text = String(line || "");
      if (text.indexOf(NOTE_PREFIX) === 0) return false;
      return !OLD_SCRIPT_NOTE_MARKERS.some((marker) => text.indexOf(marker) !== -1);
    })
    .join("\n")
    .trim();
}

// =====================================================================
// Time Log design (run from the menu; safe to run again)
// =====================================================================

function setupTimeLogDesign() {
  withLock_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(SETTINGS.LOG_SHEET);
    const cols = getLogColumns_(sheet);
    const width = getLogWidth_(sheet);

    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 34);
    const header = sheet.getRange(1, 1, 1, width);
    header
      .setBackground(COLORS.header)
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setVerticalAlignment("middle")
      .setHorizontalAlignment("center")
      .setWrap(true);

    // Red "Name" header with a how-to note.
    const nameHeader = sheet.getRange(1, cols.name);
    nameHeader.setValue("Name 🔍").setBackground(COLORS.nameHeader);
    nameHeader.setNote(
      "🔍 Sirf ek worker dekhna hai?\n" +
        "Upar menu: Data → Filter views → worker ka naam chuno.\n" +
        "Wapas sab dekhne ke liye: filter view band karo (upar right ✕)."
    );
    // getLogColumns_ looks for "Name" — it also accepts "Name 🔍".

    const widths = { 1: 140, [cols.date]: 115, [cols.time]: 75, [cols.action]: 90, [cols.name]: 125, [cols.notes]: 240 };
    if (cols.mapLink) widths[cols.mapLink] = 150;
    Object.keys(widths).forEach((col) => {
      if (Number(col)) sheet.setColumnWidth(Number(col), widths[col]);
    });

    // Green "Check In" / orange "Check Out" text.
    const actionColumn = sheet.getRange(1, cols.action, sheet.getMaxRows(), 1);
    const otherRules = sheet.getConditionalFormatRules().filter((rule) => {
      const ranges = rule.getRanges();
      return !(ranges.length === 1 && ranges[0].getColumn() === cols.action && ranges[0].getNumColumns() === 1);
    });
    otherRules.push(
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Check In").setFontColor("#137333").setBold(true).setRanges([actionColumn]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Check Out").setFontColor("#b45309").setBold(true).setRanges([actionColumn]).build()
    );
    sheet.setConditionalFormatRules(otherRules);

    // Technical columns into collapsible groups (data stays, just folded away).
    groupAndCollapseColumns_(sheet, [cols.latitude, cols.longitude, cols.accuracy]);
    const tech = [cols.localTime, cols.timezone, cols.device];
    for (let c = cols.device + 1; c <= width; c += 1) tech.push(c); // Source ID, Column 1-8
    groupAndCollapseColumns_(sheet, tech);

    // Dropdowns that help when typing by hand.
    const body = sheet.getMaxRows() - 1;
    sheet.getRange(2, cols.action, body, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(["Check In", "Check Out"], true).setAllowInvalid(false).build()
    );
    const workers = spreadsheet.getSheetByName(SETTINGS.WORKERS_SHEET);
    sheet.getRange(2, cols.name, body, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInRange(workers.getRange("A2:A"), true).setAllowInvalid(false).build()
    );
    sheet.getRange(2, cols.date, body, 1).setNumberFormat("ddd mmm d yyyy");

    highlightTimeLog_(spreadsheet);
  });
}

function groupAndCollapseColumns_(sheet, columns) {
  const list = columns.filter(Boolean).sort((a, b) => a - b);
  if (!list.length) return;
  const start = list[0];
  const end = list[list.length - 1];
  const range = sheet.getRange(1, start, 1, end - start + 1);
  sheet.showColumns(start, end - start + 1);
  if (sheet.getColumnGroupDepth(start) === 0) {
    range.shiftColumnGroupDepth(1);
  }
  const group = sheet.getColumnGroup(start, 1);
  if (group) group.collapse();
}

// =====================================================================
// Worker tabs: Daily Summary (left) + Time Entries (right)
// =====================================================================

const SUMMARY_HEADERS = ["Date", "First In", "Last Out", "Work Hrs", "Break", "Payable Hrs", "Pay Rate", "Pay Amount", "Status", "Jobs", "Notes"];
const ENTRY_HEADERS = ["Date", "Time", "Action", "Job", "Notes", "Map", "Check"];
const SUMMARY_COL = 1; // A..K
const ENTRY_COL = 13; // M..S  (L is an empty spacer)

function rebuildWorkerSheet_(spreadsheet, workerName, cachedLog) {
  const sheetName = getWorkerSheetName_(workerName);
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) sheet = spreadsheet.insertSheet(sheetName);

  const saved = captureWorkerAnnotations_(sheet);
  const log = cachedLog || readLog_(spreadsheet);
  const { days } = analyse_(log.entries);
  const target = normalizeName_(workerName);
  const entries = log.entries
    .filter((entry) => normalizeName_(entry.name) === target)
    .sort((a, b) => (a.sortKey < b.sortKey ? 1 : a.sortKey > b.sortKey ? -1 : 0));
  const dayList = Object.keys(days)
    .filter((key) => key.split("|")[0] === target)
    .map((key) => days[key])
    .sort((a, b) => (a.dateKey < b.dateKey ? 1 : -1));

  // ---- Daily Summary rows (with a header row for every week) ----
  const summary = [];
  const summaryKinds = []; // "band" | "day"
  const summaryColors = [];
  const bandRowsForDays = []; // [bandIndex, firstDayIndex, lastDayIndex]
  let currentWeek = "";
  dayList.forEach((day) => {
    const week = weekStartKey_(day.dateKey);
    if (week !== currentWeek) {
      currentWeek = week;
      const weekDays = dayList.filter((d) => weekStartKey_(d.dateKey) === week);
      const total = round2_(weekDays.reduce((sum, d) => sum + (Number(d.payable) || 0), 0));
      const worked = round2_(weekDays.reduce((sum, d) => sum + (Number(d.workHours) || 0), 0));
      const issues = weekDays.filter((d) => d.hasProblem).length;
      bandRowsForDays.push([summary.length, summary.length + 1, summary.length + weekDays.length]);
      summary.push([
        `📅 Week of ${weekLabel_(week)}`, "", "", worked, "", total, "", "",
        issues ? `⚠️ ${issues} day${issues > 1 ? "s" : ""} to fix` : "Week total", "", "",
      ]);
      summaryKinds.push("band");
      summaryColors.push(null);
    }
    const note = saved[day.dateKey] || {};
    summary.push([
      displayDate_(day.dateKey),
      day.firstIn ? displayTime_(day.firstIn) : "",
      day.lastOut ? displayTime_(day.lastOut) : "",
      day.workHours,
      day.breakHours,
      day.payable,
      note.payRate !== undefined ? note.payRate : "",
      "",
      day.status,
      day.jobs,
      note.notes || day.notes || "",
    ]);
    summaryKinds.push("day");
    summaryColors.push(day.statusColor);
  });

  // ---- Time Entries rows (also grouped by week) ----
  const entryRows = [];
  const entryKinds = [];
  const entryProblems = [];
  currentWeek = "";
  entries.forEach((entry) => {
    const week = weekStartKey_(entry.dateKey);
    if (week !== currentWeek) {
      currentWeek = week;
      entryRows.push([`📅 Week of ${weekLabel_(week)}`, "", "", "", "", "", ""]);
      entryKinds.push("band");
      entryProblems.push("");
    }
    const check = {
      NO_IN: "❌ No Check In",
      NO_OUT: "❌ No Check Out",
      DUPLICATE: "⚠️ Duplicate",
      DOUBLE_IN: "⚠️ Checked in twice",
      OPEN: "🟢 Working now",
    }[entry.problem] || "";
    entryRows.push([
      displayDate_(entry.dateKey),
      displayTime_(entry.time),
      entry.action,
      entry.job,
      entry.notes,
      entry.mapLink ? `=HYPERLINK("${entry.mapLink.replace(/"/g, "")}","📍 Map")` : "",
      check,
    ]);
    entryKinds.push("entry");
    entryProblems.push(entry.problem);
  });

  // ---- Write everything in a few batch calls ----
  sheet.clear(); // values + formats on this generated tab only
  sheet.clearNotes();
  sheet.setConditionalFormatRules([]);
  const maxNeeded = Math.max(summary.length, entryRows.length) + 2;
  if (sheet.getMaxRows() < maxNeeded) sheet.insertRowsAfter(sheet.getMaxRows(), maxNeeded - sheet.getMaxRows());
  if (sheet.getMaxColumns() < ENTRY_COL + ENTRY_HEADERS.length - 1) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), ENTRY_COL + ENTRY_HEADERS.length - 1 - sheet.getMaxColumns());
  }

  sheet.getRange(1, SUMMARY_COL).setValue(`👷 ${workerName} — Daily Summary`);
  sheet.getRange(1, ENTRY_COL).setValue("🕘 Time Entries");
  sheet.getRange(1, SUMMARY_COL, 1, ENTRY_COL + ENTRY_HEADERS.length - 1).setFontSize(13).setFontWeight("bold").setFontColor(COLORS.header);
  sheet.getRange(2, SUMMARY_COL, 1, SUMMARY_HEADERS.length).setValues([SUMMARY_HEADERS]);
  sheet.getRange(2, ENTRY_COL, 1, ENTRY_HEADERS.length).setValues([ENTRY_HEADERS]);
  [sheet.getRange(2, SUMMARY_COL, 1, SUMMARY_HEADERS.length), sheet.getRange(2, ENTRY_COL, 1, ENTRY_HEADERS.length)].forEach((range) => {
    range.setBackground(COLORS.header).setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  });

  if (summary.length) {
    const range = sheet.getRange(3, SUMMARY_COL, summary.length, SUMMARY_HEADERS.length);
    range.setValues(summary);
    // Pay Amount formulas: day = Payable × Rate, week = sum of its days.
    const formulas = summary.map((row, i) => {
      const r = i + 3;
      if (summaryKinds[i] === "day") return [`=IF(G${r}<>"",F${r}*G${r},"")`];
      const band = bandRowsForDays.find((b) => b[0] === i);
      return [band ? `=IF(SUM(H${band[1] + 3}:H${band[2] + 3})>0,SUM(H${band[1] + 3}:H${band[2] + 3}),"")` : ""];
    });
    sheet.getRange(3, SUMMARY_COL + 7, summary.length, 1).setFormulas(formulas);

    const backgrounds = summary.map((row, i) =>
      row.map((cell, c) => {
        if (summaryKinds[i] === "band") return COLORS.band;
        if (c === 8) return summaryColors[i];
        return summaryColors[i] === COLORS.problem ? COLORS.problem : null;
      })
    );
    range.setBackgrounds(backgrounds);
    range.setFontWeights(summary.map((row, i) => row.map((cell, c) => (summaryKinds[i] === "band" || c === 5 ? "bold" : "normal"))));
    range.setFontColors(summary.map((row, i) => row.map(() => (summaryKinds[i] === "band" ? COLORS.header : "#202124"))));
    sheet.getRange(3, SUMMARY_COL + 3, summary.length, 3).setNumberFormat("0.00");
    sheet.getRange(3, SUMMARY_COL + 6, summary.length, 2).setNumberFormat("$#,##0.00");
  }

  if (entryRows.length) {
    const range = sheet.getRange(3, ENTRY_COL, entryRows.length, ENTRY_HEADERS.length);
    range.setValues(entryRows.map((row) => row.map((cell) => (String(cell).indexOf("=HYPERLINK") === 0 ? "" : cell))));
    const linkFormulas = entryRows.map((row) => [String(row[5]).indexOf("=HYPERLINK") === 0 ? row[5] : ""]);
    sheet.getRange(3, ENTRY_COL + 5, entryRows.length, 1).setFormulas(linkFormulas);
    const backgrounds = entryRows.map((row, i) =>
      row.map(() => {
        if (entryKinds[i] === "band") return COLORS.band;
        const p = entryProblems[i];
        if (p === "NO_IN" || p === "NO_OUT") return COLORS.problem;
        if (p === "DUPLICATE" || p === "DOUBLE_IN") return COLORS.warning;
        if (p === "OPEN") return COLORS.open;
        return null;
      })
    );
    range.setBackgrounds(backgrounds);
    range.setFontWeights(entryRows.map((row, i) => row.map((cell, c) => (entryKinds[i] === "band" || c === 2 ? "bold" : "normal"))));
    range.setFontColors(
      entryRows.map((row, i) =>
        row.map((cell, c) => {
          if (entryKinds[i] === "band") return COLORS.header;
          if (c === 2) return cell === "Check In" ? "#137333" : "#b45309";
          return "#202124";
        })
      )
    );
  }

  const widths = [115, 75, 75, 70, 55, 85, 70, 90, 150, 140, 220, 24, 115, 75, 85, 120, 200, 70, 130];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setFrozenRows(2);
}

// Keeps Pay Rate and your own Notes per date when the tab is rebuilt.
// Works with the old layout (summary in K..U) and the new one (A..K).
function captureWorkerAnnotations_(sheet) {
  const saved = {};
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(sheet.getLastColumn(), 26);
  if (lastRow < 3 || lastCol < 2) return saved;

  const headers = sheet.getRange(2, 1, 1, lastCol).getDisplayValues()[0].map((h) => String(h || "").trim());
  let firstIn = headers.indexOf("First Check In");
  if (firstIn === -1) firstIn = headers.indexOf("First In");
  if (firstIn < 1) return saved;
  const dateIdx = firstIn - 1;
  const payIdx = headers.indexOf("Pay Rate");
  const statusIdx = headers.indexOf("Status");
  let notesIdx = -1;
  for (let i = statusIdx + 1; i < headers.length && statusIdx !== -1; i += 1) {
    if (headers[i] === "Notes" || headers[i] === "Pay Notes") {
      notesIdx = i;
      break;
    }
  }

  const range = sheet.getRange(3, 1, lastRow - 2, lastCol);
  const values = range.getValues();
  const display = range.getDisplayValues();
  values.forEach((row, i) => {
    const text = String(display[i][dateIdx] || "");
    if (!text || text.indexOf("📅") === 0) return;
    const dateKey = parseDateKey_(row[dateIdx], text);
    if (!dateKey) return;
    const payRate = payIdx === -1 ? "" : row[payIdx];
    const notes = notesIdx === -1 ? "" : String(row[notesIdx] || "").trim();
    if (payRate !== "" || notes) saved[dateKey] = { payRate, notes };
  });
  return saved;
}

// =====================================================================
// Easy manual entry: menu → form
// =====================================================================

function showManualEntryForm() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workers = getActiveWorkerNames_(spreadsheet);
  const options = workers.map((name) => `<option value="${escapeHtml_(name)}">${escapeHtml_(name)}</option>`).join("");
  const today = todayKey_();
  const html = `
<style>
  body { font-family: Arial, sans-serif; font-size: 14px; margin: 4px; }
  label { display: block; margin-top: 10px; font-weight: bold; }
  input, select { width: 100%; padding: 6px; margin-top: 4px; box-sizing: border-box; font-size: 14px; }
  .hint { color: #666; font-size: 12px; margin-top: 2px; }
  button { margin-top: 16px; width: 100%; padding: 10px; font-size: 15px; background: #0b4ea2; color: #fff; border: 0; border-radius: 4px; cursor: pointer; }
  button:disabled { background: #999; }
  #msg { margin-top: 10px; font-weight: bold; }
</style>
<label>Worker</label>
<select id="name">${options}</select>
<label>Date</label>
<input type="date" id="date" value="${today}">
<label>Check In time</label>
<input type="time" id="checkIn">
<div class="hint">Khali chhodo agar worker ne app se Check In kiya tha.</div>
<label>Check Out time</label>
<input type="time" id="checkOut">
<div class="hint">Khali chhodo agar worker ne app se Check Out kiya tha.</div>
<label>Note (optional)</label>
<input type="text" id="note" placeholder="e.g. forgot to check out">
<button id="save" onclick="save()">Save entry</button>
<div id="msg"></div>
<script>
  function save() {
    var btn = document.getElementById('save');
    var msg = document.getElementById('msg');
    btn.disabled = true;
    msg.style.color = '#333';
    msg.textContent = 'Saving... please wait';
    google.script.run
      .withSuccessHandler(function (text) { msg.style.color = 'green'; msg.textContent = text; btn.disabled = false;
        document.getElementById('checkIn').value = ''; document.getElementById('checkOut').value = ''; document.getElementById('note').value = ''; })
      .withFailureHandler(function (err) { msg.style.color = 'red'; msg.textContent = err.message; btn.disabled = false; })
      .addManualEntry({
        name: document.getElementById('name').value,
        date: document.getElementById('date').value,
        checkIn: document.getElementById('checkIn').value,
        checkOut: document.getElementById('checkOut').value,
        note: document.getElementById('note').value
      });
  }
</script>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(360).setHeight(480), "Add manual entry");
}

function addManualEntry(form) {
  const name = String(form.name || "").trim();
  const dateKey = String(form.date || "").trim();
  const checkIn = parseTimeText_(form.checkIn);
  const checkOut = parseTimeText_(form.checkOut);
  const note = String(form.note || "").trim();

  if (!name) throw new Error("Worker chuno.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) throw new Error("Date chuno.");
  if (!checkIn && !checkOut) throw new Error("Check In ya Check Out ka time daalo (ya dono).");
  if (checkIn && checkOut && checkOut <= checkIn) throw new Error("Check Out, Check In ke baad hona chahiye.");

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  withLock_(() => {
    const log = readLog_(spreadsheet);
    const exists = (action, time) =>
      log.entries.some((e) => normalizeName_(e.name) === normalizeName_(name) && e.dateKey === dateKey && e.action === action && e.time === time);
    if (checkIn && exists("Check In", checkIn)) throw new Error("Ye Check In pehle se sheet mein hai.");
    if (checkOut && exists("Check Out", checkOut)) throw new Error("Ye Check Out pehle se sheet mein hai.");

    const noteText = note ? `${MANUAL_ENTRY_NOTE} - ${note}` : MANUAL_ENTRY_NOTE;
    if (checkIn) insertLogEntry_(spreadsheet, { dateKey, time: checkIn, action: "Check In", name, notes: noteText, timezone: SETTINGS.TIMEZONE });
    if (checkOut) insertLogEntry_(spreadsheet, { dateKey, time: checkOut, action: "Check Out", name, notes: noteText, timezone: SETTINGS.TIMEZONE });
    SpreadsheetApp.flush();
    highlightTimeLog_(spreadsheet);
    rebuildWorkerSheet_(spreadsheet, name);
  });
  return `✅ Saved: ${name}, ${displayDate_(dateKey)}. Aur entry daal sakte ho ya window band kar do.`;
}

// =====================================================================
// Daily summary email (every morning, only if someone worked)
// =====================================================================

function sendDailyWorkSummary() {
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  sendWorkSummaryForDate_(Utilities.formatDate(yesterday, SETTINGS.TIMEZONE, "yyyy-MM-dd"));
}

function testDailySummary() {
  sendWorkSummaryForDate_("2026-11-06");
}

function installDailySummaryTrigger() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === "sendDailyWorkSummary") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("sendDailyWorkSummary").timeBased().everyDays(1).atHour(9).inTimezone(SETTINGS.TIMEZONE).create();
}

function sendWorkSummaryForDate_(dateKey) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const log = readLog_(spreadsheet);
  const { days } = analyse_(log.entries);
  const list = Object.keys(days)
    .map((key) => days[key])
    .filter((day) => day.dateKey === dateKey)
    .sort((a, b) => (a.name < b.name ? -1 : 1));
  if (!list.length) return; // nobody worked: no email

  const totalPayable = round2_(list.reduce((sum, d) => sum + (Number(d.payable) || 0), 0));
  const problems = list.filter((d) => d.hasProblem).length;
  const dayLabel = longDate_(dateKey);

  const cards = list
    .map((d) => {
      const bad = d.hasProblem;
      const fix = bad
        ? `<div style="margin-top:8px;padding:8px;border-radius:6px;background:#fdecea;color:#b71c1c;font-weight:bold;">${escapeHtml_(d.status)} — please fix it with ⏱ Worker Hours → Add manual entry.</div>`
        : "";
      const extra = [d.jobs, d.notes].filter(Boolean).join(" • ");
      return `
      <div style="border:1px solid #dfe3ea;border-left:5px solid ${bad ? "#d93025" : "#0b4ea2"};border-radius:8px;padding:12px 14px;margin:10px 0;background:#fff;">
        <div style="font-size:16px;font-weight:bold;">👷 ${escapeHtml_(d.name)}</div>
        <div style="margin-top:6px;">🟢 In: <b>${d.firstIn ? displayTime_(d.firstIn) : "—"}</b> &nbsp; 🔴 Out: <b>${d.lastOut ? displayTime_(d.lastOut) : "—"}</b></div>
        <div style="margin-top:4px;">⏱ ${d.workHours === "" ? "—" : d.workHours} hrs worked • Break ${d.breakHours || 0} • <b>${d.payable === "" ? "—" : d.payable} payable hrs</b></div>
        <div style="margin-top:4px;">${escapeHtml_(d.status)}</div>
        ${extra ? `<div style="margin-top:4px;color:#555;">📝 ${escapeHtml_(extra)}</div>` : ""}
        ${fix}
      </div>`;
    })
    .join("");

  const headline =
    `${list.length} worker${list.length > 1 ? "s" : ""} worked • ${totalPayable} payable hours total` +
    (problems ? ` • ⚠️ ${problems} to fix` : "");
  const html = `
    <div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;background:#f6f8fb;padding:16px;border-radius:10px;">
      <div style="font-size:20px;font-weight:bold;color:#0b4ea2;">Good morning Fateh! ☀️</div>
      <div style="margin-top:4px;color:#333;">Here's the work summary for <b>${dayLabel}</b>:</div>
      <div style="margin-top:10px;padding:10px;background:#e8f0fe;border-radius:8px;font-weight:bold;">📊 ${headline}</div>
      ${cards}
      <div style="margin-top:12px;color:#888;font-size:12px;">Sent automatically from Fateh Worker Hours.</div>
    </div>`;

  MailApp.sendEmail({
    to: SUMMARY_EMAIL,
    subject: `Work Summary – ${dayLabel}${problems ? " ⚠️" : ""}`,
    htmlBody: html,
  });
}

// =====================================================================
// Helpers
// =====================================================================

function withLock_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error("Sheet abhi busy hai, 1 minute baad dobara try karo.");
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function getLogColumns_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 14);
  const headers = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map((h) => String(h || "").trim().toLowerCase());
  const find = (name) => {
    const idx = headers.findIndex((h) => h === name || h.indexOf(`${name} `) === 0);
    return idx === -1 ? 0 : idx + 1;
  };
  const cols = {
    timestamp: find("timestamp"),
    date: find("date"),
    time: find("time"),
    action: find("action"),
    name: find("name"),
    job: find("job"),
    notes: find("notes"),
    latitude: find("latitude"),
    longitude: find("longitude"),
    accuracy: find("accuracy meters"),
    mapLink: find("map link"),
    localTime: find("worker local time"),
    timezone: find("worker timezone"),
    device: find("device"),
  };
  ["date", "time", "action", "name"].forEach((key) => {
    if (!cols[key]) throw new Error(`Time Log is missing the "${key}" column header.`);
  });
  return cols;
}

// Number of columns that have a header (A..W today).
function getLogWidth_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 14);
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  let width = 14;
  headers.forEach((h, i) => {
    if (String(h || "").trim()) width = Math.max(width, i + 1);
  });
  return width;
}

// "yyyy-MM-dd" from a date cell (real date or text like "Fri Nov 6 2026").
function parseDateKey_(value, displayText) {
  const text = String(displayText || "").trim();
  let m = text.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})\b/i);
  if (m) return makeKey_(Number(m[3]), MONTHS[m[1].toLowerCase()], Number(m[2]));
  m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return makeKey_(Number(m[1]), Number(m[2]), Number(m[3]));
  m = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return makeKey_(Number(m[3]), Number(m[1]), Number(m[2]));
  if (value instanceof Date && !isNaN(value.getTime()) && value.getFullYear() > 2000) {
    return Utilities.formatDate(value, SETTINGS.TIMEZONE, "yyyy-MM-dd");
  }
  return "";
}

function makeKey_(y, mo, d) {
  if (!y || !mo || !d || mo > 12 || d > 31) return "";
  return `${y}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
}

// "HH:mm:ss" from text like "9:33:08", "09:33", "9:33 PM", "21:00:00".
function parseTimeText_(value) {
  const m = String(value || "").trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i);
  if (!m) return "";
  let h = Number(m[1]);
  const ampm = String(m[4] || "").toLowerCase();
  if (ampm === "pm" && h < 12) h += 12;
  if (ampm === "am" && h === 12) h = 0;
  if (h > 23 || Number(m[2]) > 59) return "";
  return `${String(h).padStart(2, "0")}:${m[2]}:${String(Number(m[3] || 0)).padStart(2, "0")}`;
}

function minutesOf_(time) {
  const p = time.split(":").map(Number);
  return p[0] * 60 + p[1] + (p[2] || 0) / 60;
}

function dateFromKey_(key) {
  const p = key.split("-").map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

function weekStartKey_(dateKey) {
  const d = dateFromKey_(dateKey);
  d.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  return makeKey_(d.getFullYear(), d.getMonth() + 1, d.getDate());
}

function weekLabel_(weekKey) {
  const start = dateFromKey_(weekKey);
  const end = dateFromKey_(weekKey);
  end.setDate(end.getDate() + 6);
  return `${MONTH_NAMES[start.getMonth()]} ${start.getDate()} – ${MONTH_NAMES[end.getMonth()]} ${end.getDate()}`;
}

function displayDate_(dateKey) {
  const d = dateFromKey_(dateKey);
  return `${DAY_NAMES[d.getDay()]} ${MONTH_NAMES[d.getMonth()]} ${d.getDate()} ${d.getFullYear()}`;
}

function longDate_(dateKey) {
  const d = dateFromKey_(dateKey);
  const long = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"][d.getDay()];
  return `${long}, ${MONTH_NAMES[d.getMonth()]} ${d.getDate()} ${d.getFullYear()}`;
}

function displayTime_(time) {
  const p = time.split(":").map(Number);
  const h12 = p[0] % 12 === 0 ? 12 : p[0] % 12;
  return `${h12}:${String(p[1]).padStart(2, "0")} ${p[0] < 12 ? "AM" : "PM"}`;
}

function todayKey_() {
  return Utilities.formatDate(new Date(), SETTINGS.TIMEZONE, "yyyy-MM-dd");
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}

function uniqueList_(items) {
  return [...new Set(items)];
}

function getWorkerNames_(spreadsheet) {
  const values = spreadsheet.getSheetByName(SETTINGS.WORKERS_SHEET).getDataRange().getValues();
  return values.slice(1).map((row) => String(row[0] || "").trim()).filter(Boolean);
}

function getActiveWorkerNames_(spreadsheet) {
  const values = spreadsheet.getSheetByName(SETTINGS.WORKERS_SHEET).getDataRange().getValues();
  return values
    .slice(1)
    .filter((row) => String(row[0] || "").trim() && isWorkerActive_(row[2]))
    .map((row) => String(row[0]).trim());
}

function findWorker_(spreadsheet, name, pin) {
  const values = spreadsheet.getSheetByName(SETTINGS.WORKERS_SHEET).getDataRange().getValues();
  const wantedName = normalizeName_(name);
  for (let row = 1; row < values.length; row += 1) {
    const workerName = String(values[row][0] || "").trim();
    const workerPin = String(values[row][1] || "").trim();
    const nameMatches = !wantedName || normalizeName_(workerName) === wantedName;
    if (workerName && nameMatches && workerPin === String(pin)) {
      return isWorkerActive_(values[row][2]) ? { name: workerName } : { name: workerName, blocked: true };
    }
  }
  return null;
}

function isWorkerActive_(value) {
  if (value === "" || value === null || typeof value === "undefined") return true;
  return String(value).trim().toUpperCase() !== "FALSE";
}

function getWorkerSheetName_(workerName) {
  const cleaned = String(workerName || "Worker").replace(/[\[\]\*\?\/\\:]/g, "-").trim().slice(0, 90) || "Worker";
  return [SETTINGS.WORKERS_SHEET, SETTINGS.LOG_SHEET].indexOf(cleaned) === -1 ? cleaned : `${cleaned} Worker`;
}

function normalizeName_(name) {
  return String(name || "").trim().replace(/\s+/g, " ").toLowerCase();
}

function escapeHtml_(text) {
  return String(text || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function sanitizeCallback_(callback) {
  return /^[a-zA-Z_$][\w$]*(\.[a-zA-Z_$][\w$]*)*$/.test(callback) ? callback : "callback";
}

function fail_(message, nextAction) {
  return { ok: false, message, nextAction: nextAction || "" };
}
