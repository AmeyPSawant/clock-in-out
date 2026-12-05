// Clock in / clock out -> "Timesheet" tab, with a total per physical timesheet on a "Totals" tab.
// Paste into Extensions > Apps Script inside the workbook.
const PIN = PropertiesService.getScriptProperties().getProperty("PIN"); // Project Settings > Script properties > PIN
const TAB = "HI - Timesheet";
const TOTALS = "Totals";
const AUTO_OUT_HOURS = 13; // forgot to clock out? the shift closes itself after this many hours
const OFFICE_AHEAD = "TIME(0,8,28)"; // office card clock is 8 min 28 s ahead
const LOG_TEMPLATE =
  "Pool(pH - , Cl Br - ), Spa(pH - , Cl Br - ),\nPool Action - \nSpa Action - ";
const DT_FORMAT = "mm/dd/yyyy h:mm:ss AM/PM"; // format for Clock in/out and Office clock in/out
const ANCHOR = Date.UTC(2026, 10, 30) / 86400000; // Monday 11/30/2026: first day of a two-week physical timesheet

// Run once (safe to run again): builds the tabs and the 10-minute auto clock-out timer.
function setup() {
  sheet_();
  total_(period_(new Date()));
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "autoClockOut")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("autoClockOut").timeBased().everyMinutes(10).create();
}

// Writes a sample 11 PM to 7 AM shift so you can check the layout. Delete the rows afterwards.
function testSplit() {
  const sh = sheet_();
  const midnight = Utilities.parseDate(
    Utilities.formatDate(new Date(), tz_(), "yyyy-MM-dd"),
    tz_(),
    "yyyy-MM-dd",
  ).getTime();
  const start = new Date(midnight - 3600000);
  const label = period_(start);
  total_(label);
  const r = sh.getLastRow() + 1;
  sh.appendRow(rowValues_(r, start, label));
  logCell_(sh, r);
  closeShift_(sh, r, new Date(midnight + 7 * 3600000));
}

function doGet(e) {
  return respond_({ action: "status", pin: e.parameter.pin });
}

function doPost(e) {
  let req = {};
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {}
  return respond_(req);
}

// Every reply also carries the reminder ticks, so all devices see the same ones.
function respond_(req) {
  const o = handle_(req);
  if (o.error !== "Wrong PIN") o.ticks = ticks_();
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function ticks_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const o = {};
  Object.keys(all)
    .filter((k) => k.indexOf("tick-") === 0)
    .forEach((k) => {
      o[k] = all[k];
    });
  return o;
}

function tz_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone();
}

function dayKey_(d) {
  return Utilities.formatDate(d, tz_(), "yyyy-MM-dd");
}

// // 12:00 AM after the given moment, in the sheet's time zone.
// function nextMidnight_(d) {
//   const p = dayKey_(d).split('-').map(Number);
//   const next = new Date(Date.UTC(p[0], p[1] - 1, p[2] + 1)).toISOString().slice(0, 10);
//   return Utilities.parseDate(next, tz_(), 'yyyy-MM-dd');
// }

// Label of the two-week physical timesheet (Monday to Sunday) that a date falls in, e.g. "11/30 to 12/13".
function period_(d) {
  const p = dayKey_(d).split("-").map(Number);
  const day = Date.UTC(p[0], p[1] - 1, p[2]) / 86400000;
  const start = ANCHOR + 14 * Math.floor((day - ANCHOR) / 14);
  const md = (n) => {
    const x = new Date(n * 86400000);
    return x.getUTCMonth() + 1 + "/" + x.getUTCDate();
  };
  return md(start) + " to " + md(start + 13);
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB);
  if (sh && sh.getLastRow() > 0 && sh.getRange("B1").getValue() !== "Weekday") {
    // earlier layout: keep its data under a new name and start fresh
    sh.setName(
      TAB +
        " (old " +
        Utilities.formatDate(new Date(), tz_(), "MMdd-HHmm") +
        ")",
    );
    sh = null;
  }
  if (!sh) sh = ss.insertSheet(TAB);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 9)
      .setValues([
        [
          "Shift date",
          "Weekday",
          "Clock in",
          "Clock out",
          "Hours",
          "Timesheet",
          "Note",
          "Office clock in",
          "Office clock out",
        ],
      ])
      .setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("mm/dd/yyyy");
    sh.getRange("C:D").setNumberFormat(DT_FORMAT);
    sh.getRange("E:E").setNumberFormat("[h]:mm");
    sh.getRange("H:I").setNumberFormat(DT_FORMAT);
    sh.setColumnWidths(1, 6, 110);
    sh.setColumnWidths(3, 2, 170);
    sh.setColumnWidths(8, 2, 170);
    sh.setColumnWidth(7, 400);

    sh.getRange("G:G").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  }
  return sh;
}

// Makes sure the Totals tab has a row (hh:mm sum) for this timesheet.
function total_(label) {
  const ss = SpreadsheetApp.getActive();
  let t = ss.getSheetByName(TOTALS);
  if (!t) {
    t = ss.insertSheet(TOTALS);
    t.getRange(1, 1, 1, 2)
      .setValues([["Timesheet", "Total hours"]])
      .setFontWeight("bold");
    t.setFrozenRows(1);
    t.setColumnWidths(1, 2, 140);
    t.getRange("B:B").setNumberFormat("[h]:mm");
  }
  const n = t.getLastRow();
  const labels =
    n > 1
      ? t
          .getRange(2, 1, n - 1, 1)
          .getValues()
          .map((r) => r[0])
      : [];
  if (labels.indexOf(label) === -1) {
    t.appendRow([label, `=SUMIF('${TAB}'!F:F,A${n + 1},'${TAB}'!E:E)`]);
  }
}

// Formats the new row r (dates, times, hours) and writes the pool/spa log template into column G: bold labels, italic pH and Cl Br.
function logCell_(sh, r) {
  const rt = SpreadsheetApp.newRichTextValue().setText(LOG_TEMPLATE);
  const mark = (words, style) =>
    words.forEach((w) => {
      for (
        let i = LOG_TEMPLATE.indexOf(w);
        i !== -1;
        i = LOG_TEMPLATE.indexOf(w, i + w.length)
      )
        rt.setTextStyle(i, i + w.length, style);
    });
  mark(
    ["Pool", "Spa", "Action"],
    SpreadsheetApp.newTextStyle().setBold(true).build(),
  );
  mark(["pH", "Cl Br"], SpreadsheetApp.newTextStyle().setItalic(true).build());
  sh.getRange(r, 1).setNumberFormat("mm/dd/yyyy");
  sh.getRange(r, 3, 1, 2).setNumberFormat(DT_FORMAT);
  sh.getRange(r, 5).setNumberFormat("[h]:mm");
  sh.getRange(r, 8, 1, 2).setNumberFormat(DT_FORMAT);
  sh.getRange(r, 7).setRichTextValue(rt.build());
}

function rowValues_(r, clockIn, label) {
  return [
    "=INT(C" + r + ")",
    "=TEXT(A" + r + ',"ddd")',
    clockIn,
    "",
    '=IF(OR(INDEX(C:C,ROW())="",INDEX(D:D,ROW())=""),"",MROUND(INDEX(D:D,ROW())-INDEX(C:C,ROW()),TIME(0,5,0)))',
    label,
    "",
    "=IF(C" + r + '="","",C' + r + "+" + OFFICE_AHEAD + ")",
    "=IF(D" + r + '="","",D' + r + "+" + OFFICE_AHEAD + ")",
  ];
}

// Last row with a clock in but no clock out (an open shift), or 0.
function openRow_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const v = sh.getRange(2, 3, n - 1, 2).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i][0] !== "" && v[i][1] === "") return i + 2;
  }
  return 0;
}

function since_(sh, row) {
  return sh.getRange(row, 3).getValue().getTime();
}

/// Closes the open row at `end`. The clock out can fall on the next date; the shift stays in one row. Returns the row used.
function closeShift_(sh, row, end, note) {
  const r = row;
  sh.getRange(r, 4).setValue(end);
  if (note) {
    const c = sh.getRange(r, 7),
      old = c.getRichTextValue();
    const rt = SpreadsheetApp.newRichTextValue().setText(
      (old.getText() ? old.getText() + "\n" : "") + note,
    );
    old
      .getRuns()
      .forEach((run) =>
        rt.setTextStyle(
          run.getStartIndex(),
          run.getEndIndex(),
          run.getTextStyle(),
        ),
      );
    c.setRichTextValue(rt.build());
  }
  return r;
}

function open_(sh, row, error) {
  return {
    state: "in",
    since: since_(sh, row),
    ts: sh.getRange(row, 6).getValue(),
    error: error,
  };
}

function handle_(req) {
  if (!PIN || req.pin !== PIN) return { error: "Wrong PIN" };

  if (req.action === "tick") {
    // timesheet reminder tick, shared by every device
    if (/^tick-\d+$/.test(req.key)) {
      const props = PropertiesService.getScriptProperties();
      if (req.day) props.setProperty(req.key, String(req.day).slice(0, 12));
      else props.deleteProperty(req.key);
    }
    return {};
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const row = openRow_(sh);
    const now = new Date(); // server time, so the phone clock never matters

    if (req.action === "in") {
      if (row) return open_(sh, row, "Already clocked in");
      const label = period_(now);
      total_(label);
      const r = sh.getLastRow() + 1;
      sh.appendRow(rowValues_(r, now, label));
      logCell_(sh, r);
      return { state: "in", since: now.getTime(), ts: label };
    }

    if (req.action === "out") {
      if (!row) return { state: "out", error: "Not clocked in" };
      const start = since_(sh, row);
      const ts = sh.getRange(row, 6).getValue();
      closeShift_(sh, row, now);
      return { state: "out", since: start, at: now.getTime(), ts: ts };
    }

    return row ? open_(sh, row) : { state: "out" };
  } finally {
    lock.releaseLock();
  }
}

// Closes any open shift older than AUTO_OUT_HOURS, at exactly that length, and flags the rows.
function autoClockOut() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const n = sh.getLastRow();
    if (n < 2) return;
    const limit = AUTO_OUT_HOURS * 3600000;
    const now = Date.now();
    const v = sh.getRange(2, 3, n - 1, 2).getValues();
    for (let i = 0; i < v.length; i++) {
      if (
        v[i][0] !== "" &&
        v[i][1] === "" &&
        now - v[i][0].getTime() >= limit
      ) {
        const row = i + 2;
        const last = closeShift_(
          sh,
          row,
          new Date(v[i][0].getTime() + limit),
          "Automatic Clock Out - adjust times",
        );
        sh.getRange(row, 1, last - row + 1, 9).setBackground("#fff4cc");
      }
    }
  } finally {
    lock.releaseLock();
  }
}

// Hides the Timesheet rows of every timesheet that has a Received On date (Totals column D), and shows the rest.
// Matches the Totals column A label against Timesheet column F.
function hideReceived() {
  const ss = SpreadsheetApp.getActive();
  const t = ss.getSheetByName(TOTALS),
    sh = ss.getSheetByName(TAB);
  if (!t || !sh || t.getLastRow() < 2 || sh.getLastRow() < 2) return;
  const received = {};
  t.getRange(2, 1, t.getLastRow() - 1, 4)
    .getValues()
    .forEach((r) => {
      if (r[0] !== "" && r[3] !== "") received[r[0]] = true;
    });
  const n = sh.getLastRow() - 1;
  sh.showRows(2, n);
  const labels = sh.getRange(2, 6, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (!received[labels[i][0]]) continue;
    let j = i;
    while (j + 1 < n && received[labels[j + 1][0]]) j++;
    sh.hideRows(i + 2, j - i + 1); // hide each run of rows with one call
    i = j;
  }
}

// Runs by itself when you edit a cell in the sheet; only the Totals tab matters here.
function onEdit(e) {
  if (e && e.range.getSheet().getName() === TOTALS) hideReceived();
}
