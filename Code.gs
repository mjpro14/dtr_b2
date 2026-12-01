const SHEET_LOGS = "Logs";
const SHEET_EMPLOYEES = "Employees";
const SHEET_SETTINGS = "Settings";
const DEFAULT_ADMIN_PIN = "1234";
const SPREADSHEET_ID = "1YHTg0anCqxFAfsPD8iDneYFY56Y_NyH5pg2NRN048c0";

function getTargetSpreadsheet() {
  if (SPREADSHEET_ID && String(SPREADSHEET_ID).trim() !== "") {
    return SpreadsheetApp.openById(String(SPREADSHEET_ID).trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error("Walang naka-set na SPREADSHEET_ID para sa standalone script.");
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function setupDatabase() {
  const ss = getTargetSpreadsheet();

  let logSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS);
  }
  const logHeaders = [
    "TimestampISO",
    "Date",
    "Time",
    "EmployeeID",
    "EmployeeName",
    "PunchType",
    "WorkMode",
    "GPS_Coords",
    "GPS_Address",
    "IP_Address",
    "IP_Location",
    "Remarks",
    "Schedule"
  ];
  if (logSheet.getLastRow() === 0) {
    logSheet.appendRow(logHeaders);
  } else {
    logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);
  }
  logSheet.setFrozenRows(1);

  let empSheet = ss.getSheetByName(SHEET_EMPLOYEES);
  if (!empSheet) {
    empSheet = ss.insertSheet(SHEET_EMPLOYEES);
  }
  const empHeaders = ["EmployeeID", "FullName", "Department", "PIN", "Status", "Schedule"];
  if (empSheet.getLastRow() === 0) {
    empSheet.appendRow(empHeaders);
  } else {
    empSheet.getRange(1, 1, 1, empHeaders.length).setValues([empHeaders]);
  }
  empSheet.setFrozenRows(1);

  if (empSheet.getLastRow() < 2) {
    empSheet.appendRow(["EMP-001", "Juan Dela Cruz", "Operations", "", "ACTIVE", "Day Shift (08:00 AM - 05:00 PM)"]);
  }

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
  }
  const settingsHeaders = ["Key", "Value"];
  if (settingsSheet.getLastRow() === 0) {
    settingsSheet.appendRow(settingsHeaders);
  } else {
    settingsSheet.getRange(1, 1, 1, settingsHeaders.length).setValues([settingsHeaders]);
  }
  settingsSheet.setFrozenRows(1);

  const settingsData = settingsSheet.getDataRange().getValues();
  const existingKeys = {};
  for (let i = 1; i < settingsData.length; i++) {
    const k = String(settingsData[i][0]).trim();
    if (k) existingKeys[k] = true;
  }

  const defaults = [
    ["admin_pin", DEFAULT_ADMIN_PIN],
    ["active_schedule_type", "DAY"],
    ["sched_day_start", "08:00"],
    ["sched_day_end", "17:00"],
    ["sched_day_grace", "15"],
    ["sched_night_start", "20:00"],
    ["sched_night_end", "05:00"],
    ["sched_night_grace", "15"],
    ["sched_custom_start", "09:00"],
    ["sched_custom_end", "18:00"],
    ["sched_custom_grace", "15"]
  ];

  for (let d = 0; d < defaults.length; d++) {
    if (!existingKeys[defaults[d][0]]) {
      settingsSheet.appendRow(defaults[d]);
    }
  }

  const sheet1 = ss.getSheetByName("Sheet1");
  if (sheet1 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet1);
  }

  return { success: true, message: "Database setup completed." };
}

function getSettingsMap(ss) {
  const map = {};
  const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) return map;
  const rows = settingsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || "").trim();
    if (key) {
      map[key] = String(rows[i][1] || "").trim();
    }
  }
  return map;
}

function setSettingValue(ss, key, value) {
  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    setupDatabase();
    settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  }
  const rows = settingsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === key) {
      settingsSheet.getRange(i + 1, 2).setValue(String(value));
      return;
    }
  }
  settingsSheet.appendRow([key, String(value)]);
}

function formatHhmmTo12h(hhmm) {
  if (!hhmm || String(hhmm).indexOf(":") === -1) return String(hhmm || "");
  const parts = String(hhmm).split(":");
  let h = parseInt(parts[0], 10);
  const m = parts[1];
  if (isNaN(h)) return String(hhmm);
  const ampm = h >= 12 ? "PM" : "AM";
  h = h % 12;
  if (h === 0) h = 12;
  return String(h).padStart(2, "0") + ":" + m + " " + ampm;
}

function getSchedulesState(ss) {
  const m = getSettingsMap(ss);
  const activeType = (m.active_schedule_type || "DAY").toUpperCase();

  const dayStart = m.sched_day_start || "08:00";
  const dayEnd = m.sched_day_end || "17:00";
  const dayGrace = parseInt(m.sched_day_grace || "15", 10);

  const nightStart = m.sched_night_start || "20:00";
  const nightEnd = m.sched_night_end || "05:00";
  const nightGrace = parseInt(m.sched_night_grace || "15", 10);

  const customStart = m.sched_custom_start || "09:00";
  const customEnd = m.sched_custom_end || "18:00";
  const customGrace = parseInt(m.sched_custom_grace || "15", 10);

  return {
    activeType: activeType,
    DAY: {
      type: "DAY",
      label: "Day Shift (" + formatHhmmTo12h(dayStart) + " - " + formatHhmmTo12h(dayEnd) + ")",
      startTime: dayStart,
      endTime: dayEnd,
      graceMins: isNaN(dayGrace) ? 15 : dayGrace
    },
    NIGHT: {
      type: "NIGHT",
      label: "Night Shift (" + formatHhmmTo12h(nightStart) + " - " + formatHhmmTo12h(nightEnd) + ")",
      startTime: nightStart,
      endTime: nightEnd,
      graceMins: isNaN(nightGrace) ? 15 : nightGrace
    },
    CUSTOM: {
      type: "CUSTOM",
      label: "Custom Hours Schedule (" + formatHhmmTo12h(customStart) + " - " + formatHhmmTo12h(customEnd) + ")",
      startTime: customStart,
      endTime: customEnd,
      graceMins: isNaN(customGrace) ? 15 : customGrace
    }
  };
}

function getAdminPin(ss) {
  const m = getSettingsMap(ss);
  if (m.admin_pin && m.admin_pin !== "") return m.admin_pin;
  return DEFAULT_ADMIN_PIN;
}

function findEmployee(ss, empId) {
  const empSheet = ss.getSheetByName(SHEET_EMPLOYEES);
  if (!empSheet) return null;
  const rows = empSheet.getDataRange().getValues();
  const targetId = String(empId || "").trim().toUpperCase();
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim().toUpperCase();
    if (id === targetId) {
      return {
        rowIndex: i + 1,
        empId: id,
        fullName: String(rows[i][1] || "").trim(),
        department: String(rows[i][2] || "").trim(),
        pin: String(rows[i][3] || "").trim(),
        status: String(rows[i][4] || "ACTIVE").trim().toUpperCase(),
        schedule: String(rows[i][5] || "").trim()
      };
    }
  }
  return null;
}

function formatDateYmd(dateObj, tz) {
  return Utilities.formatDate(dateObj, tz, "yyyy-MM-dd");
}

function formatTime12h(dateObj, tz) {
  return Utilities.formatDate(dateObj, tz, "hh:mm:ss a");
}

function computeShiftCondition(timeIn, timeOut) {
  const hasIn = Boolean(timeIn && String(timeIn).trim() !== "");
  const hasOut = Boolean(timeOut && String(timeOut).trim() !== "");

  if (hasIn && hasOut) {
    return { code: "COMPLETE", label: "Complete (In & Out)" };
  }
  if (hasIn && !hasOut) {
    return { code: "NO_TIMEOUT", label: "With Time In, No Time Out" };
  }
  if (!hasIn && hasOut) {
    return { code: "NO_TIMEIN", label: "No Time In (Out Only)" };
  }
  return { code: "INCOMPLETE", label: "No Time In & No Time Out" };
}

function buildShiftRowsFromRaw(rows, tz, defaultScheduleLabel) {
  // Group raw punches into 1 consolidated shift row per (EmployeeID + ShiftDate)
  // For overnight punches (e.g., early morning TIME OUT before 06:00 AM after a previous day's TIME IN),
  // attach to the previous day's shift if an open shift exists.
  const shiftMap = {};
  const shiftOrder = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const dateStr = r[1] instanceof Date ? formatDateYmd(r[1], tz) : String(r[1] || "").trim();
    const timeStr = r[2] instanceof Date ? formatTime12h(r[2], tz) : String(r[2] || "").trim();
    const empId = String(r[3] || "").trim().toUpperCase();
    const name = String(r[4] || "").trim();
    const punchType = String(r[5] || "").trim().toUpperCase();
    const workMode = String(r[6] || "").trim();
    const gpsCoords = String(r[7] || "").trim();
    const gpsAddress = String(r[8] || "").trim();
    const remarks = String(r[11] || "").trim();
    const schedule = String(r[12] || "").trim() || defaultScheduleLabel;

    if (!empId && !dateStr) continue;

    let shiftDate = dateStr;
    if (punchType === "TIME OUT" && dateStr) {
      const hourMatch = timeStr.match(/^(\d{1,2}):/);
      const isAm = /AM$/i.test(timeStr);
      const hr = hourMatch ? parseInt(hourMatch[1], 10) : 12;
      if (isAm && hr < 6) {
        const parts = dateStr.split("-");
        if (parts.length === 3) {
          const dObj = new Date(Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)));
          dObj.setUTCDate(dObj.getUTCDate() - 1);
          const prevDateStr = dObj.toISOString().slice(0, 10);
          const prevKey = empId + "__" + prevDateStr;
          if (shiftMap[prevKey] && !shiftMap[prevKey].timeOut) {
            shiftDate = prevDateStr;
          }
        }
      }
    }

    const key = empId + "__" + shiftDate;
    if (!shiftMap[key]) {
      shiftMap[key] = {
        date: shiftDate,
        empId: empId,
        name: name,
        schedule: schedule,
        timeIn: "",
        timeOut: "",
        workMode: workMode,
        gpsCoords: gpsCoords,
        gpsAddress: gpsAddress,
        remarksList: []
      };
      shiftOrder.push(key);
    }

    const entry = shiftMap[key];
    if (name && !entry.name) entry.name = name;
    if (schedule) entry.schedule = schedule;
    if (workMode) entry.workMode = workMode;
    if (gpsCoords && gpsCoords !== "Unavailable") entry.gpsCoords = gpsCoords;
    if (gpsAddress) entry.gpsAddress = gpsAddress;
    if (remarks && entry.remarksList.indexOf(remarks) === -1) {
      entry.remarksList.push(remarks);
    }

    if (punchType === "TIME IN") {
      if (!entry.timeIn) entry.timeIn = timeStr;
    } else if (punchType === "TIME OUT") {
      entry.timeOut = timeStr;
    } else if (remarks && entry.remarksList.indexOf(punchType + " (" + timeStr + ")") === -1) {
      // Keep break punches in remarks so table remains strictly 1 row per shift
    }
  }

  return shiftOrder.map(function (key) {
    const s = shiftMap[key];
    const cond = computeShiftCondition(s.timeIn, s.timeOut);
    return {
      date: s.date,
      empId: s.empId,
      name: s.name,
      schedule: s.schedule,
      timeIn: s.timeIn,
      timeOut: s.timeOut,
      shiftStatusCode: cond.code,
      shiftStatus: cond.label,
      workMode: s.workMode,
      gpsCoords: s.gpsCoords,
      gpsAddress: s.gpsAddress,
      remarks: s.remarksList.join(" | ")
    };
  });
}

function doGet(e) {
  try {
    const ss = getTargetSpreadsheet();
    return jsonResponse({
      success: true,
      message: "DTR Apps Script API is active.",
      spreadsheetName: ss.getName()
    });
  } catch (err) {
    return jsonResponse({
      success: false,
      message: err && err.message ? err.message : "Error in doGet"
    });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ success: false, message: "Empty request body." });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = String(payload.action || "").trim();
    const ss = getTargetSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || "Asia/Manila";

    if (action === "getTodayLogs") {
      return handleGetTodayLogs(ss, tz);
    }

    if (action === "recordPunch") {
      return handleRecordPunch(ss, tz, payload);
    }

    if (action === "adminGetLogs") {
      return handleAdminGetLogs(ss, tz, payload);
    }

    if (action === "adminSaveEmployee") {
      return handleAdminSaveEmployee(ss, payload);
    }

    if (action === "adminSaveSchedule") {
      return handleAdminSaveSchedule(ss, payload);
    }

    return jsonResponse({ success: false, message: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse({
      success: false,
      message: err && err.message ? err.message : "Unexpected server error."
    });
  }
}

function handleGetTodayLogs(ss, tz) {
  const logSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logSheet || logSheet.getLastRow() < 2) {
    return jsonResponse({ success: true, logs: [] });
  }

  const schedules = getSchedulesState(ss);
  const defaultSchedLabel = schedules[schedules.activeType] ? schedules[schedules.activeType].label : "Day Shift";
  const now = new Date();
  const todayStr = formatDateYmd(now, tz);
  const rows = logSheet.getDataRange().getValues();
  const allShifts = buildShiftRowsFromRaw(rows, tz, defaultSchedLabel);

  const todayShifts = allShifts.filter(function (s) {
    return s.date === todayStr;
  });

  todayShifts.reverse();
  return jsonResponse({ success: true, logs: todayShifts });
}

function handleRecordPunch(ss, tz, payload) {
  const empId = String(payload.empId || "").trim().toUpperCase();
  const empPin = String(payload.empPin || "").trim();
  const punchType = String(payload.punchType || "").trim().toUpperCase();
  const workMode = String(payload.workMode || "On-Site / Office").trim();
  const remarks = String(payload.remarks || "").trim();

  if (!empId) {
    return jsonResponse({ success: false, message: "Employee ID is required." });
  }
  if (!punchType) {
    return jsonResponse({ success: false, message: "Punch type is required." });
  }

  const loc = payload.location || {};
  const gps = loc.gps || {};

  if (!gps.available || gps.lat == null || gps.lng == null) {
    return jsonResponse({
      success: false,
      message: "Device GPS location is required. Please turn on GPS and allow browser location."
    });
  }

  const emp = findEmployee(ss, empId);
  if (!emp) {
    return jsonResponse({ success: false, message: "Employee ID '" + empId + "' not found." });
  }
  if (emp.status !== "ACTIVE") {
    return jsonResponse({ success: false, message: "Employee '" + empId + "' is not ACTIVE." });
  }
  if (emp.pin !== "" && emp.pin !== empPin) {
    return jsonResponse({ success: false, message: "Invalid 4-digit PIN for " + empId + "." });
  }

  let logSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logSheet) {
    setupDatabase();
    logSheet = ss.getSheetByName(SHEET_LOGS);
  }

  const schedules = getSchedulesState(ss);
  const activeSched = schedules[schedules.activeType] || schedules.DAY;
  const resolvedSchedule = emp.schedule && emp.schedule !== "" ? emp.schedule : activeSched.label;

  const now = new Date();
  const isoStr = now.toISOString();
  const dateStr = formatDateYmd(now, tz);
  const timeStr = formatTime12h(now, tz);

  const accSuffix = gps.accuracy != null ? " (±" + Math.round(Number(gps.accuracy)) + "m)" : "";
  const gpsCoords = Number(gps.lat).toFixed(6) + ", " + Number(gps.lng).toFixed(6) + accSuffix;
  const gpsAddress = String(gps.address || gpsCoords);

  logSheet.appendRow([
    isoStr,
    dateStr,
    timeStr,
    emp.empId,
    emp.fullName,
    punchType,
    workMode,
    gpsCoords,
    gpsAddress,
    "Device GPS Only",
    "Device GPS Only",
    remarks,
    resolvedSchedule
  ]);

  return jsonResponse({
    success: true,
    employeeName: emp.fullName,
    date: dateStr,
    time: timeStr,
    punchType: punchType,
    schedule: resolvedSchedule
  });
}

function handleAdminSaveSchedule(ss, payload) {
  const adminPin = String(payload.adminPin || "").trim();
  const expectedPin = getAdminPin(ss);

  if (!adminPin || adminPin !== expectedPin) {
    return jsonResponse({ success: false, message: "Unauthorized: Invalid Admin PIN." });
  }

  const schedType = String(payload.scheduleType || "DAY").trim().toUpperCase();
  const startTime = String(payload.startTime || "").trim();
  const endTime = String(payload.endTime || "").trim();
  const graceMins = parseInt(payload.graceMins, 10);

  if (["DAY", "NIGHT", "CUSTOM"].indexOf(schedType) === -1) {
    return jsonResponse({ success: false, message: "Invalid schedule type." });
  }
  if (!startTime || !endTime) {
    return jsonResponse({ success: false, message: "Start Time and End Time are required." });
  }

  const prefix = schedType === "NIGHT" ? "sched_night" : schedType === "CUSTOM" ? "sched_custom" : "sched_day";
  setSettingValue(ss, "active_schedule_type", schedType);
  setSettingValue(ss, prefix + "_start", startTime);
  setSettingValue(ss, prefix + "_end", endTime);
  setSettingValue(ss, prefix + "_grace", String(isNaN(graceMins) ? 15 : graceMins));

  const updatedSchedules = getSchedulesState(ss);
  return jsonResponse({
    success: true,
    message: "Saved " + updatedSchedules[schedType].label + ".",
    schedules: updatedSchedules
  });
}

function handleAdminGetLogs(ss, tz, payload) {
  const adminPin = String(payload.adminPin || "").trim();
  const expectedPin = getAdminPin(ss);

  if (!adminPin || adminPin !== expectedPin) {
    return jsonResponse({ success: false, message: "Invalid Admin PIN." });
  }

  const schedules = getSchedulesState(ss);
  const defaultSchedLabel = schedules[schedules.activeType] ? schedules[schedules.activeType].label : "Day Shift";
  const logSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logSheet || logSheet.getLastRow() < 2) {
    return jsonResponse({ success: true, logs: [], schedules: schedules });
  }

  let dateFrom = String(payload.dateFrom || payload.date || "").trim();
  let dateTo = String(payload.dateTo || payload.date || "").trim();

  if (dateFrom && !payload.dateTo && !payload.date) {
    dateTo = "";
  }

  if (dateFrom && dateTo && dateFrom > dateTo) {
    const tmp = dateFrom;
    dateFrom = dateTo;
    dateTo = tmp;
  }

  const userScope = String(payload.userScope || "ALL").trim().toUpperCase();
  const filterQuery = userScope === "ALL" ? "" : String(payload.query || "").trim().toLowerCase();
  const shiftStatusFilter = String(payload.shiftStatus || "ALL").trim().toUpperCase();

  const rows = logSheet.getDataRange().getValues();
  const shiftRows = buildShiftRowsFromRaw(rows, tz, defaultSchedLabel);
  const filtered = [];

  for (let i = 0; i < shiftRows.length; i++) {
    const s = shiftRows[i];

    if (dateFrom && s.date < dateFrom) continue;
    if (dateTo && s.date > dateTo) continue;

    if (shiftStatusFilter !== "ALL" && s.shiftStatusCode !== shiftStatusFilter) {
      continue;
    }

    if (filterQuery) {
      const hay = (s.empId + " " + s.name + " " + s.schedule + " " + s.workMode + " " + s.shiftStatus).toLowerCase();
      if (hay.indexOf(filterQuery) === -1) continue;
    }

    filtered.push(s);
  }

  filtered.reverse();
  return jsonResponse({ success: true, logs: filtered, schedules: schedules });
}

function handleAdminSaveEmployee(ss, payload) {
  const adminPin = String(payload.adminPin || "").trim();
  const expectedPin = getAdminPin(ss);

  if (!adminPin || adminPin !== expectedPin) {
    return jsonResponse({ success: false, message: "Unauthorized: Invalid Admin PIN." });
  }

  const empId = String(payload.empId || "").trim().toUpperCase();
  const fullName = String(payload.name || "").trim();
  const department = String(payload.department || "").trim();
  const pin = String(payload.pin || "").trim();
  const schedules = getSchedulesState(ss);
  const schedType = String(payload.scheduleType || schedules.activeType || "DAY").trim().toUpperCase();
  const defaultSchedObj = schedules[schedType] || schedules.DAY;
  const scheduleLabel = String(payload.schedule || "").trim() || defaultSchedObj.label;

  if (!empId || !fullName) {
    return jsonResponse({ success: false, message: "Employee ID and Full Name are required." });
  }

  let empSheet = ss.getSheetByName(SHEET_EMPLOYEES);
  if (!empSheet) {
    setupDatabase();
    empSheet = ss.getSheetByName(SHEET_EMPLOYEES);
  }

  const existing = findEmployee(ss, empId);
  if (existing) {
    empSheet.getRange(existing.rowIndex, 1, 1, 6).setValues([
      [empId, fullName, department, pin, "ACTIVE", scheduleLabel]
    ]);
    return jsonResponse({ success: true, message: "Updated employee " + empId + " (" + fullName + ") [" + scheduleLabel + "]." });
  } else {
    empSheet.appendRow([empId, fullName, department, pin, "ACTIVE", scheduleLabel]);
    return jsonResponse({ success: true, message: "Added new employee " + empId + " (" + fullName + ") [" + scheduleLabel + "]." });
  }
}
