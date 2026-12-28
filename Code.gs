/**
 * Radhanath IASE, Kataka
 * Annual Athletic Meet 2027 & Indoor Games (Session 2026-2027)
 * Google Apps Script Backend + Admin Dashboard + Live Controls
 * -----------------------------------------------------------
 * Notice No: 2040 | Dated: 21.12.2026
 * Vercel (doPost) + Google Sites (doGet) Ready
 */

const CONFIG = {
  REG_SHEET: 'Registrations',
  DASH_SHEET: 'Dashboard',
  CTRL_SHEET: 'Admin_Control',
  EVENT_SHEET: 'Event_Wise_List',
  REG_PREFIX: 'RNIASE-2027-',
  DEFAULT_MAX_OUTDOOR: 4,
  DEFAULT_MAX_INDOOR: 4,
  DEFAULT_DEADLINE: '2027-01-05 23:59',
  DEFAULT_ADMIN_PIN: '2027'
};

const OUTDOOR_EVENTS = [
  { name: '100 mtr. Run', gender: 'Both' },
  { name: '200 mtr. Run', gender: 'Both' },
  { name: '400 mtr run', gender: 'Both' },
  { name: '800 mtr run', gender: 'Men' },
  { name: 'Long Jump', gender: 'Both' },
  { name: 'High Jump', gender: 'Both' },
  { name: 'Standing Broad Jump', gender: 'Both' },
  { name: 'Throwing Discus', gender: 'Both' },
  { name: 'Throwing Javelin', gender: 'Both' },
  { name: 'Putting the Shot', gender: 'Both' },
  { name: 'Overhead Throw', gender: 'Both' },
  { name: 'Spoon Marble', gender: 'Both' },
  { name: 'Musical Chair', gender: 'Women' }
];

const INDOOR_EVENTS = [
  'Carom Single',
  'Carom Double',
  'Carom Mix Double',
  'Chess',
  'Badminton : Single',
  'Badminton : Double',
  'Skipping'
];

const DOUBLES_EVENTS = [
  'Carom Double',
  'Carom Mix Double',
  'Badminton : Double'
];

const HEADERS = [
  'Timestamp',
  'Registration ID',
  'Full Name',
  'Roll Number',
  'Gender',
  'Course / Class',
  'Year / Semester',
  'Mobile Number',
  'Outdoor Events (Max 4)',
  'Outdoor Count',
  'Indoor Events (Max 4)',
  'Indoor Count',
  'Partner Details (Doubles)',
  'Declaration Accepted'
];

/**
 * Custom Admin Menu inside Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Athletic Meet Admin')
    .addItem('0. Refresh FULL Workbook (Dashboard + All Sheets + Theme)', 'refreshEverything')
    .addSeparator()
    .addItem('1. Build / Refresh Dashboard Only', 'setupAll')
    .addItem('2. Generate All Organized Lists (+ Sport Wise Data)', 'generateAllOrganizedSheets')
    .addSeparator()
    .addItem('Toggle Registration (OPEN / CLOSED)', 'toggleRegistration')
    .addItem('Format Registrations Sheet (Fit Columns)', 'formatRegistrationsSheet')
    .addItem('Remove Duplicate Rows (Keep Latest)', 'removeDuplicateRows')
    .addToUi();
}

/**
 * Finds and removes duplicate rows in Registrations (by Roll No or Mobile No),
 * keeping the most recent (bottom-most) submission.
 */
function removeDuplicateRows() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!sheet || sheet.getLastRow() <= 1) {
    ui.alert('No registration rows to check.');
    return;
  }

  const lastRow = sheet.getLastRow();
  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const seenRoll = new Set();
  const seenPhone = new Set();
  const toDelete = []; // 1-based sheet row numbers

  // Walk from bottom (latest) to top (oldest) so we keep the latest entry
  for (let i = rows.length - 1; i >= 0; i--) {
    const roll = String(rows[i][3] || '').trim().toUpperCase();
    const crs = String(rows[i][5] || '').trim();
    const yr = String(rows[i][6] || '').trim();
    const rollKey = roll ? (crs + '|' + yr + '|' + roll) : '';
    const phone = String(rows[i][7] || '').replace(/\D/g, '');
    const isDupRoll = rollKey && seenRoll.has(rollKey);
    const isDupPhone = phone && seenPhone.has(phone);
    if (isDupRoll || isDupPhone) {
      toDelete.push(i + 2);
    } else {
      if (rollKey) seenRoll.add(rollKey);
      if (phone) seenPhone.add(phone);
    }
  }

  if (toDelete.length === 0) {
    ui.alert('No duplicates found! All registrations are unique.');
    return;
  }

  const confirm = ui.alert(
    'Remove Duplicates',
    'Found ' + toDelete.length + ' older duplicate row(s) (matching Roll No or Mobile No).\n\nDelete them and keep only the latest entry?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // toDelete is already sorted descending (bottom -> top)
  toDelete.forEach(r => sheet.deleteRow(r));
  formatRegistrationsSheet();
  ui.alert('Done! Removed ' + toDelete.length + ' duplicate row(s). Run "0. Refresh FULL Workbook" to update summary tabs.');
}

/**
 * One-click: builds Dashboard (first tab), formats Registrations, and builds ALL organized tabs
 */
function refreshEverything() {
  setupAll();
  formatRegistrationsSheet();
  generateAllOrganizedSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName(CONFIG.DASH_SHEET);
  if (dash) {
    ss.setActiveSheet(dash);
    ss.moveActiveSheet(1);
  }
}

/**
 * Run once from Apps Script editor (or Admin Menu) to build everything
 */
function setupAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = setupSheet();
  const ctrl = setupAdminControl();
  const dash = setupDashboard();
  reg.setTabColor('#1d4ed8');
  ctrl.setTabColor('#d97706');
  dash.setTabColor('#1e40af');
  ss.setActiveSheet(dash);
  ss.moveActiveSheet(1);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'adminReport') {
    const result = getAdminReportData(String(e.parameter.pin || ''));
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.action === 'lookup') {
    const result = lookupRegistration(String(e.parameter.regId || ''), String(e.parameter.phone || ''));
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Radhanath IASE — Annual Athletic Meet 2027')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Handles POST requests from Vercel / external static hosting (CORS-safe)
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    let result;
    if (payload && payload.action === 'adminReport') {
      result = getAdminReportData(String(payload.pin || ''));
    } else if (payload && payload.action === 'lookup') {
      result = lookupRegistration(String(payload.regId || ''), String(payload.phone || ''));
    } else if (payload && payload.action === 'update') {
      result = updateForm(payload);
    } else if (payload && payload.action === 'resetAll') {
      result = resetAllRegistrations(String(payload.pin || ''), String(payload.confirmWord || ''));
    } else if (payload && payload.action === 'deleteEntry') {
      result = deleteSingleRegistration(String(payload.pin || ''), String(payload.regId || ''));
    } else {
      result = submitForm(payload);
    }
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: 'Invalid request: ' + err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Clears all registration data rows (keeps headers & formatting intact).
 * Double-verified server-side: requires Admin PIN + exact word "RESET".
 */
function resetAllRegistrations(pin, confirmWord) {
  const expectedPin = String(CONFIG.DEFAULT_ADMIN_PIN || '2027').trim();
  if (String(pin || '').trim() !== expectedPin) {
    return { success: false, message: 'Invalid Admin PIN.' };
  }
  if (String(confirmWord || '').trim().toUpperCase() !== 'RESET') {
    return { success: false, message: 'Type RESET to confirm.' };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.REG_SHEET);
    if (!sheet) return { success: true, cleared: 0 };
    const lastRow = sheet.getLastRow();
    const count = Math.max(0, lastRow - 1);
    if (count > 0) {
      sheet.deleteRows(2, count);
    }
    return { success: true, cleared: count, message: count + ' registration(s) cleared successfully.' };
  } catch (err) {
    return { success: false, message: 'Reset failed: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes a single registration row by Reg ID (Admin PIN required).
 */
function deleteSingleRegistration(pin, regId) {
  const expectedPin = String(CONFIG.DEFAULT_ADMIN_PIN || '2027').trim();
  if (String(pin || '').trim() !== expectedPin) {
    return { success: false, message: 'Invalid Admin PIN.' };
  }
  const targetId = String(regId || '').trim().toUpperCase();
  if (!targetId) return { success: false, message: 'Missing Registration ID.' };

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.REG_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: false, message: 'Registration not found.' };
    }
    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(2, 2, lastRow - 1, 2).getValues(); // Reg ID, Full Name
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0] || '').trim().toUpperCase() === targetId) {
        const name = String(data[i][1] || '');
        sheet.deleteRow(i + 2);
        return { success: true, message: 'Removed ' + targetId + (name ? ' (' + name + ')' : '') };
      }
    }
    return { success: false, message: 'Registration ID "' + targetId + '" not found.' };
  } catch (err) {
    return { success: false, message: 'Delete failed: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Looks up a student's own registration using Reg ID + Registered Mobile Number
 */
function lookupRegistration(regId, phone) {
  const ctrl = getControlSettings();
  if (ctrl.status !== 'OPEN') {
    return { success: false, message: 'Editing is closed. ' + ctrl.closedMsg };
  }
  if (ctrl.enforceDeadline) {
    const parsed = new Date(ctrl.deadline.replace(' ', 'T') + ':00+05:30');
    if (!isNaN(parsed.getTime()) && Date.now() > parsed.getTime()) {
      return { success: false, message: 'Editing closed! Last date was ' + ctrl.deadline + ' IST.' };
    }
  }

  const targetId = String(regId || '').trim().toUpperCase();
  const targetPhone = String(phone || '').replace(/\D/g, '');
  if (!targetId) return { success: false, message: 'Please enter your Registration ID (e.g. RNIASE-2027-0001).' };
  if (!/^[6-9]\d{9}$/.test(targetPhone)) return { success: false, message: 'Please enter your registered 10-digit mobile number.' };

  const sheet = setupSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, message: 'No registration found with that ID.' };

  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const rowId = String(r[1] || '').trim().toUpperCase();
    const rowPhone = String(r[7] || '').replace(/\D/g, '');
    if (rowId === targetId && rowPhone === targetPhone) {
      const outRaw = String(r[8] || '').trim();
      const inRaw = String(r[10] || '').trim();
      return {
        success: true,
        regId: rowId,
        data: {
          fullName: String(r[2] || ''),
          rollNo: String(r[3] || ''),
          gender: String(r[4] || ''),
          course: String(r[5] || ''),
          year: String(r[6] || ''),
          phone: rowPhone,
          outdoorEvents: (outRaw && outRaw !== 'None') ? outRaw.split(',').map(s => s.trim()).filter(Boolean) : [],
          indoorEvents: (inRaw && inRaw !== 'None') ? inRaw.split(',').map(s => s.trim()).filter(Boolean) : [],
          partnerDetails: (String(r[12] || '') === 'N/A') ? '' : String(r[12] || '')
        }
      };
    }
  }
  return { success: false, message: 'Registration ID and Mobile Number do not match. Please double-check.' };
}

/**
 * Updates an existing student registration in place (verified by Reg ID + original Mobile)
 */
function updateForm(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ctrl = getControlSettings();

    if (ctrl.status !== 'OPEN') {
      return { success: false, message: 'Editing is closed. ' + ctrl.closedMsg };
    }
    if (ctrl.enforceDeadline) {
      const parsed = new Date(ctrl.deadline.replace(' ', 'T') + ':00+05:30');
      if (!isNaN(parsed.getTime()) && Date.now() > parsed.getTime()) {
        return { success: false, message: 'Editing closed! Last date was ' + ctrl.deadline + ' IST.' };
      }
    }

    const regId = String(payload.regId || '').trim().toUpperCase();
    const originalPhone = String(payload.originalPhone || '').replace(/\D/g, '');
    const fullName = String(payload.fullName || '').trim();
    const rollNo = String(payload.rollNo || '').trim().toUpperCase();
    const gender = String(payload.gender || '').trim();
    const course = String(payload.course || '').trim();
    const year = String(payload.year || '').trim();
    const phone = String(payload.phone || '').replace(/\D/g, '');
    const outdoorEvents = Array.isArray(payload.outdoorEvents) ? payload.outdoorEvents : [];
    const indoorEvents = Array.isArray(payload.indoorEvents) ? payload.indoorEvents : [];
    const partnerDetails = String(payload.partnerDetails || '').trim();
    const declaration = Boolean(payload.declaration);

    if (!regId || !/^[6-9]\d{9}$/.test(originalPhone)) {
      return { success: false, message: 'Invalid edit session. Please load your form again.' };
    }
    if (!fullName || !rollNo || !gender || !course || !year) {
      return { success: false, message: 'Please fill in all required student details.' };
    }
    const nameErr = validateRealNameServer(fullName);
    if (nameErr) {
      return { success: false, message: nameErr };
    }
    if (gender !== 'Men' && gender !== 'Women') {
      return { success: false, message: 'Please select a valid gender (Men or Women).' };
    }
    if (!/^[6-9]\d{9}$/.test(phone)) {
      return { success: false, message: 'Please enter a valid 10-digit mobile number.' };
    }
    if (outdoorEvents.length === 0 && indoorEvents.length === 0) {
      return { success: false, message: 'Please select at least 1 event (Outdoor or Indoor).' };
    }
    if (outdoorEvents.length > ctrl.maxOutdoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxOutdoor + ' Outdoor events allowed.' };
    }
    if (indoorEvents.length > ctrl.maxIndoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxIndoor + ' Indoor games allowed.' };
    }
    if (gender === 'Men' && outdoorEvents.indexOf('Musical Chair') !== -1) {
      return { success: false, message: 'Musical Chair is only for Women.' };
    }
    if (gender === 'Women' && outdoorEvents.indexOf('800 mtr run') !== -1) {
      return { success: false, message: '800 mtr run is only for Men.' };
    }
    const hasDoubles = indoorEvents.some(ev => DOUBLES_EVENTS.indexOf(ev) !== -1);
    if (hasDoubles && !partnerDetails) {
      return { success: false, message: 'Please enter Partner Name & Roll No for selected Double / Mix Double event(s).' };
    }
    if (!declaration) {
      return { success: false, message: 'Please accept the declaration before saving.' };
    }

    const sheet = setupSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, message: 'Registration record not found.' };

    const allRows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    let targetIdx = -1;
    for (let i = 0; i < allRows.length; i++) {
      const rId = String(allRows[i][1] || '').trim().toUpperCase();
      const rPh = String(allRows[i][7] || '').replace(/\D/g, '');
      if (rId === regId && rPh === originalPhone) {
        targetIdx = i;
        break;
      }
    }
    if (targetIdx === -1) {
      return { success: false, message: 'Registration ID & Mobile verification failed.' };
    }

    // Check duplicates excluding own row (Roll No is unique per Course + Year)
    if (ctrl.blockDupRoll || ctrl.blockDupPhone) {
      for (let i = 0; i < allRows.length; i++) {
        if (i === targetIdx) continue;
        const eRoll = String(allRows[i][3] || '').trim().toUpperCase();
        const eCourse = String(allRows[i][5] || '').trim();
        const eYear = String(allRows[i][6] || '').trim();
        const ePhone = String(allRows[i][7] || '').replace(/\D/g, '');
        if (ctrl.blockDupRoll && eRoll === rollNo && eCourse === course && eYear === year) {
          return { success: false, message: 'Roll Number "' + rollNo + '" is already used in ' + course + ' (' + year + ').' };
        }
        if (ctrl.blockDupPhone && ePhone === phone) {
          return { success: false, message: 'Mobile Number "' + phone + '" is already used by another student.' };
        }
      }
    }

    const rowNum = targetIdx + 2;
    const now = new Date();
    const updatedRow = [
      now,
      regId,
      fullName,
      rollNo,
      gender,
      course,
      year,
      "'" + phone,
      outdoorEvents.length ? outdoorEvents.join(', ') : 'None',
      outdoorEvents.length,
      indoorEvents.length ? indoorEvents.join(', ') : 'None',
      indoorEvents.length,
      hasDoubles ? partnerDetails : 'N/A',
      'Yes'
    ];
    sheet.getRange(rowNum, 1, 1, HEADERS.length).setValues([updatedRow]);
    styleRegistrationRow(sheet, rowNum, gender);

    const ts = Utilities.formatDate(now, 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a') + ' IST';
    return {
      success: true,
      updated: true,
      regId: regId,
      timestamp: ts + ' (Updated)',
      summary: { fullName, rollNo, gender, course, year, phone, outdoorEvents, indoorEvents, partnerDetails: hasDoubles ? partnerDetails : '' }
    };
  } catch (err) {
    return { success: false, message: 'Update failed: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns live structured JSON for admin.html (PIN-protected)
 */
function getAdminReportData(pin) {
  const expectedPin = String(CONFIG.DEFAULT_ADMIN_PIN || '2027').trim();
  if (String(pin || '').trim() !== expectedPin) {
    return { success: false, unauthorized: true, message: 'Invalid Admin PIN.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = setupSheet();
  const ctrl = getControlSettings();
  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues() : [];

  const totalStudents = rows.length;
  const boysRows = rows.filter(r => String(r[4]).trim() === 'Men');
  const girlsRows = rows.filter(r => String(r[4]).trim() === 'Women');
  const totalOutSlots = rows.reduce((s, r) => s + (Number(r[9]) || 0), 0);
  const totalInSlots = rows.reduce((s, r) => s + (Number(r[11]) || 0), 0);

  const buildGenderReport = (list, genderLabel) => {
    const sorted = list.slice().sort((a, b) => {
      const ka = `${a[5]}|${a[6]}|${String(a[3]).toUpperCase()}`;
      const kb = `${b[5]}|${b[6]}|${String(b[3]).toUpperCase()}`;
      return ka.localeCompare(kb);
    });
    const total = sorted.length;
    const bed = sorted.filter(r => String(r[5]) === 'B.Ed.').length;
    const med = sorted.filter(r => String(r[5]) === 'M.Ed.').length;
    const outSlots = sorted.reduce((s, r) => s + (Number(r[9]) || 0), 0);
    const inSlots = sorted.reduce((s, r) => s + (Number(r[11]) || 0), 0);

    const cyGroups = [
      ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
      ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
      ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
      ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
    ];
    const cyBreakdown = cyGroups.map(([label, crs, yr]) => {
      const grp = sorted.filter(r => String(r[5]) === crs && String(r[6]) === yr);
      const o = grp.reduce((s, r) => s + (Number(r[9]) || 0), 0);
      const i = grp.reduce((s, r) => s + (Number(r[11]) || 0), 0);
      const t = o + i;
      return { label, count: grp.length, outSlots: o, inSlots: i, totalSlots: t, avg: grp.length ? Number((t / grp.length).toFixed(1)) : 0 };
    });

    const eligibleOut = OUTDOOR_EVENTS.filter(ev => ev.gender === 'Both' || ev.gender === genderLabel).map(ev => ev.name);
    const games = eligibleOut.map(n => ({ type: 'Outdoor', name: n, col: 8 }))
      .concat(INDOOR_EVENTS.map(n => ({ type: 'Indoor', name: n, col: 10 })));

    const gameStats = games.map(g => {
      const matches = sorted.filter(r => {
        const s = String(r[g.col] || '');
        return s && s !== 'None' && s.indexOf(g.name) !== -1;
      });
      return {
        type: g.type,
        name: g.name,
        b1: matches.filter(r => r[5] === 'B.Ed.' && r[6] === '1st Year').length,
        b2: matches.filter(r => r[5] === 'B.Ed.' && r[6] === '2nd Year').length,
        m1: matches.filter(r => r[5] === 'M.Ed.' && r[6] === '1st Year').length,
        m2: matches.filter(r => r[5] === 'M.Ed.' && r[6] === '2nd Year').length,
        total: matches.length,
        pct: total ? Number(((matches.length / total) * 100).toFixed(1)) : 0
      };
    });

    const students = sorted.map(r => {
      const oCount = Number(r[9]) || 0;
      const iCount = Number(r[11]) || 0;
      const ticks = games.map(g => {
        const s = String(r[g.col] || '');
        return (s && s !== 'None' && s.indexOf(g.name) !== -1) ? 1 : 0;
      });
      return {
        regId: String(r[1] || ''),
        name: String(r[2] || ''),
        rollNo: String(r[3] || ''),
        course: String(r[5] || ''),
        year: String(r[6] || ''),
        mobile: String(r[7] || ''),
        outCount: oCount,
        inCount: iCount,
        totalCount: oCount + iCount,
        outdoorEvents: String(r[8] || ''),
        indoorEvents: String(r[10] || ''),
        partnerDetails: String(r[12] || ''),
        ticks: ticks
      };
    });

    return {
      total, bed, med, outSlots, inSlots,
      totalEntries: outSlots + inSlots,
      avg: total ? Number(((outSlots + inSlots) / total).toFixed(1)) : 0,
      cyBreakdown,
      gameNames: games.map(g => g.name),
      gameTypes: games.map(g => g.type),
      gameStats,
      students
    };
  };

  // Overview Course x Year x Gender Matrix
  const overviewMatrix = [
    ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
    ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
    ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
    ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
  ].map(([label, crs, yr]) => {
    const grp = rows.filter(r => String(r[5]) === crs && String(r[6]) === yr);
    const men = grp.filter(r => String(r[4]).trim() === 'Men').length;
    const women = grp.filter(r => String(r[4]).trim() === 'Women').length;
    const out = grp.reduce((s, r) => s + (Number(r[9]) || 0), 0);
    const inn = grp.reduce((s, r) => s + (Number(r[11]) || 0), 0);
    return { label, men, women, total: grp.length, outSlots: out, inSlots: inn };
  });

  // Doubles pairs
  const doubles = [];
  rows.forEach(r => {
    const inStr = String(r[10] || '');
    if (!inStr || inStr === 'None') return;
    DOUBLES_EVENTS.forEach(ev => {
      if (inStr.indexOf(ev) !== -1) {
        doubles.push({
          event: ev,
          regId: String(r[1] || ''),
          name: String(r[2] || ''),
          rollNo: String(r[3] || ''),
          gender: String(r[4] || ''),
          course: String(r[5] || ''),
          year: String(r[6] || ''),
          mobile: String(r[7] || ''),
          partner: extractPartner(r[12], ev)
        });
      }
    });
  });

  // Event-wise overview counts
  const outdoorOverview = OUTDOOR_EVENTS.map(ev => {
    const m = rows.filter(r => String(r[4]).trim() === 'Men' && String(r[8] || '').indexOf(ev.name) !== -1).length;
    const w = rows.filter(r => String(r[4]).trim() === 'Women' && String(r[8] || '').indexOf(ev.name) !== -1).length;
    return { name: ev.name, genderRule: ev.gender, men: m, women: w, total: m + w };
  });
  const indoorOverview = INDOOR_EVENTS.map(name => {
    const m = rows.filter(r => String(r[4]).trim() === 'Men' && String(r[10] || '').indexOf(name) !== -1).length;
    const w = rows.filter(r => String(r[4]).trim() === 'Women' && String(r[10] || '').indexOf(name) !== -1).length;
    return { name, men: m, women: w, total: m + w };
  });

  // Daily registration trend
  const trendMap = {};
  rows.forEach(r => {
    let dt = r[0];
    let key = 'Unknown';
    if (dt instanceof Date && !isNaN(dt.getTime())) {
      key = Utilities.formatDate(dt, 'Asia/Kolkata', 'yyyy-MM-dd');
    } else if (dt) {
      const parsed = new Date(dt);
      if (!isNaN(parsed.getTime())) key = Utilities.formatDate(parsed, 'Asia/Kolkata', 'yyyy-MM-dd');
    }
    if (!trendMap[key]) trendMap[key] = { date: key, boys: 0, girls: 0, total: 0 };
    if (String(r[4]).trim() === 'Men') trendMap[key].boys++;
    else if (String(r[4]).trim() === 'Women') trendMap[key].girls++;
    trendMap[key].total++;
  });
  const dailyTrend = Object.keys(trendMap).sort().map(k => trendMap[k]);

  // Slot distribution (total games per student)
  const slotDist = { '1–2 Games': 0, '3–4 Games': 0, '5–6 Games': 0, '7–8 Games': 0 };
  rows.forEach(r => {
    const t = (Number(r[9]) || 0) + (Number(r[11]) || 0);
    if (t <= 2) slotDist['1–2 Games']++;
    else if (t <= 4) slotDist['3–4 Games']++;
    else if (t <= 6) slotDist['5–6 Games']++;
    else slotDist['7–8 Games']++;
  });

  // Actionable alerts
  const missingPartnerCount = doubles.filter(d => !d.partner || d.partner === 'N/A').length;
  const heatsEvents = outdoorOverview
    .filter(e => e.men >= 8 || e.women >= 8)
    .map(e => ({ name: e.name, men: e.men, women: e.women, total: e.total }));

  return {
    success: true,
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a') + ' IST',
    deadline: ctrl.deadline,
    summary: {
      totalStudents,
      boys: boysRows.length,
      girls: girlsRows.length,
      outSlots: totalOutSlots,
      inSlots: totalInSlots,
      totalEntries: totalOutSlots + totalInSlots,
      avgEvents: totalStudents ? Number(((totalOutSlots + totalInSlots) / totalStudents).toFixed(1)) : 0,
      doublesCount: doubles.length,
      status: ctrl.status
    },
    overviewMatrix,
    outdoorOverview,
    indoorOverview,
    dailyTrend,
    slotDist,
    alerts: { missingPartnerCount, heatsEvents },
    boys: buildGenderReport(boysRows, 'Men'),
    girls: buildGenderReport(girlsRows, 'Women'),
    doubles
  };
}

/**
 * Creates & formats the Registrations tab
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.REG_SHEET);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  formatRegistrationsSheet();
  return sheet;
}

function styleRegistrationRow(sheet, r, gender) {
  const isAlt = r % 2 === 1;
  const rowBg = isAlt ? '#f8fafc' : '#ffffff';
  const rowRange = sheet.getRange(r, 1, 1, HEADERS.length);
  rowRange
    .setFontFamily('Arial')
    .setFontSize(9.5)
    .setBackground(rowBg)
    .setFontColor('#0f172a')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(r, 30);

  // Clean alignments & formats
  sheet.getRange(r, 1).setNumberFormat('dd-mmm-yyyy hh:mm AM/PM').setHorizontalAlignment('center').setFontColor('#475569');
  sheet.getRange(r, 2).setFontWeight('bold').setHorizontalAlignment('center').setFontColor('#1e3a8a'); // Reg ID
  sheet.getRange(r, 3).setHorizontalAlignment('left').setFontWeight('bold'); // Name
  sheet.getRange(r, 4).setFontWeight('bold').setHorizontalAlignment('center'); // Roll No

  // Soft badge tint for Gender
  const gCell = sheet.getRange(r, 5).setHorizontalAlignment('center').setFontWeight('bold');
  if (gender === 'Men') {
    gCell.setBackground('#eff6ff').setFontColor('#1d4ed8');
  } else if (gender === 'Women') {
    gCell.setBackground('#fff1f2').setFontColor('#be123c');
  }

  sheet.getRange(r, 6, 1, 3).setHorizontalAlignment('center'); // Course, Year, Mobile
  sheet.getRange(r, 8).setNumberFormat('@'); // Keep Mobile as clean plain text
  sheet.getRange(r, 9).setWrap(true).setHorizontalAlignment('left'); // Outdoor Events
  sheet.getRange(r, 10).setHorizontalAlignment('center').setFontWeight('bold').setBackground('#fff7ed').setFontColor('#c2410c'); // Outdoor Count
  sheet.getRange(r, 11).setWrap(true).setHorizontalAlignment('left'); // Indoor Events
  sheet.getRange(r, 12).setHorizontalAlignment('center').setFontWeight('bold').setBackground('#f0fdfa').setFontColor('#0f766e'); // Indoor Count
  sheet.getRange(r, 13).setWrap(true).setHorizontalAlignment('left'); // Partner Details
  sheet.getRange(r, 14).setHorizontalAlignment('center').setFontWeight('bold').setBackground('#ecfdf5').setFontColor('#047857'); // Declaration
}

function formatRegistrationsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();

  // Official RNIASE Navy Header with wrap (no clipping behind filter arrows)
  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  headerRange
    .setFontWeight('bold')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setBackground('#1e40af')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setBorder(true, true, true, true, true, true, '#1e3a8a', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(1, 46);
  sheet.setFrozenRows(1);

  if (lastRow > 1) {
    const genders = sheet.getRange(2, 5, lastRow - 1, 1).getValues();
    for (let i = 0; i < genders.length; i++) {
      styleRegistrationRow(sheet, 2 + i, String(genders[i][0] || '').trim());
    }
    sheet.setRowHeights(2, lastRow - 1, 38);
  }

  // Recreate filter cleanly across all rows
  const existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  sheet.getRange(1, 1, Math.max(lastRow, 2), HEADERS.length).createFilter();

  // Generous column widths so header text + filter icon fit cleanly
  const widths = [165, 160, 190, 130, 105, 140, 145, 145, 270, 135, 250, 130, 245, 165];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

/**
 * Live Admin Control tab (no code edits needed!)
 */
function setupAdminControl() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ctrl = ss.getSheetByName(CONFIG.CTRL_SHEET);
  if (!ctrl) {
    ctrl = ss.insertSheet(CONFIG.CTRL_SHEET);
  }
  if (ctrl.getLastRow() === 0) {
    ctrl.getRange('A1:C1').merge().setValue('ADMIN CONTROL PANEL — Annual Athletic Meet 2027')
      .setBackground('#1e40af').setFontColor('#ffffff').setFontWeight('bold').setFontSize(12)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    ctrl.setRowHeight(1, 36);

    ctrl.getRange('A2:C2').setValues([['Setting', 'Value (Edit Here)', 'Description']])
      .setBackground('#f4f4f5').setFontWeight('bold').setFontSize(10);

    const rows = [
      ['Registration Status', 'OPEN', 'Use OPEN or CLOSED (blocks new form submissions instantly)'],
      ['Deadline (YYYY-MM-DD HH:MM)', CONFIG.DEFAULT_DEADLINE, 'Auto-closes registration after this IST date & time'],
      ['Enforce Deadline', 'YES', 'YES or NO'],
      ['Max Outdoor Events', CONFIG.DEFAULT_MAX_OUTDOOR, 'Maximum Track & Field events allowed per student'],
      ['Max Indoor Events', CONFIG.DEFAULT_MAX_INDOOR, 'Maximum Indoor Games allowed per student'],
      ['Block Duplicate Roll No', 'YES', 'YES or NO'],
      ['Block Duplicate Mobile', 'NO', 'YES or NO'],
      ['Closed Message', 'Registration is currently closed by Athletic Society, Radhanath IASE.', 'Shown to students if closed']
    ];
    ctrl.getRange(3, 1, rows.length, 3).setValues(rows).setFontSize(10);

    // Dropdown validations for admin convenience
    const statusRule = SpreadsheetApp.newDataValidation().requireValueInList(['OPEN', 'CLOSED'], true).build();
    const yesNoRule = SpreadsheetApp.newDataValidation().requireValueInList(['YES', 'NO'], true).build();
    ctrl.getRange('B3').setDataValidation(statusRule).setBackground('#ecfdf5').setFontWeight('bold').setFontColor('#065f46');
    ctrl.getRange('B5').setDataValidation(yesNoRule);
    ctrl.getRange('B8').setDataValidation(yesNoRule);
    ctrl.getRange('B9').setDataValidation(yesNoRule);
    ctrl.getRange('B4').setBackground('#fffbeb');
    ctrl.getRange('B6:B7').setBackground('#eff6ff').setHorizontalAlignment('center');
    ctrl.getRange('B10').setWrap(true);

    ctrl.setColumnWidth(1, 230);
    ctrl.setColumnWidth(2, 230);
    ctrl.setColumnWidth(3, 390);
    ctrl.setRowHeights(3, rows.length, 28);
    ctrl.getRange('A2:C10').setBorder(true, true, true, true, true, true, '#e4e4e7', SpreadsheetApp.BorderStyle.SOLID);
  }
  return ctrl;
}

function getControlSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ctrl = ss.getSheetByName(CONFIG.CTRL_SHEET);
  if (!ctrl || ctrl.getLastRow() < 10) {
    return {
      status: 'OPEN',
      deadline: CONFIG.DEFAULT_DEADLINE,
      enforceDeadline: true,
      maxOutdoor: CONFIG.DEFAULT_MAX_OUTDOOR,
      maxIndoor: CONFIG.DEFAULT_MAX_INDOOR,
      blockDupRoll: true,
      blockDupPhone: false,
      closedMsg: 'Registration is currently closed.'
    };
  }
  const vals = ctrl.getRange('B3:B10').getDisplayValues().map(r => String(r[0] || '').trim());
  return {
    status: (vals[0] || 'OPEN').toUpperCase(),
    deadline: vals[1] || CONFIG.DEFAULT_DEADLINE,
    enforceDeadline: (vals[2] || 'YES').toUpperCase() === 'YES',
    maxOutdoor: parseInt(vals[3], 10) || CONFIG.DEFAULT_MAX_OUTDOOR,
    maxIndoor: parseInt(vals[4], 10) || CONFIG.DEFAULT_MAX_INDOOR,
    blockDupRoll: (vals[5] || 'YES').toUpperCase() === 'YES',
    blockDupPhone: (vals[6] || 'NO').toUpperCase() === 'YES',
    closedMsg: vals[7] || 'Registration is currently closed.'
  };
}

/**
 * 1-click toggle from the custom Admin menu
 */
function toggleRegistration() {
  const ctrl = setupAdminControl();
  const cell = ctrl.getRange('B3');
  const current = String(cell.getDisplayValue() || 'OPEN').toUpperCase();
  const next = current === 'OPEN' ? 'CLOSED' : 'OPEN';
  cell.setValue(next);
  cell.setBackground(next === 'OPEN' ? '#ecfdf5' : '#fef2f2');
  cell.setFontColor(next === 'OPEN' ? '#065f46' : '#991b1b');
  SpreadsheetApp.getUi().alert('Registration status is now: ' + next);
}

/**
 * Builds clean Excel-grade Dashboard with KPI cards, Course/Year matrix,
 * Outdoor & Indoor live event counts, and a Bar Chart
 */
function setupDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName(CONFIG.DASH_SHEET);
  if (!dash) {
    dash = ss.insertSheet(CONFIG.DASH_SHEET, 0); // First tab
  }
  dash.clear();
  dash.getCharts().forEach(c => dash.removeChart(c));
  dash.setHiddenGridlines(true);

  const R = CONFIG.REG_SHEET;

  // Official Institutional Title Banner
  dash.getRange('A1:F1').merge()
    .setValue('RADHANATH IASE, KATAKA  ·  ANNUAL ATHLETIC MEET 2027 & INDOOR GAMES')
    .setBackground('#1e40af').setFontColor('#ffffff').setFontWeight('bold')
    .setFontSize(13).setHorizontalAlignment('left').setVerticalAlignment('middle');
  dash.getRange('A2:F2').merge()
    .setValue('Official Participation Dashboard  |  Notice No. 2040 · Dated 21.12.2026  |  Last Date: 05.01.2027  |  Meet: 12–13 Jan 2027 (Sunshine Field)')
    .setBackground('#e2e8f0').setFontColor('#1e293b').setFontSize(9.5).setFontWeight('bold')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  dash.setRowHeight(1, 40);
  dash.setRowHeight(2, 24);
  dash.setRowHeight(3, 12);

  // Row 4-5: Primary KPI Cards (6 cards)
  const kpis = [
    ['A', 'TOTAL STUDENTS', `=COUNTA(${R}!B2:B)`, '#0f172a', '#f1f5f9'],
    ['B', 'BOYS (MEN)', `=COUNTIF(${R}!E2:E,"Men")`, '#1d4ed8', '#eff6ff'],
    ['C', 'GIRLS (WOMEN)', `=COUNTIF(${R}!E2:E,"Women")`, '#be185d', '#fdf2f8'],
    ['D', 'OUTDOOR SLOTS', `=SUM(${R}!J2:J)`, '#c2410c', '#fff7ed'],
    ['E', 'INDOOR SLOTS', `=SUM(${R}!L2:L)`, '#0f766e', '#f0fdfa'],
    ['F', 'FORM STATUS', `=${CONFIG.CTRL_SHEET}!B3`, '#047857', '#ecfdf5']
  ];
  kpis.forEach(([col, label, formula, fg, bg]) => {
    dash.getRange(`${col}4`).setValue(label)
      .setFontSize(8.5).setFontWeight('bold').setFontColor('#475569')
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('bottom');
    dash.getRange(`${col}5`).setFormula(formula)
      .setFontSize(20).setFontWeight('bold').setFontColor(fg)
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('middle');
    dash.getRange(`${col}4:${col}5`).setBorder(true, true, true, true, false, false, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  });
  dash.setRowHeight(4, 22);
  dash.setRowHeight(5, 42);
  dash.setRowHeight(6, 8);

  // Row 7-8: Secondary Operational Strip (4 info boxes)
  const subKpis = [
    ['A', 'AVG GAMES / STUDENT', `=IF(A5=0,0,ROUND((D5+E5)/A5,1))`, '#0f172a'],
    ['B', 'DAYS TO DEADLINE', `=MAX(0,DATE(2027,1,5)-TODAY())`, '#1e3a8a'],
    ['C', 'DOUBLES ENTRIES', `=COUNTIF(${R}!K2:K,"*Double*")`, '#0f766e'],
    ['D', 'TOTAL EVENT SLOTS', `=D5+E5`, '#0f172a'],
    ['E', 'MAX LIMIT / STUDENT', '="4 Out + 4 In"', '#475569'],
    ['F', 'UPDATED', Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM, hh:mm a'), '#475569']
  ];
  subKpis.forEach(([col, label, val, fg]) => {
    dash.getRange(`${col}7`).setValue(label)
      .setFontSize(7.5).setFontWeight('bold').setFontColor('#64748b')
      .setBackground('#f8fafc').setHorizontalAlignment('center').setVerticalAlignment('bottom');
    const cell = dash.getRange(`${col}8`);
    if (String(val).startsWith('=')) cell.setFormula(val);
    else cell.setValue(val);
    cell.setFontSize(11).setFontWeight('bold').setFontColor(fg)
      .setBackground('#f8fafc').setHorizontalAlignment('center').setVerticalAlignment('middle');
    dash.getRange(`${col}7:${col}8`).setBorder(true, true, true, true, false, false, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
  });
  dash.setRowHeight(7, 18);
  dash.setRowHeight(8, 26);
  dash.setRowHeight(9, 14);

  // Table 1: Course x Year x Gender Matrix (Rows 10-16)
  dash.getRange('A10:E10').merge().setValue('1. COURSE & YEAR PARTICIPATION MATRIX')
    .setBackground('#1e3a8a').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange('A11:E11').setValues([['Course / Year', 'Boys (Men)', 'Girls (Women)', 'Total', 'Avg Events/Student']])
    .setBackground('#eff6ff').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const cyRows = [
    ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
    ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
    ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
    ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
  ];
  cyRows.forEach(([lbl, crs, yr], idx) => {
    const r = 12 + idx;
    dash.getRange(`A${r}`).setValue(lbl).setFontWeight('bold').setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(`=COUNTIFS(${R}!F2:F,"${crs}",${R}!G2:G,"${yr}",${R}!E2:E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(`=COUNTIFS(${R}!F2:F,"${crs}",${R}!G2:G,"${yr}",${R}!E2:E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
    dash.getRange(`E${r}`).setFormula(`=IF(D${r}=0,0,ROUND((SUMIFS(${R}!J2:J,${R}!F2:F,"${crs}",${R}!G2:G,"${yr}")+SUMIFS(${R}!L2:L,${R}!F2:F,"${crs}",${R}!G2:G,"${yr}"))/D${r},1))`).setHorizontalAlignment('center');
  });
  dash.getRange('A16').setValue('Grand Total').setFontWeight('bold');
  dash.getRange('B16').setFormula('=SUM(B12:B15)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('C16').setFormula('=SUM(C12:C15)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('D16').setFormula('=SUM(D12:D15)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('E16').setFormula(`=IF(D16=0,0,ROUND((SUM(${R}!J2:J)+SUM(${R}!L2:L))/D16,1))`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('A16:E16').setBackground('#eff6ff');
  dash.getRange('A10:E16').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  dash.setRowHeight(10, 26);
  dash.setRowHeight(17, 14);

  // Table 2: Outdoor Events Breakdown with Heats Alert (Rows 18+)
  dash.getRange('A18:E18').merge().setValue('2. OUTDOOR — TRACK & FIELD EVENTS (LIVE COUNT & HEATS CHECK)')
    .setBackground('#ea580c').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange('A19:E19').setValues([['Event Name', 'Men', 'Women', 'Total', 'Heats Needed?']])
    .setBackground('#fff7ed').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  OUTDOOR_EVENTS.forEach((ev, idx) => {
    const r = 20 + idx;
    dash.getRange(`A${r}`).setValue(ev.name).setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(ev.gender === 'Women' ? '=0' : `=COUNTIFS(${R}!$I$2:$I,"*"&A${r}&"*",${R}!$E$2:$E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(ev.gender === 'Men' ? '=0' : `=COUNTIFS(${R}!$I$2:$I,"*"&A${r}&"*",${R}!$E$2:$E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
    dash.getRange(`E${r}`).setFormula(`=IF(OR(B${r}>=8,C${r}>=8),"YES — Heats","Direct Final")`).setHorizontalAlignment('center').setFontSize(9);
  });
  const outEnd = 20 + OUTDOOR_EVENTS.length - 1;
  dash.getRange(`A${outEnd + 1}`).setValue('Total Outdoor Slots').setFontWeight('bold');
  dash.getRange(`B${outEnd + 1}`).setFormula(`=SUM(B20:B${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`C${outEnd + 1}`).setFormula(`=SUM(C20:C${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`D${outEnd + 1}`).setFormula(`=SUM(D20:D${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`E${outEnd + 1}`).setValue('—').setHorizontalAlignment('center');
  dash.getRange(`A${outEnd + 1}:E${outEnd + 1}`).setBackground('#fff7ed');
  dash.getRange(`A18:E${outEnd + 1}`).setBorder(true, true, true, true, true, true, '#fed7aa', SpreadsheetApp.BorderStyle.SOLID);
  dash.setRowHeight(18, 26);

  // Table 3: Indoor Games Breakdown
  const inStart = outEnd + 3;
  dash.getRange(`A${inStart}:E${inStart}`).merge().setValue('3. INDOOR GAMES (LIVE COUNT & FORMAT CHECK)')
    .setBackground('#0d9488').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange(`A${inStart + 1}:E${inStart + 1}`).setValues([['Event Name', 'Men', 'Women', 'Total', 'Draw / Format']])
    .setBackground('#f0fdfa').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  INDOOR_EVENTS.forEach((evName, idx) => {
    const r = inStart + 2 + idx;
    const isDbl = DOUBLES_EVENTS.indexOf(evName) !== -1;
    dash.getRange(`A${r}`).setValue(evName).setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(`=COUNTIFS(${R}!$K$2:$K,"*"&A${r}&"*",${R}!$E$2:$E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(`=COUNTIFS(${R}!$K$2:$K,"*"&A${r}&"*",${R}!$E$2:$E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
    dash.getRange(`E${r}`).setValue(isDbl ? 'Pairs / Bracket' : 'Knockout / Pool').setHorizontalAlignment('center').setFontSize(9);
  });
  const inEnd = inStart + 2 + INDOOR_EVENTS.length - 1;
  dash.getRange(`A${inEnd + 1}`).setValue('Total Indoor Slots').setFontWeight('bold');
  dash.getRange(`B${inEnd + 1}`).setFormula(`=SUM(B${inStart + 2}:B${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`C${inEnd + 1}`).setFormula(`=SUM(C${inStart + 2}:C${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`D${inEnd + 1}`).setFormula(`=SUM(D${inStart + 2}:D${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`E${inEnd + 1}`).setValue('—').setHorizontalAlignment('center');
  dash.getRange(`A${inEnd + 1}:E${inEnd + 1}`).setBackground('#f0fdfa');
  dash.getRange(`A${inStart}:E${inEnd + 1}`).setBorder(true, true, true, true, true, true, '#99f6e4', SpreadsheetApp.BorderStyle.SOLID);
  dash.setRowHeight(inStart, 26);

  // Official Verification Footer
  const footRow = inEnd + 3;
  dash.getRange(`A${footRow}:F${footRow}`).merge()
    .setValue('Prepared by: Athletic Society, Radhanath IASE, Kataka   |   Verified by: Secretary / Officer-in-Charge   |   Approved by: Principal, Radhanath IASE')
    .setBackground('#f1f5f9').setFontColor('#475569').setFontSize(8.5).setFontStyle('italic')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  dash.setRowHeight(footRow, 28);

  // Column widths
  dash.setColumnWidth(1, 200);
  dash.setColumnWidth(2, 108);
  dash.setColumnWidth(3, 108);
  dash.setColumnWidth(4, 108);
  dash.setColumnWidth(5, 130);
  dash.setColumnWidth(6, 135);

  // 3 Stacked Clean Charts on the right (Cols G+)
  const cyChart = dash.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dash.getRange('A11:C15'))
    .setOption('title', 'Course × Year — Boys vs Girls')
    .setOption('colors', ['#2563eb', '#db2777'])
    .setOption('isStacked', true)
    .setOption('legend', { position: 'top' })
    .setOption('backgroundColor', '#ffffff')
    .setOption('width', 440)
    .setOption('height', 240)
    .setPosition(10, 7, 12, 0)
    .build();
  dash.insertChart(cyChart);

  const outChart = dash.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(dash.getRange(`A19:C${outEnd}`))
    .setOption('title', 'Outdoor Events — Men vs Women')
    .setOption('colors', ['#2563eb', '#db2777'])
    .setOption('isStacked', true)
    .setOption('legend', { position: 'top' })
    .setOption('backgroundColor', '#ffffff')
    .setOption('width', 440)
    .setOption('height', 320)
    .setPosition(20, 7, 12, 0)
    .build();
  dash.insertChart(outChart);

  const inChart = dash.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(dash.getRange(`A${inStart + 1}:C${inEnd}`))
    .setOption('title', 'Indoor Games — Men vs Women')
    .setOption('colors', ['#0d9488', '#db2777'])
    .setOption('isStacked', true)
    .setOption('legend', { position: 'top' })
    .setOption('backgroundColor', '#ffffff')
    .setOption('width', 440)
    .setOption('height', 250)
    .setPosition(inStart, 7, 12, 0)
    .build();
  dash.insertChart(inChart);

  return dash;
}

/**
 * Helper to create & style a clean printable organized tab
 */
function writeStyledListSheet(ss, name, tabColor, headerBg, headers, rows, widths, centerCols) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clear();
  sh.setTabColor(tabColor);

  const all = [headers].concat(rows);
  sh.getRange(1, 1, all.length, headers.length).setValues(all);

  // Header styling
  sh.getRange(1, 1, 1, headers.length)
    .setBackground(headerBg)
    .setFontColor('#ffffff')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, headerBg, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(1, 32);
  sh.setFrozenRows(1);

  if (rows.length > 0) {
    const body = sh.getRange(2, 1, rows.length, headers.length);
    body
      .setFontFamily('Arial')
      .setFontSize(9.5)
      .setVerticalAlignment('middle')
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeights(2, rows.length, 28);

    // Subtle zebra striping
    const bgs = rows.map((_, i) => {
      const c = i % 2 === 1 ? '#f8fafc' : '#ffffff';
      return new Array(headers.length).fill(c);
    });
    body.setBackgrounds(bgs);

    centerCols.forEach(col => {
      sh.getRange(2, col, rows.length, 1).setHorizontalAlignment('center');
    });
  }

  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  if (!sh.getFilter()) {
    sh.getRange(1, 1, all.length, headers.length).createFilter();
  }
  return sh;
}

function generateEventWiseList() {
  generateAllOrganizedSheets();
}

/**
 * Generates 4 dedicated, color-coded, printable ground sheets:
 * - Outdoor_List (Track & Field referee sheet)
 * - Indoor_List (Indoor coordinator sheet)
 * - Doubles_Teams (All Double / Mix Double pairs)
 * - Class_Wise_List (Sorted by Course -> Year -> Gender -> Roll No)
 */
function generateAllOrganizedSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!reg || reg.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('No registrations found yet!');
    return;
  }

  const data = reg.getRange(2, 1, reg.getLastRow() - 1, HEADERS.length).getValues();

  // 1. Outdoor_List (Event-wise, grouped Men then Women)
  const outRows = [];
  OUTDOOR_EVENTS.forEach(ev => {
    ['Men', 'Women'].forEach(g => {
      if (ev.gender !== 'Both' && ev.gender !== g) return;
      let sr = 1;
      data.forEach(r => {
        const listStr = String(r[8] || '');
        if (String(r[4]) === g && listStr && listStr !== 'None' && listStr.indexOf(ev.name) !== -1) {
          outRows.push([ev.name, g, sr++, r[1], r[2], r[3], r[5] + ' (' + r[6] + ')', String(r[7]), '', '']);
        }
      });
    });
  });
  writeStyledListSheet(
    ss, 'Outdoor_List', '#ea580c', '#c2410c',
    ['Event Name', 'Gender', 'Sr', 'Reg ID', 'Full Name', 'Roll No', 'Course & Year', 'Mobile', 'Present / Sign', 'Position (1/2/3)'],
    outRows,
    [165, 80, 48, 125, 175, 115, 130, 115, 115, 120],
    [2, 3, 4, 6, 7, 8, 9, 10]
  );

  // 2. Indoor_List (Event-wise with Partner column)
  const inRows = [];
  INDOOR_EVENTS.forEach(evName => {
    const isDouble = DOUBLES_EVENTS.indexOf(evName) !== -1;
    let sr = 1;
    data.forEach(r => {
      const listStr = String(r[10] || '');
      if (listStr && listStr !== 'None' && listStr.indexOf(evName) !== -1) {
        inRows.push([evName, sr++, r[1], r[2], r[3], r[4], r[5] + ' (' + r[6] + ')', String(r[7]), isDouble ? extractPartner(r[12], evName) : '-', '', '']);
      }
    });
  });
  writeStyledListSheet(
    ss, 'Indoor_List', '#0d9488', '#0f766e',
    ['Event Name', 'Sr', 'Reg ID', 'Full Name', 'Roll No', 'Gender', 'Course & Year', 'Mobile', 'Partner (Doubles)', 'Present / Sign', 'Position'],
    inRows,
    [155, 48, 125, 165, 110, 75, 125, 110, 210, 110, 95],
    [2, 3, 5, 6, 7, 8, 10, 11]
  );

  // 3. Doubles_Teams (Dedicated Couples / Pairs sheet)
  const dblRows = [];
  DOUBLES_EVENTS.forEach(evName => {
    let teamNo = 1;
    data.forEach(r => {
      const listStr = String(r[10] || '');
      if (listStr && listStr !== 'None' && listStr.indexOf(evName) !== -1) {
        dblRows.push([evName, 'Team ' + teamNo++, r[1], r[2], r[3], r[4], String(r[7]), extractPartner(r[12], evName), '']);
      }
    });
  });
  writeStyledListSheet(
    ss, 'Doubles_Teams', '#059669', '#047857',
    ['Double Event', 'Pair #', 'Reg ID', 'Player 1 Name', 'Roll No', 'Gender', 'Mobile', 'Partner Name & Roll No', 'Result / Round'],
    dblRows,
    [155, 80, 125, 175, 115, 78, 115, 240, 115],
    [2, 3, 5, 6, 7, 9]
  );

  // 4. Class_Wise_List (Sorted by Course -> Year -> Gender -> Roll No)
  const sorted = data.slice().sort((a, b) => {
    const ka = `${a[5]}|${a[6]}|${a[4]}|${String(a[3]).toUpperCase()}`;
    const kb = `${b[5]}|${b[6]}|${b[4]}|${String(b[3]).toUpperCase()}`;
    return ka.localeCompare(kb);
  });
  const classRows = sorted.map((r, i) => [
    i + 1, r[5], r[6], r[4], r[3], r[2], r[1], String(r[7]), r[9], r[11], r[8], r[10]
  ]);
  writeStyledListSheet(
    ss, 'Class_Wise_List', '#4f46e5', '#4338ca',
    ['Sr', 'Course', 'Year', 'Gender', 'Roll No', 'Full Name', 'Reg ID', 'Mobile', 'Out #', 'In #', 'Outdoor Events', 'Indoor Events'],
    classRows,
    [48, 80, 88, 78, 115, 170, 125, 115, 60, 58, 220, 210],
    [1, 2, 3, 4, 5, 7, 8, 9, 10]
  );

  // 5. Boys_Summary (Complete structured report: KPIs + Course/Year + Game-Wise + Student×Game Tick Matrix)
  const boysCount = generateBoysSummary(ss, data);

  // 6. Girls_Summary (Complete structured report: KPIs + Course/Year + Game-Wise + Student×Game Tick Matrix)
  const girlsCount = generateGirlsSummary(ss, data);

  // 7. Sport_Wise_Data (Every sport/event as its own grouped printable block: Men & Women separated)
  const sportBlocks = generateSportWiseData(ss, data);

  SpreadsheetApp.getUi().alert(
    'Organized sheets ready!\n' +
    '• Outdoor_List: ' + outRows.length + ' entries\n' +
    '• Indoor_List: ' + inRows.length + ' entries\n' +
    '• Doubles_Teams: ' + dblRows.length + ' pairs\n' +
    '• Class_Wise_List: ' + classRows.length + ' students\n' +
    '• Boys_Summary: ' + boysCount + ' boys\n' +
    '• Girls_Summary: ' + girlsCount + ' girls\n' +
    '• Sport_Wise_Data: ' + sportBlocks + ' sport tables'
  );
}

/**
 * Builds dedicated Sport_Wise_Data tab:
 * Clean grouped printable section for every single Outdoor & Indoor sport (separated by Men / Women)
 */
function generateSportWiseData(ss, allData) {
  let sh = ss.getSheetByName('Sport_Wise_Data');
  if (!sh) sh = ss.insertSheet('Sport_Wise_Data');
  sh.clear();
  sh.setTabColor('#0284c7');
  sh.setHiddenGridlines(true);

  const COLS = 10; // Sr, Reg ID, Full Name, Roll No, Course, Year, Mobile, Partner, Sign / Present, Position
  const headers = ['Sr', 'Reg ID', 'Full Name', 'Roll No', 'Course', 'Year', 'Mobile', 'Partner (Doubles)', 'Sign / Present', 'Position (1/2/3)'];

  // Title Banner
  sh.getRange(1, 1, 1, COLS).merge()
    .setValue('SPORT-WISE STUDENT DATA — ANNUAL ATHLETIC MEET 2027 (RADHANATH IASE, KATAKA)')
    .setBackground('#1e40af').setFontColor('#ffffff').setFontWeight('bold')
    .setFontSize(12).setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(1, 38);
  sh.getRange(2, 1, 1, COLS).merge()
    .setValue('RNIASE-2027 Official Event-Day Sheets  |  Print-ready grouped by Sport & Category (Men / Women)')
    .setBackground('#e2e8f0').setFontColor('#1e293b').setFontSize(9.5).setFontWeight('bold')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(2, 22);

  let row = 4;
  let blocks = 0;

  const appendSportBlock = (type, evName, genderLabel, colIdx, bannerBg) => {
    const matches = allData
      .filter(r => {
        if (String(r[4]).trim() !== genderLabel) return false;
        const s = String(r[colIdx] || '');
        return s && s !== 'None' && s.indexOf(evName) !== -1;
      })
      .sort((a, b) => `${a[5]}|${a[6]}|${String(a[3]).toUpperCase()}`.localeCompare(`${b[5]}|${b[6]}|${String(b[3]).toUpperCase()}`));

    // Sport Section Banner
    sh.getRange(row, 1, 1, COLS).merge()
      .setValue(`${type.toUpperCase()}  ·  ${evName} — ${genderLabel.toUpperCase()}  (${matches.length} student${matches.length === 1 ? '' : 's'})`)
      .setBackground(bannerBg).setFontColor('#ffffff').setFontWeight('bold')
      .setFontSize(10.5).setHorizontalAlignment('left').setVerticalAlignment('middle');
    sh.setRowHeight(row, 28);
    row++;

    // Table Header
    sh.getRange(row, 1, 1, COLS).setValues([headers])
      .setBackground('#f1f5f9').setFontColor('#0f172a').setFontWeight('bold')
      .setFontSize(9.5).setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sh.setRowHeight(row, 28);
    const startTable = row - 1;
    row++;

    if (matches.length > 0) {
      const tableRows = matches.map((r, idx) => {
        const partner = (type === 'Indoor' && DOUBLES_EVENTS.indexOf(evName) !== -1) ? extractPartner(r[12], evName) : '—';
        return [idx + 1, r[1], r[2], r[3], r[5], r[6], "'" + String(r[7] || ''), partner, '', ''];
      });
      const body = sh.getRange(row, 1, tableRows.length, COLS);
      body.setValues(tableRows).setFontSize(9.5).setVerticalAlignment('middle').setHorizontalAlignment('center');
      sh.getRange(row, 3, tableRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
      sh.getRange(row, 7, tableRows.length, 1).setNumberFormat('@');
      sh.getRange(row, 8, tableRows.length, 1).setHorizontalAlignment('left').setWrap(true);
      const bgs = tableRows.map((_, i) => Array(COLS).fill(i % 2 === 1 ? '#f8fafc' : '#ffffff'));
      body.setBackgrounds(bgs);
      sh.setRowHeights(row, tableRows.length, 28);
      row += tableRows.length;
    } else {
      sh.getRange(row, 1, 1, COLS).merge().setValue('No students registered yet.')
        .setFontColor('#64748b').setFontStyle('italic').setFontSize(9).setHorizontalAlignment('left');
      sh.setRowHeight(row, 24);
      row++;
    }

    sh.getRange(startTable, 1, row - startTable, COLS)
      .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(row, 14);
    row++;
    blocks++;
  };

  OUTDOOR_EVENTS.forEach(ev => {
    if (ev.gender === 'Both' || ev.gender === 'Men') appendSportBlock('Outdoor', ev.name, 'Men', 8, '#1e3a8a');
    if (ev.gender === 'Both' || ev.gender === 'Women') appendSportBlock('Outdoor', ev.name, 'Women', 8, '#9d174d');
  });

  INDOOR_EVENTS.forEach(evName => {
    appendSportBlock('Indoor', evName, 'Men', 10, '#0f766e');
    appendSportBlock('Indoor', evName, 'Women', 10, '#be185d');
  });

  // Fit-to-column widths
  const widths = [48, 145, 195, 120, 82, 92, 125, 200, 125, 115];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  return blocks;
}

/**
 * Builds dedicated structured Boys Summary sheet:
 * - KPI Banner (Total Boys, B.Ed., M.Ed., Outdoor Slots, Indoor Slots, Total Game Entries)
 * - Table 1: Boys Course x Year Breakdown
 * - Table 2: Boys Game-Wise Summary (Outdoor + Indoor by Course/Year + Total + % of Boys)
 * - Table 3: Student x Game Tick Matrix (every boy row with ✓ ticks across all eligible games)
 */
function generateBoysSummary(ss, allData) {
  const boys = allData
    .filter(r => String(r[4]).trim() === 'Men')
    .sort((a, b) => {
      const ka = `${a[5]}|${a[6]}|${String(a[3]).toUpperCase()}`;
      const kb = `${b[5]}|${b[6]}|${String(b[3]).toUpperCase()}`;
      return ka.localeCompare(kb);
    });

  let sh = ss.getSheetByName('Boys_Summary');
  if (!sh) sh = ss.insertSheet('Boys_Summary');
  sh.clear();
  sh.setTabColor('#2563eb');
  sh.setHiddenGridlines(true);

  const totalBoys = boys.length;
  const sumOut = boys.reduce((s, r) => s + (Number(r[9]) || 0), 0);
  const sumIn = boys.reduce((s, r) => s + (Number(r[11]) || 0), 0);
  const bedBoys = boys.filter(r => String(r[5]) === 'B.Ed.').length;
  const medBoys = boys.filter(r => String(r[5]) === 'M.Ed.').length;

  // Title Banner
  sh.getRange('A1:H1').merge()
    .setValue('BOYS PARTICIPATION SUMMARY — ANNUAL ATHLETIC MEET 2027 (RADHANATH IASE, KATAKA)')
    .setBackground('#1e40af').setFontColor('#ffffff').setFontWeight('bold')
    .setFontSize(12).setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);
  sh.setRowHeight(2, 10);

  // KPI Strip (Rows 3-4)
  const kpis = [
    ['A', 'TOTAL BOYS', totalBoys, '#1d4ed8', '#eff6ff'],
    ['B', 'B.Ed. BOYS', bedBoys, '#0f172a', '#f1f5f9'],
    ['C', 'M.Ed. BOYS', medBoys, '#0f172a', '#f1f5f9'],
    ['D', 'OUTDOOR SLOTS', sumOut, '#c2410c', '#fff7ed'],
    ['E', 'INDOOR SLOTS', sumIn, '#0f766e', '#f0fdfa'],
    ['F', 'TOTAL GAME ENTRIES', sumOut + sumIn, '#1e3a8a', '#dbeafe'],
    ['G', 'AVG GAMES / BOY', totalBoys ? Number(((sumOut + sumIn) / totalBoys).toFixed(1)) : 0, '#047857', '#ecfdf5']
  ];
  kpis.forEach(([col, lbl, val, fg, bg]) => {
    sh.getRange(`${col}3`).setValue(lbl)
      .setFontSize(8.5).setFontWeight('bold').setFontColor('#64748b')
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('bottom');
    sh.getRange(`${col}4`).setValue(val)
      .setFontSize(18).setFontWeight('bold').setFontColor(fg)
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(`${col}3:${col}4`).setBorder(true, true, true, true, false, false, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  });
  sh.setRowHeight(3, 22);
  sh.setRowHeight(4, 38);
  sh.setRowHeight(5, 14);

  // Table 1: Course x Year Breakdown (Rows 6-12)
  sh.getRange('A6:F6').merge().setValue('1. BOYS — COURSE & YEAR BREAKDOWN')
    .setBackground('#1d4ed8').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange('A7:F7').setValues([['Course / Year', 'Boys Count', 'Outdoor Slots', 'Indoor Slots', 'Total Slots', 'Avg Games / Boy']])
    .setBackground('#eff6ff').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const cyGroups = [
    ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
    ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
    ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
    ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
  ];
  const cyTableRows = cyGroups.map(([lbl, crs, yr]) => {
    const grp = boys.filter(r => String(r[5]) === crs && String(r[6]) === yr);
    const o = grp.reduce((s, r) => s + (Number(r[9]) || 0), 0);
    const i = grp.reduce((s, r) => s + (Number(r[11]) || 0), 0);
    const t = o + i;
    return [lbl, grp.length, o, i, t, grp.length ? Number((t / grp.length).toFixed(1)) : 0];
  });
  cyTableRows.push(['Grand Total', totalBoys, sumOut, sumIn, sumOut + sumIn, totalBoys ? Number(((sumOut + sumIn) / totalBoys).toFixed(1)) : 0]);
  sh.getRange(8, 1, cyTableRows.length, 6).setValues(cyTableRows).setFontSize(9.5).setHorizontalAlignment('center');
  sh.getRange(8, 1, cyTableRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sh.getRange(12, 1, 1, 6).setBackground('#eff6ff').setFontWeight('bold');
  sh.getRange('A6:F12').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(6, 26);
  sh.setRowHeight(13, 14);

  // Table 2: Game-Wise Boys Count (Outdoor eligible + all Indoor)
  const boyOutdoor = OUTDOOR_EVENTS.filter(e => e.gender === 'Both' || e.gender === 'Men').map(e => e.name);
  const allBoyGames = boyOutdoor.map(n => ({ type: 'Outdoor', name: n, col: 8 }))
    .concat(INDOOR_EVENTS.map(n => ({ type: 'Indoor', name: n, col: 10 })));

  sh.getRange('A14:H14').merge().setValue('2. BOYS — GAME-WISE STRUCTURED COUNT (OUTDOOR & INDOOR)')
    .setBackground('#1e40af').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange('A15:H15').setValues([['Type', 'Game / Event Name', 'B.Ed. 1st', 'B.Ed. 2nd', 'M.Ed. 1st', 'M.Ed. 2nd', 'Total Boys', '% of Boys']])
    .setBackground('#f1f5f9').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const gameRows = allBoyGames.map(g => {
    const matches = boys.filter(r => {
      const s = String(r[g.col] || '');
      return s && s !== 'None' && s.indexOf(g.name) !== -1;
    });
    const b1 = matches.filter(r => r[5] === 'B.Ed.' && r[6] === '1st Year').length;
    const b2 = matches.filter(r => r[5] === 'B.Ed.' && r[6] === '2nd Year').length;
    const m1 = matches.filter(r => r[5] === 'M.Ed.' && r[6] === '1st Year').length;
    const m2 = matches.filter(r => r[5] === 'M.Ed.' && r[6] === '2nd Year').length;
    const pct = totalBoys ? (matches.length / totalBoys) : 0;
    return [g.type, g.name, b1, b2, m1, m2, matches.length, pct];
  });
  sh.getRange(16, 1, gameRows.length, 8).setValues(gameRows).setFontSize(9.5).setHorizontalAlignment('center');
  sh.getRange(16, 2, gameRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sh.getRange(16, 7, gameRows.length, 1).setFontWeight('bold').setBackground('#eff6ff').setFontColor('#1d4ed8');
  sh.getRange(16, 8, gameRows.length, 1).setNumberFormat('0.0%');

  // Subtle Type tint
  gameRows.forEach((gr, idx) => {
    const rr = 16 + idx;
    if (gr[0] === 'Outdoor') {
      sh.getRange(rr, 1).setBackground('#fff7ed').setFontColor('#c2410c').setFontWeight('bold');
    } else {
      sh.getRange(rr, 1).setBackground('#f0fdfa').setFontColor('#0f766e').setFontWeight('bold');
    }
  });
  const gEnd = 16 + gameRows.length - 1;
  sh.getRange(`A14:H${gEnd}`).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(14, 26);
  sh.setRowHeight(gEnd + 1, 16);

  // Table 3: Student x Game Tick Matrix (Every Boy row + ✓ per game)
  const mStart = gEnd + 2;
  const mHeader = ['Sr', 'Reg ID', 'Boy Name', 'Roll No', 'Course & Year', 'Mobile', 'Out #', 'In #', 'Total']
    .concat(allBoyGames.map(g => g.name));

  sh.getRange(mStart, 1, 1, mHeader.length).merge()
    .setValue('3. BOYS MASTER MATRIX — STUDENT × GAME WISE (✓ = PARTICIPATING)')
    .setBackground('#1e3a8a').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.setRowHeight(mStart, 26);

  sh.getRange(mStart + 1, 1, 1, mHeader.length).setValues([mHeader])
    .setBackground('#e2e8f0').setFontColor('#0f172a').setFontWeight('bold').setFontSize(8.5)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(mStart + 1, 38);

  if (boys.length > 0) {
    const mRows = boys.map((r, idx) => {
      const oCount = Number(r[9]) || 0;
      const iCount = Number(r[11]) || 0;
      const ticks = allBoyGames.map(g => {
        const s = String(r[g.col] || '');
        return (s && s !== 'None' && s.indexOf(g.name) !== -1) ? '✓' : '';
      });
      return [idx + 1, r[1], r[2], r[3], r[5] + ' (' + r[6] + ')', String(r[7]), oCount, iCount, oCount + iCount].concat(ticks);
    });
    const bodyRange = sh.getRange(mStart + 2, 1, mRows.length, mHeader.length);
    bodyRange.setValues(mRows).setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(mStart + 2, 3, mRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
    sh.getRange(mStart + 2, 9, mRows.length, 1).setFontWeight('bold').setBackground('#eff6ff');

    // Light green tint on every '✓' cell
    const bgs = mRows.map((row, ri) => row.map((cell, ci) => {
      if (ci >= 9 && cell === '✓') return '#dcfce7';
      return ri % 2 === 1 ? '#f8fafc' : '#ffffff';
    }));
    bodyRange.setBackgrounds(bgs);
    sh.setRowHeights(mStart + 2, mRows.length, 25);
    sh.getRange(mStart, 1, mRows.length + 2, mHeader.length)
      .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  } else {
    sh.getRange(mStart + 2, 1, 1, 6).merge().setValue('No boys registrations yet.')
      .setFontColor('#64748b').setFontStyle('italic').setHorizontalAlignment('left');
  }

  // Clean column widths
  sh.setColumnWidth(1, 155);
  sh.setColumnWidth(2, 165);
  sh.setColumnWidth(3, 175);
  sh.setColumnWidth(4, 110);
  sh.setColumnWidth(5, 125);
  sh.setColumnWidth(6, 115);
  sh.setColumnWidth(7, 90);
  sh.setColumnWidth(8, 88);
  sh.setColumnWidth(9, 68);
  for (let c = 10; c <= mHeader.length; c++) {
    sh.setColumnWidth(c, 82);
  }

  return totalBoys;
}

/**
 * Builds dedicated structured Girls Summary sheet:
 * - KPI Banner (Total Girls, B.Ed., M.Ed., Outdoor Slots, Indoor Slots, Total Game Entries, Avg Games/Girl)
 * - Table 1: Girls Course x Year Breakdown
 * - Table 2: Girls Game-Wise Summary (Outdoor incl. Musical Chair + Indoor by Course/Year + Total + % of Girls)
 * - Table 3: Student x Game Tick Matrix (every girl row with ✓ ticks across all eligible games)
 */
function generateGirlsSummary(ss, allData) {
  const girls = allData
    .filter(r => String(r[4]).trim() === 'Women')
    .sort((a, b) => {
      const ka = `${a[5]}|${a[6]}|${String(a[3]).toUpperCase()}`;
      const kb = `${b[5]}|${b[6]}|${String(b[3]).toUpperCase()}`;
      return ka.localeCompare(kb);
    });

  let sh = ss.getSheetByName('Girls_Summary');
  if (!sh) sh = ss.insertSheet('Girls_Summary');
  sh.clear();
  sh.setTabColor('#db2777');
  sh.setHiddenGridlines(true);

  const totalGirls = girls.length;
  const sumOut = girls.reduce((s, r) => s + (Number(r[9]) || 0), 0);
  const sumIn = girls.reduce((s, r) => s + (Number(r[11]) || 0), 0);
  const bedGirls = girls.filter(r => String(r[5]) === 'B.Ed.').length;
  const medGirls = girls.filter(r => String(r[5]) === 'M.Ed.').length;

  // Title Banner
  sh.getRange('A1:H1').merge()
    .setValue('GIRLS PARTICIPATION SUMMARY — ANNUAL ATHLETIC MEET 2027 (RADHANATH IASE, KATAKA)')
    .setBackground('#831843').setFontColor('#ffffff').setFontWeight('bold')
    .setFontSize(12).setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);
  sh.setRowHeight(2, 10);

  // KPI Strip (Rows 3-4)
  const kpis = [
    ['A', 'TOTAL GIRLS', totalGirls, '#be185d', '#fdf2f8'],
    ['B', 'B.Ed. GIRLS', bedGirls, '#0f172a', '#f1f5f9'],
    ['C', 'M.Ed. GIRLS', medGirls, '#0f172a', '#f1f5f9'],
    ['D', 'OUTDOOR SLOTS', sumOut, '#c2410c', '#fff7ed'],
    ['E', 'INDOOR SLOTS', sumIn, '#0f766e', '#f0fdfa'],
    ['F', 'TOTAL GAME ENTRIES', sumOut + sumIn, '#9d174d', '#fce7f3'],
    ['G', 'AVG GAMES / GIRL', totalGirls ? Number(((sumOut + sumIn) / totalGirls).toFixed(1)) : 0, '#047857', '#ecfdf5']
  ];
  kpis.forEach(([col, lbl, val, fg, bg]) => {
    sh.getRange(`${col}3`).setValue(lbl)
      .setFontSize(8.5).setFontWeight('bold').setFontColor('#64748b')
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('bottom');
    sh.getRange(`${col}4`).setValue(val)
      .setFontSize(18).setFontWeight('bold').setFontColor(fg)
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(`${col}3:${col}4`).setBorder(true, true, true, true, false, false, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  });
  sh.setRowHeight(3, 22);
  sh.setRowHeight(4, 38);
  sh.setRowHeight(5, 14);

  // Table 1: Course x Year Breakdown (Rows 6-12)
  sh.getRange('A6:F6').merge().setValue('1. GIRLS — COURSE & YEAR BREAKDOWN')
    .setBackground('#be185d').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange('A7:F7').setValues([['Course / Year', 'Girls Count', 'Outdoor Slots', 'Indoor Slots', 'Total Slots', 'Avg Games / Girl']])
    .setBackground('#fdf2f8').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const cyGroups = [
    ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
    ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
    ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
    ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
  ];
  const cyTableRows = cyGroups.map(([lbl, crs, yr]) => {
    const grp = girls.filter(r => String(r[5]) === crs && String(r[6]) === yr);
    const o = grp.reduce((s, r) => s + (Number(r[9]) || 0), 0);
    const i = grp.reduce((s, r) => s + (Number(r[11]) || 0), 0);
    const t = o + i;
    return [lbl, grp.length, o, i, t, grp.length ? Number((t / grp.length).toFixed(1)) : 0];
  });
  cyTableRows.push(['Grand Total', totalGirls, sumOut, sumIn, sumOut + sumIn, totalGirls ? Number(((sumOut + sumIn) / totalGirls).toFixed(1)) : 0]);
  sh.getRange(8, 1, cyTableRows.length, 6).setValues(cyTableRows).setFontSize(9.5).setHorizontalAlignment('center');
  sh.getRange(8, 1, cyTableRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sh.getRange(12, 1, 1, 6).setBackground('#fdf2f8').setFontWeight('bold');
  sh.getRange('A6:F12').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(6, 26);
  sh.setRowHeight(13, 14);

  // Table 2: Game-Wise Girls Count (Outdoor eligible incl. Musical Chair + all Indoor)
  const girlOutdoor = OUTDOOR_EVENTS.filter(e => e.gender === 'Both' || e.gender === 'Women').map(e => e.name);
  const allGirlGames = girlOutdoor.map(n => ({ type: 'Outdoor', name: n, col: 8 }))
    .concat(INDOOR_EVENTS.map(n => ({ type: 'Indoor', name: n, col: 10 })));

  sh.getRange('A14:H14').merge().setValue('2. GIRLS — GAME-WISE STRUCTURED COUNT (OUTDOOR & INDOOR)')
    .setBackground('#831843').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.getRange('A15:H15').setValues([['Type', 'Game / Event Name', 'B.Ed. 1st', 'B.Ed. 2nd', 'M.Ed. 1st', 'M.Ed. 2nd', 'Total Girls', '% of Girls']])
    .setBackground('#f1f5f9').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const gameRows = allGirlGames.map(g => {
    const matches = girls.filter(r => {
      const s = String(r[g.col] || '');
      return s && s !== 'None' && s.indexOf(g.name) !== -1;
    });
    const b1 = matches.filter(r => r[5] === 'B.Ed.' && r[6] === '1st Year').length;
    const b2 = matches.filter(r => r[5] === 'B.Ed.' && r[6] === '2nd Year').length;
    const m1 = matches.filter(r => r[5] === 'M.Ed.' && r[6] === '1st Year').length;
    const m2 = matches.filter(r => r[5] === 'M.Ed.' && r[6] === '2nd Year').length;
    const pct = totalGirls ? (matches.length / totalGirls) : 0;
    return [g.type, g.name, b1, b2, m1, m2, matches.length, pct];
  });
  sh.getRange(16, 1, gameRows.length, 8).setValues(gameRows).setFontSize(9.5).setHorizontalAlignment('center');
  sh.getRange(16, 2, gameRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sh.getRange(16, 7, gameRows.length, 1).setFontWeight('bold').setBackground('#fdf2f8').setFontColor('#be185d');
  sh.getRange(16, 8, gameRows.length, 1).setNumberFormat('0.0%');

  // Subtle Type tint
  gameRows.forEach((gr, idx) => {
    const rr = 16 + idx;
    if (gr[0] === 'Outdoor') {
      sh.getRange(rr, 1).setBackground('#fff7ed').setFontColor('#c2410c').setFontWeight('bold');
    } else {
      sh.getRange(rr, 1).setBackground('#f0fdfa').setFontColor('#0f766e').setFontWeight('bold');
    }
  });
  const gEnd = 16 + gameRows.length - 1;
  sh.getRange(`A14:H${gEnd}`).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(14, 26);
  sh.setRowHeight(gEnd + 1, 16);

  // Table 3: Student x Game Tick Matrix (Every Girl row + ✓ per game)
  const mStart = gEnd + 2;
  const mHeader = ['Sr', 'Reg ID', 'Girl Name', 'Roll No', 'Course & Year', 'Mobile', 'Out #', 'In #', 'Total']
    .concat(allGirlGames.map(g => g.name));

  sh.getRange(mStart, 1, 1, mHeader.length).merge()
    .setValue('3. GIRLS MASTER MATRIX — STUDENT × GAME WISE (✓ = PARTICIPATING)')
    .setBackground('#9d174d').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  sh.setRowHeight(mStart, 26);

  sh.getRange(mStart + 1, 1, 1, mHeader.length).setValues([mHeader])
    .setBackground('#e2e8f0').setFontColor('#0f172a').setFontWeight('bold').setFontSize(8.5)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(mStart + 1, 38);

  if (girls.length > 0) {
    const mRows = girls.map((r, idx) => {
      const oCount = Number(r[9]) || 0;
      const iCount = Number(r[11]) || 0;
      const ticks = allGirlGames.map(g => {
        const s = String(r[g.col] || '');
        return (s && s !== 'None' && s.indexOf(g.name) !== -1) ? '✓' : '';
      });
      return [idx + 1, r[1], r[2], r[3], r[5] + ' (' + r[6] + ')', String(r[7]), oCount, iCount, oCount + iCount].concat(ticks);
    });
    const bodyRange = sh.getRange(mStart + 2, 1, mRows.length, mHeader.length);
    bodyRange.setValues(mRows).setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(mStart + 2, 3, mRows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
    sh.getRange(mStart + 2, 9, mRows.length, 1).setFontWeight('bold').setBackground('#fdf2f8');

    // Light green tint on every '✓' cell
    const bgs = mRows.map((row, ri) => row.map((cell, ci) => {
      if (ci >= 9 && cell === '✓') return '#dcfce7';
      return ri % 2 === 1 ? '#f8fafc' : '#ffffff';
    }));
    bodyRange.setBackgrounds(bgs);
    sh.setRowHeights(mStart + 2, mRows.length, 25);
    sh.getRange(mStart, 1, mRows.length + 2, mHeader.length)
      .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  } else {
    sh.getRange(mStart + 2, 1, 1, 6).merge().setValue('No girls registrations yet.')
      .setFontColor('#64748b').setFontStyle('italic').setHorizontalAlignment('left');
  }

  // Clean column widths
  sh.setColumnWidth(1, 155);
  sh.setColumnWidth(2, 165);
  sh.setColumnWidth(3, 175);
  sh.setColumnWidth(4, 110);
  sh.setColumnWidth(5, 125);
  sh.setColumnWidth(6, 115);
  sh.setColumnWidth(7, 90);
  sh.setColumnWidth(8, 88);
  sh.setColumnWidth(9, 68);
  for (let c = 10; c <= mHeader.length; c++) {
    sh.setColumnWidth(c, 82);
  }

  return totalGirls;
}

/**
 * Extracts specific event partner from "Event A: Partner1 | Event B: Partner2"
 */
function extractPartner(raw, evName) {
  const str = String(raw || '').trim();
  if (!str || str === 'N/A') return '';
  const parts = str.split('|');
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i].trim();
    if (p.toLowerCase().indexOf(evName.toLowerCase() + ':') === 0) {
      return p.substring(evName.length + 1).trim();
    }
  }
  return str;
}

/**
 * Handles form submission (uses live Admin_Control settings)
 */
function validateRealNameServer(name) {
  const clean = String(name || '').trim().replace(/\s+/g, ' ');
  if (!/^[A-Za-z.\s'-]+$/.test(clean)) {
    return 'Full Name should contain only letters (no numbers or symbols).';
  }
  const letters = clean.replace(/[^A-Za-z]/g, '').toLowerCase();
  if (letters.length < 3) {
    return 'Please enter your real Full Name.';
  }
  const dummy = ['test', 'testing', 'asdf', 'qwerty', 'abcd', 'abc', 'xyz', 'demo', 'fake', 'random', 'none', 'admin', 'user', 'sample', 'hello', 'hi', 'boy', 'girl', 'name', 'student', 'null'];
  if (dummy.indexOf(letters) !== -1) {
    return 'Please enter your real Full Name (not a test/dummy word).';
  }
  if (/(.)\1{2,}/.test(letters)) {
    return 'Please enter a valid Full Name (no repeated random letters).';
  }
  if (!/[aeiouy]/.test(letters)) {
    return 'Please enter your real Full Name.';
  }
  return '';
}

function submitForm(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ctrl = getControlSettings();

    if (ctrl.status !== 'OPEN') {
      return { success: false, message: ctrl.closedMsg };
    }

    if (ctrl.enforceDeadline) {
      const parsed = new Date(ctrl.deadline.replace(' ', 'T') + ':00+05:30');
      if (!isNaN(parsed.getTime()) && Date.now() > parsed.getTime()) {
        return { success: false, message: 'Registration closed! Last date was ' + ctrl.deadline + ' IST.' };
      }
    }

    const fullName = String(payload.fullName || '').trim();
    const rollNo = String(payload.rollNo || '').trim().toUpperCase();
    const gender = String(payload.gender || '').trim();
    const course = String(payload.course || '').trim();
    const year = String(payload.year || '').trim();
    const phone = String(payload.phone || '').replace(/\D/g, '');
    const outdoorEvents = Array.isArray(payload.outdoorEvents) ? payload.outdoorEvents : [];
    const indoorEvents = Array.isArray(payload.indoorEvents) ? payload.indoorEvents : [];
    const partnerDetails = String(payload.partnerDetails || '').trim();
    const declaration = Boolean(payload.declaration);

    if (!fullName || !rollNo || !gender || !course || !year) {
      return { success: false, message: 'Please fill in all required student details.' };
    }
    const nameErr = validateRealNameServer(fullName);
    if (nameErr) {
      return { success: false, message: nameErr };
    }
    if (gender !== 'Men' && gender !== 'Women') {
      return { success: false, message: 'Please select a valid gender (Men or Women).' };
    }
    if (!/^[6-9]\d{9}$/.test(phone)) {
      return { success: false, message: 'Please enter a valid 10-digit mobile number.' };
    }
    if (outdoorEvents.length === 0 && indoorEvents.length === 0) {
      return { success: false, message: 'Please select at least 1 event (Outdoor or Indoor).' };
    }
    if (outdoorEvents.length > ctrl.maxOutdoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxOutdoor + ' Outdoor events allowed.' };
    }
    if (indoorEvents.length > ctrl.maxIndoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxIndoor + ' Indoor games allowed.' };
    }
    if (gender === 'Men' && outdoorEvents.indexOf('Musical Chair') !== -1) {
      return { success: false, message: 'Musical Chair is only for Women.' };
    }
    if (gender === 'Women' && outdoorEvents.indexOf('800 mtr run') !== -1) {
      return { success: false, message: '800 mtr run is only for Men.' };
    }

    const hasDoubles = indoorEvents.some(ev => DOUBLES_EVENTS.indexOf(ev) !== -1);
    if (hasDoubles && !partnerDetails) {
      return { success: false, message: 'Please enter Partner Name & Roll No for selected Double / Mix Double event(s).' };
    }
    if (!declaration) {
      return { success: false, message: 'Please accept the declaration before submitting.' };
    }

    const sheet = setupSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow > 1 && (ctrl.blockDupRoll || ctrl.blockDupPhone)) {
      const existingData = sheet.getRange(2, 4, lastRow - 1, 5).getValues(); // D: Roll, E: Gender, F: Course, G: Year, H: Phone
      for (let i = 0; i < existingData.length; i++) {
        const existingRoll = String(existingData[i][0] || '').trim().toUpperCase();
        const existingCourse = String(existingData[i][2] || '').trim();
        const existingYear = String(existingData[i][3] || '').trim();
        const existingPhone = String(existingData[i][4] || '').replace(/\D/g, '');
        if (ctrl.blockDupRoll && existingRoll === rollNo && existingCourse === course && existingYear === year) {
          return {
            success: false,
            message: 'Roll Number "' + rollNo + '" is already registered in ' + course + ' (' + year + ')! Use "Edit My Form" to update your entry.'
          };
        }
        if (ctrl.blockDupPhone && existingPhone === phone) {
          return {
            success: false,
            message: 'Mobile Number "' + phone + '" is already registered!'
          };
        }
      }
    }

    const serial = String(lastRow).padStart(4, '0');
    const regId = CONFIG.REG_PREFIX + serial;
    const timestamp = new Date();

    const row = [
      timestamp,
      regId,
      fullName,
      rollNo,
      gender,
      course,
      year,
      phone,
      outdoorEvents.length ? outdoorEvents.join(', ') : 'None',
      outdoorEvents.length,
      indoorEvents.length ? indoorEvents.join(', ') : 'None',
      indoorEvents.length,
      hasDoubles ? partnerDetails : 'N/A',
      'Yes'
    ];

    sheet.appendRow(row);
    styleRegistrationRow(sheet, sheet.getLastRow(), gender);

    return {
      success: true,
      regId: regId,
      timestamp: Utilities.formatDate(timestamp, Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
      summary: {
        fullName, rollNo, gender, course, year, phone,
        outdoorEvents, indoorEvents,
        partnerDetails: hasDoubles ? partnerDetails : ''
      }
    };
  } catch (err) {
    return { success: false, message: 'Server error: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}
