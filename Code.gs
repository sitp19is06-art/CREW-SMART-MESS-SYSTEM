const APP = {
  TZ: 'Asia/Kolkata',
  SHEETS: {
    EMPLOYEES: 'EMPLOYEE_MASTER',
    REGISTRATIONS: 'MEAL_REGISTRATION',
    DASHBOARD: 'MESS_DASHBOARD',
    SETTINGS: 'SETTINGS',
    LOG: 'ACTIVITY_LOG'
  },
  HEADERS: {
    EMPLOYEES: ['Employee ID', 'Employee Name', 'Breakfast', 'Lunch', 'Dinner', 'Status'],
    REGISTRATIONS: ['Registration ID', 'Group ID', 'Registered At', 'Service Date', 'Beneficiary ID', 'Beneficiary Name', 'Session', 'Applicant ID', 'Registration Status', 'Serving Status', 'Served At', 'Served By'],
    DASHBOARD: ['Dashboard Note'],
    SETTINGS: ['Setting', 'Value'],
    LOG: ['Timestamp', 'Actor ID', 'Action', 'Reference ID', 'Details']
  },
  DEFAULTS: [
    ['BREAKFAST_DEADLINE', '23:00'],
    ['LUNCH_DEADLINE', '09:30'],
    ['DINNER_DEADLINE', '14:30'],
    ['TIME_ZONE', 'Asia/Kolkata']
  ]
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Meal Registration')
    .addItem('Initialize / Repair Sheets', 'setupMealSystem')
    .addItem('Set / Change Mess PIN', 'promptForMessPin')
    .addToUi();
}

/** Run once from the bound spreadsheet's Apps Script editor. */
function setupMealSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(APP.TZ);

  Object.keys(APP.SHEETS).forEach(key => {
    const name = APP.SHEETS[key];
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = APP.HEADERS[key];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      const existing = sh.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
      if (existing.join('|') !== headers.join('|')) {
        throw new Error('Header mismatch in ' + name + '. Do not overwrite existing data; verify row 1 manually.');
      }
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#d9ead3');
    sh.autoResizeColumns(1, headers.length);
  });

  const settings = ss.getSheetByName(APP.SHEETS.SETTINGS);
  if (settings.getLastRow() < 2) {
    settings.getRange(2, 1, APP.DEFAULTS.length, 2).setValues(APP.DEFAULTS);
  }
  SpreadsheetApp.getUi().alert(
    'Meal system sheets are ready. Populate EMPLOYEE_MASTER with real employee records, then set a strong mess PIN from Meal Registration > Set / Change Mess PIN.'
  );
}

function promptForMessPin() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('Set Mess Dashboard PIN', 'Enter a strong PIN (minimum 8 characters). Share it only with authorized mess staff.', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const pin = response.getResponseText();
  if (!pin || pin.length < 8) {
    ui.alert('PIN must contain at least 8 characters.');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('MESS_PIN_HASH', sha256_(pin));
  ui.alert('Mess PIN updated.');
}

function doGet(e) {
  const page = e && e.parameter && e.parameter.page === 'dashboard' ? 'Dashboard' : 'Index';
  return HtmlService.createTemplateFromFile(page).evaluate()
    .setTitle(page === 'Dashboard' ? 'Mess Meal Control Panel' : 'Employee Meal Registration')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getAppBootstrap() {
  return {
    today: formatDate_(new Date()),
    tomorrow: formatDate_(addDays_(new Date(), 1)),
    sessions: ['Breakfast', 'Lunch', 'Dinner']
  };
}

function verifyApplicant(employeeId) {
  const employee = getEmployee_(employeeId);
  if (!employee) return { ok: false, message: 'Employee ID was not found in the master data.' };
  if (!isActive_(employee.status)) return { ok: false, message: 'This employee ID is inactive. Contact HR / the system administrator.' };
  return { ok: true, employee: { id: employee.id, name: employee.name } };
}

function getBeneficiaryEligibility(applicantId, beneficiaryId, serviceDate) {
  const applicant = getEmployee_(applicantId);
  if (!applicant || !isActive_(applicant.status)) throw new Error('Applicant verification is no longer valid. Return to Page 1 and verify again.');

  const beneficiary = getEmployee_(beneficiaryId);
  if (!beneficiary) return { ok: false, message: 'Beneficiary Employee ID was not found.' };
  if (!isActive_(beneficiary.status)) return { ok: false, message: 'Beneficiary employee is inactive.' };
  if (!isAllowedServiceDate_(serviceDate)) return { ok: false, message: 'Only today and tomorrow can be selected.' };

  const now = new Date();
  const sessions = ['Breakfast', 'Lunch', 'Dinner'].map(session => {
    const eligible = isYes_(beneficiary[session.toLowerCase()]);
    const deadline = getDeadline_(serviceDate, session);
    const open = now.getTime() < deadline.getTime();
    return {
      name: session,
      eligible: eligible,
      open: open,
      deadline: Utilities.formatDate(deadline, APP.TZ, 'dd-MMM-yyyy hh:mm a')
    };
  });

  return {
    ok: true,
    employee: { id: beneficiary.id, name: beneficiary.name },
    sessions: sessions
  };
}

function submitMealRegistration(payload) {
  if (!payload || !payload.applicantId || !payload.serviceDate || !Array.isArray(payload.beneficiaries) || !payload.beneficiaries.length) {
    throw new Error('Incomplete registration. Provide applicant ID, meal date and at least one beneficiary.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const applicant = getEmployee_(payload.applicantId);
    if (!applicant || !isActive_(applicant.status)) throw new Error('Applicant ID is invalid or inactive.');
    if (!isAllowedServiceDate_(payload.serviceDate)) throw new Error('Only today and tomorrow can be selected.');

    const seen = {};
    const prepared = [];
    payload.beneficiaries.forEach(item => {
      const id = normalizeId_(item.employeeId);
      if (!id) throw new Error('A beneficiary Employee ID is blank.');
      if (seen[id]) throw new Error('Duplicate beneficiary ID in this application: ' + id);
      seen[id] = true;

      const employee = getEmployee_(id);
      if (!employee || !isActive_(employee.status)) throw new Error('Beneficiary ' + id + ' is invalid or inactive.');
      const sessions = Array.isArray(item.sessions) ? item.sessions : [];
      if (!sessions.length) throw new Error('Select at least one available meal session for ' + id + '.');

      sessions.forEach(session => {
        if (!['Breakfast', 'Lunch', 'Dinner'].includes(session)) throw new Error('Invalid meal session.');
        if (!isYes_(employee[session.toLowerCase()])) throw new Error(id + ' is not eligible for ' + session + '.');
        if (new Date().getTime() >= getDeadline_(payload.serviceDate, session).getTime()) {
          throw new Error('Registration deadline has passed for ' + id + ' - ' + session + '.');
        }
        prepared.push({ id, name: employee.name, session });
      });
    });

    const existingKeys = getActiveRegistrationKeys_();
    prepared.forEach(item => {
      const key = registrationKey_(payload.serviceDate, item.id, item.session);
      if (existingKeys[key]) throw new Error(item.id + ' is already registered for ' + item.session + ' on ' + payload.serviceDate + '.');
    });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(APP.SHEETS.REGISTRATIONS);
    const groupId = 'GRP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const timestamp = new Date();
    const rows = prepared.map(item => [
      'MR-' + Utilities.getUuid().slice(0, 12).toUpperCase(),
      groupId,
      timestamp,
      payload.serviceDate,
      item.id,
      item.name,
      item.session,
      applicant.id,
      'REGISTERED',
      'PENDING',
      '',
      ''
    ]);
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    logActivity_(applicant.id, 'REGISTER', groupId, JSON.stringify({ serviceDate: payload.serviceDate, records: rows.length }));
    return {
      ok: true,
      groupId: groupId,
      applicantId: applicant.id,
      applicantName: applicant.name,
      serviceDate: payload.serviceDate,
      records: prepared.map(item => ({ employeeId: item.id, employeeName: item.name, session: item.session })),
      message: 'Registration successful. Show the beneficiary Employee ID at the food counter.'
    };
  } finally {
    lock.releaseLock();
  }
}

function createMessSession(pin) {
  const stored = PropertiesService.getScriptProperties().getProperty('MESS_PIN_HASH');
  if (!stored) throw new Error('Mess PIN has not been configured. Ask the spreadsheet administrator to set it.');
  if (sha256_(String(pin || '')) !== stored) throw new Error('Incorrect Mess PIN.');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('MESS_SESSION_' + token, '1', 21600);
  return { ok: true, token: token };
}

function getDashboardData(token, serviceDate, session, searchText) {
  requireMessSession_(token);
  if (!isAllowedServiceDate_(serviceDate)) throw new Error('Dashboard date must be today or tomorrow.');
  if (!['Breakfast', 'Lunch', 'Dinner'].includes(session)) throw new Error('Invalid meal session.');

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.REGISTRATIONS);
  const values = sh.getDataRange().getValues();
  const search = normalizeId_(searchText || '');
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (String(r[3]) !== serviceDate || String(r[6]) !== session || String(r[8]) !== 'REGISTERED') continue;
    if (search && !normalizeId_(r[4]).includes(search) && !normalizeId_(r[5]).toLowerCase().includes(search.toLowerCase())) continue;
    rows.push({
      registrationId: String(r[0]),
      employeeId: String(r[4]),
      employeeName: String(r[5]),
      applicantId: String(r[7]),
      servingStatus: String(r[9] || 'PENDING'),
      servedAt: r[10] ? Utilities.formatDate(new Date(r[10]), APP.TZ, 'dd-MMM-yyyy hh:mm a') : '',
      servedBy: String(r[11] || '')
    });
  }
  const served = rows.filter(x => x.servingStatus === 'SERVED').length;
  return { rows, total: rows.length, served, pending: rows.length - served };
}

function markMealServed(token, registrationId, staffId) {
  requireMessSession_(token);
  if (!staffId || !String(staffId).trim()) throw new Error('Enter the mess staff ID before marking food as served.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.REGISTRATIONS);
    const values = sh.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(registrationId)) {
        if (String(values[i][8]) !== 'REGISTERED') throw new Error('This registration is not active.');
        if (String(values[i][9]) === 'SERVED') throw new Error('Food has already been marked as served.');
        const now = new Date();
        sh.getRange(i + 1, 10, 1, 3).setValues([['SERVED', now, String(staffId).trim()]]);
        logActivity_(String(staffId).trim(), 'FOOD_SERVED', registrationId, 'Meal marked as served.');
        return { ok: true };
      }
    }
    throw new Error('Registration record not found.');
  } finally {
    lock.releaseLock();
  }
}

function getEmployee_(employeeId) {
  const id = normalizeId_(employeeId);
  if (!id) return null;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.EMPLOYEES);
  if (!sh || sh.getLastRow() < 2) return null;
  const values = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < values.length; i++) {
    if (normalizeId_(values[i][0]) === id) {
      return {
        id: normalizeId_(values[i][0]),
        name: String(values[i][1] || ''),
        breakfast: values[i][2],
        lunch: values[i][3],
        dinner: values[i][4],
        status: values[i][5]
      };
    }
  }
  return null;
}

function getActiveRegistrationKeys_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.REGISTRATIONS);
  const values = sh.getDataRange().getValues();
  const keys = {};
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][8]) === 'REGISTERED') {
      keys[registrationKey_(String(values[i][3]), String(values[i][4]), String(values[i][6]))] = true;
    }
  }
  return keys;
}

function registrationKey_(date, employeeId, session) {
  return [date, normalizeId_(employeeId), session.toLowerCase()].join('|');
}

function isAllowedServiceDate_(isoDate) {
  const dates = getAppBootstrap();
  return isoDate === dates.today || isoDate === dates.tomorrow;
}

function getDeadline_(serviceDate, session) {
  const settings = getSettings_();
  const parts = serviceDate.split('-').map(Number);
  let date = new Date(parts[0], parts[1] - 1, parts[2], 0, 0, 0, 0);
  let settingKey;
  if (session === 'Breakfast') {
    date = addDays_(date, -1);
    settingKey = 'BREAKFAST_DEADLINE';
  } else if (session === 'Lunch') {
    settingKey = 'LUNCH_DEADLINE';
  } else {
    settingKey = 'DINNER_DEADLINE';
  }
  const hm = String(settings[settingKey] || (session === 'Breakfast' ? '23:00' : session === 'Lunch' ? '09:30' : '14:30')).split(':').map(Number);
  date.setHours(hm[0], hm[1], 0, 0);
  return date;
}

function getSettings_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.SETTINGS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(r => { if (r[0]) out[r[0]] = r[1]; });
  return out;
}

function isActive_(value) {
  return ['ACTIVE', 'YES', 'Y', 'TRUE'].includes(String(value || '').trim().toUpperCase());
}

function isYes_(value) {
  return ['YES', 'Y', 'TRUE', '1'].includes(String(value || '').trim().toUpperCase());
}

function normalizeId_(value) {
  return String(value || '').trim().toUpperCase();
}

function formatDate_(date) {
  return Utilities.formatDate(date, APP.TZ, 'yyyy-MM-dd');
}

function addDays_(date, days) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  d.setDate(d.getDate() + days);
  return d;
}

function requireMessSession_(token) {
  if (!token || CacheService.getScriptCache().get('MESS_SESSION_' + token) !== '1') {
    throw new Error('Mess dashboard session expired. Please sign in again.');
  }
}

function sha256_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function logActivity_(actorId, action, referenceId, details) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP.SHEETS.LOG);
  if (sh) sh.appendRow([new Date(), actorId, action, referenceId, details]);
}
