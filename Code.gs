// ============================================================
// CLIQUE DANCE STUDIO — Booking System Backend
// Google Apps Script (Code.gs)
// Deploy as: Web App > Execute as Me > Anyone can access
// ============================================================

// ── CONFIG ──────────────────────────────────────────────────
const SPREADSHEET_ID  = 'YOUR_SPREADSHEET_ID_HERE';
const DRIVE_FOLDER_ID = 'YOUR_DRIVE_FOLDER_ID_HERE';
const BOOKING_TOKEN   = 'clique-2026-baguio'; // Must match index.html

const TABS = {
  scheduleA: 'Schedule_A',
  bookingsA: 'Bookings_A',
  scheduleB: 'Schedule_B',
  bookingsB: 'Bookings_B',
  settings:  'Settings',
};

// ── CORS HELPER ─────────────────────────────────────────────
function corsResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── TOKEN CHECK ──────────────────────────────────────────────
// Rejects requests that don't include the shared secret
function isValidToken(token) {
  return token === BOOKING_TOKEN;
}

// ── SANITIZE ─────────────────────────────────────────────────
// Strips leading characters that Google Sheets treats as formulas
// Prevents CSV/formula injection when data is written to cells
function sanitize(val) {
  if (!val) return '';
  return String(val).replace(/^[=+\-@|]/, '').trim();
}

// ── ROUTER ──────────────────────────────────────────────────
function doGet(e) {
  if (!isValidToken(e.parameter.token)) {
    return corsResponse({ error: 'Unauthorized' });
  }

  const action = e.parameter.action;
  if (action === 'getSlots')    return handleGetSlots(e);
  if (action === 'getSchedule') return handleGetSchedule(e);

  return corsResponse({ error: 'Unknown action' });
}

function doPost(e) {
  try {
    const data   = JSON.parse(e.postData.contents);
    if (!isValidToken(data.token)) {
      return corsResponse({ error: 'Unauthorized' });
    }
    const action = data.action;
    if (action === 'submitBooking') return handleSubmitBooking(data);
    return corsResponse({ error: 'Unknown action' });
  } catch (err) {
    return corsResponse({ error: err.message });
  }
}

// ── GET: SLOTS ───────────────────────────────────────────────
function handleGetSlots(e) {
  const studio  = e.parameter.studio;
  const dateStr = e.parameter.date;

  if (!studio || !dateStr) return corsResponse({ error: 'Missing studio or date' });

  const ss           = SpreadsheetApp.openById(SPREADSHEET_ID);
  const scheduleTab  = studio === 'A' ? TABS.scheduleA : TABS.scheduleB;
  const bookingsTab  = studio === 'A' ? TABS.bookingsA : TABS.bookingsB;

  const classes  = getClasses(ss, scheduleTab, dateStr);
  const bookings = getBookings(ss, bookingsTab, dateStr);

  return corsResponse({ classes, bookings });
}

function getClasses(ss, tabName, dateStr) {
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) return [];

  const data    = sheet.getDataRange().getValues();
  const results = [];

  for (let i = 1; i < data.length; i++) {
    const row     = data[i];
    const rowDate = formatDate(row[0]);
    if (!rowDate) continue;

    results.push({
      date:      rowDate,
      start:     row[1],
      end:       row[2],
      className: row[3],
      type:      'class',
    });
  }

  return results;
}

function getBookings(ss, tabName, dateStr) {
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) return [];

  const data    = sheet.getDataRange().getValues();
  if (data.length < 2) return [];

  const results = [];

  for (let i = 1; i < data.length; i++) {
    const row     = data[i];
    const rowDate = formatDate(row[4]);
    if (!rowDate) continue;

    const status = (row[10] || '').toString().trim().toLowerCase();
    if (status === 'rejected') continue;

    results.push({
      id:     row[0],
      date:   rowDate,
      start:  row[5],
      end:    row[6],
      status: status || 'pending',
      type:   'booking',
    });
  }

  return results;
}

// ── GET: SCHEDULE ────────────────────────────────────────────
function handleGetSchedule(e) {
  const studio = e.parameter.studio;
  if (!studio) return corsResponse({ error: 'Missing studio' });

  const ss      = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tabName = studio === 'A' ? TABS.scheduleA : TABS.scheduleB;
  const sheet   = ss.getSheetByName(tabName);
  if (!sheet) return corsResponse({ error: 'Tab not found' });

  return corsResponse({ schedule: sheet.getDataRange().getValues() });
}

// ── POST: SUBMIT BOOKING ─────────────────────────────────────
function handleSubmitBooking(data) {
  const {
    studio, name, contact, instagramOrEmail,
    date, startTime, endTime, numberOfPeople,
    fileData, fileName, fileType, paymentType,
  } = data;

  if (!studio || !name || !date || !startTime || !endTime || !fileData) {
    return corsResponse({ success: false, error: 'Missing required fields' });
  }

  // 1. Capacity check
  const capacity = studio === 'A' ? 40 : 6;
  if (parseInt(numberOfPeople) > capacity) {
    return corsResponse({
      success: false,
      error: `Studio ${studio} can only accommodate ${capacity} people.`,
    });
  }

  // 2. Conflict check (race condition guard — re-checks at write time)
  const conflict = checkConflict(studio, date, startTime, endTime);
  if (conflict) {
    return corsResponse({ success: false, error: 'That slot was just booked by someone else. Please choose another time.' });
  }

  // 3. Sanitize all text fields before writing
  const safeName    = sanitize(name);
  const safeContact = sanitize(contact);
  const safeEmail   = sanitize(instagramOrEmail);

  // 4. Upload payment proof to Drive
  const driveLink = uploadToDrive(fileData, fileName, fileType, safeName, date, studio);

  // 5. Generate reference number
  const now       = new Date();
  const ref       = 'CLIQUE-' + now.getFullYear()
    + String(now.getMonth()+1).padStart(2,'0')
    + String(now.getDate()).padStart(2,'0')
    + '-' + Math.random().toString(36).slice(2,6).toUpperCase();

  // 6. Log to Sheets
  logBooking({
    ref, studio,
    name: safeName, contact: safeContact, email: safeEmail,
    date, startTime, endTime, numberOfPeople,
    driveLink, paymentType,
  });

  // 7. Send confirmation email to client
  sendConfirmationEmail({
    ref, email: safeEmail, name: safeName,
    studio, date, startTime, endTime,
    numberOfPeople, paymentType,
    rate: studio === 'A' ? 700 : 500,
  });

  return corsResponse({ success: true, bookingId: ref });
}

// ── CONFLICT CHECK ───────────────────────────────────────────
function checkConflict(studio, date, startTime, endTime) {
  const ss          = SpreadsheetApp.openById(SPREADSHEET_ID);
  const scheduleTab = studio === 'A' ? TABS.scheduleA : TABS.scheduleB;
  const bookingsTab = studio === 'A' ? TABS.bookingsA : TABS.bookingsB;

  const classes  = getClasses(ss, scheduleTab, date);
  const bookings = getBookings(ss, bookingsTab, date);

  const all = [...classes, ...bookings].filter(s => s.date === date);

  for (const slot of all) {
    if (timesOverlap(startTime, endTime, slot.start, slot.end)) return true;
  }

  return false;
}

function timesOverlap(s1, e1, s2, e2) {
  const toMins = t => { const [h, m] = t.toString().split(':').map(Number); return h*60+m; };
  return toMins(s1) < toMins(e2) && toMins(e1) > toMins(s2);
}

// ── DRIVE UPLOAD ─────────────────────────────────────────────
function uploadToDrive(base64Data, fileName, fileType, clientName, date, studio) {
  const folder    = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const safeClient = clientName.replace(/[^a-zA-Z0-9]/g, '_');
  const cleanName  = `Studio${studio}_${date}_${safeClient}_${fileName}`;

  const decoded = Utilities.base64Decode(base64Data);
  const blob    = Utilities.newBlob(decoded, fileType, cleanName);
  const file    = folder.createFile(blob);

  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

// ── LOG BOOKING ──────────────────────────────────────────────
function logBooking({ ref, studio, name, contact, email, date, startTime, endTime, numberOfPeople, driveLink, paymentType }) {
  const ss      = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tabName = studio === 'A' ? TABS.bookingsA : TABS.bookingsB;
  const sheet   = ss.getSheetByName(tabName);

  sheet.appendRow([
    ref,
    name,
    contact,
    email,
    date,
    startTime,
    endTime,
    numberOfPeople,
    driveLink,
    new Date(),
    'pending',
    paymentType || 'dp',
  ]);
}

// ── CONFIRMATION EMAIL ────────────────────────────────────────
function sendConfirmationEmail({ ref, email, name, studio, date, startTime, endTime, numberOfPeople, paymentType, rate }) {
  if (!email || !email.includes('@')) return; // Guard: only send if valid email

  const studioName  = studio === 'A' ? 'Studio A (40 pax)' : 'Studio B (6 pax)';
  const hrs         = (toMins(endTime) - toMins(startTime)) / 60;
  const total       = rate * hrs;
  const dp          = Math.ceil(total * 0.2);
  const payLabel    = paymentType === 'full'
    ? `Full Payment: ₱${total.toLocaleString()}`
    : `Downpayment (20%): ₱${dp.toLocaleString()} — Balance of ₱${Math.floor(total*0.8).toLocaleString()} due on the day`;

  function toMins(t) { const [h,m] = t.toString().split(':').map(Number); return h*60+m; }

  const subject = `[${ref}] Booking Request Received — Clique Dance Studio`;

  const body = `Hi ${name},

We've received your booking request. Here's a summary:

Reference Number : ${ref}
Studio           : ${studioName}
Date             : ${date}
Time             : ${startTime} – ${endTime}
People           : ${numberOfPeople}
${payLabel}

What happens next:
We'll review your payment proof and send a confirmation once verified. This usually takes within 24 hours.

If you have questions, message us on Facebook or Instagram @cliquestudio.ph.

Thank you!
— Clique Dance Studio, Baguio City

---
This is an automated message. Please do not reply to this email.`;

  try {
    MailApp.sendEmail({ to: email, subject: subject, body: body });
  } catch(e) {
    Logger.log('Email send failed: ' + e.message);
  }
}

// ── UTILITY ──────────────────────────────────────────────────
function formatDate(value) {
  if (!value) return null;
  try {
    const d = new Date(value);
    if (isNaN(d)) return null;
    return d.getFullYear() + '-'
      + String(d.getMonth()+1).padStart(2,'0') + '-'
      + String(d.getDate()).padStart(2,'0');
  } catch { return null; }
}

// ── SHEET SETUP ───────────────────────────────────────────────
// Run ONCE manually from the Apps Script editor
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const scheduleHeaders = ['Date', 'Start Time', 'End Time', 'Class Name'];
  const bookingHeaders  = [
    'Reference', 'Name', 'Contact', 'Email',
    'Date', 'Start Time', 'End Time', 'Number of People',
    'Payment Proof (Drive Link)', 'Submitted At', 'Status', 'Payment Type',
  ];

  const tabs = [
    { name: TABS.scheduleA, headers: scheduleHeaders },
    { name: TABS.bookingsA, headers: bookingHeaders },
    { name: TABS.scheduleB, headers: scheduleHeaders },
    { name: TABS.bookingsB, headers: bookingHeaders },
  ];

  tabs.forEach(({ name, headers }) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    sheet.clearContents();
    sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  });

  const settingsData = [
    ['Setting','Value'],
    ['Studio A Capacity',40],
    ['Studio B Capacity',6],
    ['Operating Hours Start','08:00'],
    ['Operating Hours End','24:00'],
    ['Slot Interval (minutes)',60],
  ];
  let s = ss.getSheetByName(TABS.settings);
  if (!s) s = ss.insertSheet(TABS.settings);
  s.clearContents();
  s.getRange(1,1,settingsData.length,2).setValues(settingsData);
  s.getRange(1,1,1,2).setFontWeight('bold');

  Logger.log('All tabs created successfully.');
}
