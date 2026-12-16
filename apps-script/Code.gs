/**
 * @OnlyCurrentDoc  – limits this script's access to this one spreadsheet only.
 */

/**
 * Kuppana Traders – Enquiry storage (Google Sheets + Apps Script)
 *
 * All enquiries are stored in ONE Google Sheet (tab "Enquiries").
 * The admin email and password are NOT in the website code; they live in
 * this script's Script Properties, which only the Google account owner can see.
 *
 * SETUP (one time, signed in as kuppanatraderss@gmail.com):
 *  1. Create a new Google Sheet named "Kuppana Enquiries".
 *  2. In the sheet: Extensions > Apps Script. Delete the sample code and paste this whole file. Save.
 *  3. Project Settings (gear icon) > Script Properties > Add:
 *        ADMIN_EMAIL     = kuppanatraderss@gmail.com
 *        ADMIN_PASSWORD  = <your admin password>
 *  4. Deploy > New deployment > type "Web app":
 *        Execute as: Me      Who has access: Anyone
 *     Click Deploy, allow the permissions, and copy the Web app URL (ends with /exec).
 *  5. Paste that URL into index.html:  const ENQUIRY_API_URL = '...';
 *
 * After changing this code later, use Deploy > Manage deployments > Edit > New version,
 * so the same URL keeps working.
 */

const SHEET_NAME = 'Enquiries';
const HEADERS = [
  'Submitted At', 'Name', 'Mobile', 'Acres', 'Tree Age (Years)', 'Quoting Amount (Rs)',
  'Address', 'Latitude', 'Longitude', 'Google Maps Link'
];
const MAX_FAILED_LOGINS = 8;          // per 15 minutes, then logins are paused
const LOCKOUT_SECONDS = 15 * 60;

function doGet() {
  return json({ ok: true, service: 'Kuppana Traders enquiries' });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json({ ok: false, error: 'Bad request' });
  }
  if (body.action === 'submit') return submit(body.data || {});
  if (body.action === 'list') return list(body.email, body.password);
  return json({ ok: false, error: 'Unknown action' });
}

/* ---------- Public: save an enquiry ---------- */
function submit(d) {
  if (d.website) return json({ ok: true }); // honeypot field filled => bot, silently ignore

  const mobile = String(d.mobile || '').replace(/[\s-]/g, '');
  if (!/^(\+?91)?[6-9]\d{9}$/.test(mobile)) return json({ ok: false, error: 'Please enter a valid 10-digit mobile number.' });

  const acres = toNum(d.acres), age = toNum(d.age), amount = toNum(d.amount);
  const lat = toNum(d.lat), lng = toNum(d.lng);
  if (acres === null || acres <= 0 || acres > 100000) return json({ ok: false, error: 'Please enter the land size in acres.' });
  if (age === null || age < 0 || age > 100) return json({ ok: false, error: 'Please enter the tree age in years.' });
  if (amount === null || amount < 0) return json({ ok: false, error: 'Please enter your quoting amount.' });
  if (lat === null || lng === null || Math.abs(lat) > 90 || Math.abs(lng) > 180) return json({ ok: false, error: 'Please mark the land location on the map.' });
  const address = clean(d.address, 500);
  if (!address) return json({ ok: false, error: 'Please enter the address.' });

  const mapLink = 'https://www.google.com/maps?q=' + lat + ',' + lng;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet().appendRow([
      new Date(), clean(d.name, 100), "'" + mobile, acres, age, amount,
      address, lat, lng, mapLink
    ]);
  } finally {
    lock.releaseLock();
  }
  return json({ ok: true });
}

/* ---------- Admin: list enquiries (password checked here, server-side) ---------- */
function list(email, password) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('failedLogins') || 0);
  if (fails >= MAX_FAILED_LOGINS) return json({ ok: false, error: 'Too many failed attempts. Try again in 15 minutes.' });

  const props = PropertiesService.getScriptProperties();
  const okEmail = String(props.getProperty('ADMIN_EMAIL') || '').trim().toLowerCase();
  const okPass = String(props.getProperty('ADMIN_PASSWORD') || '');
  if (!okEmail || !okPass) return json({ ok: false, error: 'Admin login is not set up yet (Script Properties).' });

  const emailMatch = String(email || '').trim().toLowerCase() === okEmail;
  const passMatch = safeEqual(String(password || ''), okPass);
  if (!emailMatch || !passMatch) {
    cache.put('failedLogins', String(fails + 1), LOCKOUT_SECONDS);
    return json({ ok: false, error: 'Incorrect email or password.' });
  }

  const sheet = getSheet();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1).map(function (r) {
    return {
      submittedAt: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: String(r[1] || ''),
      mobile: String(r[2] || '').replace(/^'/, ''),
      acres: r[3], age: r[4], amount: r[5],
      address: String(r[6] || ''),
      lat: r[7], lng: r[8], mapLink: String(r[9] || '')
    };
  }).reverse(); // newest first
  return json({ ok: true, rows: rows });
}

/* ---------- Helpers ---------- */
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function toNum(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(v);
  return isFinite(n) ? n : null;
}

// Strip control chars, limit length, and stop spreadsheet formula injection.
function clean(v, max) {
  let s = String(v || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function safeEqual(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
