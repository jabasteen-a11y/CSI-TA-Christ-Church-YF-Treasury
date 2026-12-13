/**
 * CSITA Christ Church — Treasury Ledger (multi-user)
 * Apps Script backend. Deploy as a Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 * (Security is now handled by app-level login + session tokens below,
 * NOT by the "Only myself" Apps Script restriction — that restriction
 * would block every user except you from ever logging in.)
 *
 * Sheets (auto-created on first run if missing):
 *   Ledger, Categories, Budget, Users
 */

const SHEET_LEDGER = 'Ledger';
const SHEET_CATEGORIES = 'Categories';
const SHEET_BUDGET = 'Budget';
const SHEET_USERS = 'Users';
const SHEET_EVENTS = 'Events';
const SHEET_EVENT_ENTRIES = 'EventEntries';

const LEDGER_HEADERS = [
  'ID', 'Date', 'Type', 'Category', 'SubCategory', 'Description',
  'Amount', 'PaymentMode', 'Reference', 'EnteredOn', 'BillStatus', 'BillFileUrl'
];
const CATEGORY_HEADERS = ['Type', 'Category'];
const BUDGET_HEADERS = ['Year', 'Category', 'BudgetedAmount'];
const USER_HEADERS = ['Username', 'PasswordHash', 'Role', 'CreatedOn'];
const EVENT_HEADERS = ['ID', 'Name', 'StartDate', 'EndDate', 'Status', 'CreatedOn'];
const EVENT_ENTRY_HEADERS = [
  'ID', 'EventID', 'Date', 'Type', 'Description', 'Amount',
  'PaymentMode', 'Reference', 'EnteredOn', 'BillStatus', 'BillFileUrl'
];

const SESSION_DURATION_MS = 12 * 60 * 60 * 1000; // 12 hours

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet_(name, headers) {
  const ss = getSS_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    return sheet;
  }
  // migrate: if this sheet already existed (from before a header was added),
  // append any missing headers as new columns so old data is never disturbed.
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const missing = headers.filter(h => existingHeaders.indexOf(h) === -1);
  if (missing.length > 0) {
    sheet.getRange(1, existingHeaders.length + 1, 1, missing.length).setValues([missing]);
  }
  return sheet;
}

function sheetToObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  const rows = values.slice(1);
  return rows
    .filter(row => row.some(cell => cell !== '' && cell !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
}

function jsonOut_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Password hashing ---------------- */

function hashPassword_(password) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  return raw.map(b => ((b < 0 ? b + 256 : b).toString(16).padStart(2, '0'))).join('');
}

/* ---------------- Bill file uploads (stored in Google Drive) ---------------- */

const BILL_DRIVE_FOLDER_NAME = 'CSITA Treasury Bills';

function getOrCreateBillFolder_() {
  const folders = DriveApp.getFoldersByName(BILL_DRIVE_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(BILL_DRIVE_FOLDER_NAME);
}

/**
 * Saves a base64-encoded bill file to a dedicated Drive folder and returns a
 * shareable view link. Sharing is set to "anyone with the link can view" so
 * logged-in dashboard users can open it — this does not make it publicly
 * searchable or listed, only reachable if someone has the exact link.
 */
function saveBillFile_(base64Data, fileName, mimeType) {
  if (!base64Data) return '';
  const folder = getOrCreateBillFolder_();
  const decoded = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', fileName || ('bill_' + Date.now()));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

/**
 * Moves previously-uploaded bill file(s) to Trash, given the Drive URL(s) stored on
 * the ledger/event row. A row can hold several URLs (one per page of a multi-page
 * bill), separated by whitespace/newlines. Safe to call with an empty value, and safe
 * if a file was already removed — never blocks the entry deletion itself.
 */
function deleteBillFileByUrl_(url) {
  if (!url) return;
  String(url).split(/\s+/).forEach(u => {
    try {
      const match = u.match(/[-\w]{25,}/); // pulls the file ID out of the Drive URL
      if (match) DriveApp.getFileById(match[0]).setTrashed(true);
    } catch (err) {
      // file already gone, or some other transient issue — not worth failing the delete over
    }
  });
}

/**
 * Works out the bill link(s) for an add/update request. The frontend uploads each
 * page first (action uploadBillPage) and sends the resulting links as billFileUrls;
 * a single inline billFileBase64 is still accepted for backward compatibility.
 * Only files that live in this app's bill folder are accepted, so a request can't
 * attach (or later trash) some unrelated Drive file.
 * Returns { url: '<links joined by newline>', warning: '' }.
 */
function billFromBody_(body) {
  if (Array.isArray(body.billFileUrls) && body.billFileUrls.length) {
    try {
      const folderId = getOrCreateBillFolder_().getId();
      const clean = body.billFileUrls.map(u => String(u).trim()).filter(Boolean);
      clean.forEach(u => {
        const m = u.match(/[-\w]{25,}/);
        if (!/^https:\/\/drive\.google\.com\//.test(u) || !m) throw new Error('Invalid bill link.');
        const parents = DriveApp.getFileById(m[0]).getParents();
        let inFolder = false;
        while (parents.hasNext()) { if (parents.next().getId() === folderId) { inFolder = true; break; } }
        if (!inFolder) throw new Error('Bill file is not in the bills folder.');
      });
      return { url: clean.join('\n'), warning: '' };
    } catch (err) {
      return { url: '', warning: err.message };
    }
  }
  if (body.billFileBase64) {
    try {
      return { url: saveBillFile_(body.billFileBase64, body.billFileName, body.billFileMimeType), warning: '' };
    } catch (err) {
      return { url: '', warning: err.message };
    }
  }
  return { url: '', warning: '' };
}

/**
 * Run this ONCE from the Apps Script editor (select seedDefaultAdmin from
 * the function dropdown, click Run) to create the first admin account.
 * Default login: username "admin", password "ChangeMe123!"
 * Log in with these once the frontend is live, then immediately go to the
 * Users tab (as admin) and change/replace this account.
 * Safe to run again later — it skips creation if "admin" already exists.
 */
function seedDefaultAdmin() {
  const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
  const values = s.getDataRange().getValues();
  const exists = values.slice(1).some(r => r[0] === 'admin');
  if (exists) {
    Logger.log('An "admin" user already exists — skipping.');
    return;
  }
  s.appendRow(['admin', hashPassword_('ChangeMe123!'), 'admin', new Date()]);
  Logger.log('Default admin created — username: admin / password: ChangeMe123!. Change this after first login.');
}

/* ---------------- Sessions ---------------- */

function createSession_(username, role) {
  const token = Utilities.getUuid();
  const payload = JSON.stringify({ username: username, role: role, expires: Date.now() + SESSION_DURATION_MS });
  PropertiesService.getScriptProperties().setProperty('SESSION_' + token, payload);
  return token;
}

function getSession_(token) {
  if (!token) return null;
  const raw = PropertiesService.getScriptProperties().getProperty('SESSION_' + token);
  if (!raw) return null;
  const data = JSON.parse(raw);
  if (Date.now() > data.expires) {
    PropertiesService.getScriptProperties().deleteProperty('SESSION_' + token);
    return null;
  }
  return data;
}

function requireSession_(token) {
  const session = getSession_(token);
  if (!session) throw new Error('Not logged in, or your session expired. Please log in again.');
  return session;
}

function requireAdmin_(token) {
  const session = requireSession_(token);
  if (session.role !== 'admin') throw new Error('Admin access required for this action.');
  return session;
}

/* ---------------- GET (reads) ---------------- */

function doGet(e) {
  try {
    const action = (e.parameter.action || 'all');
    const token = e.parameter.token;

    if (action === 'verifySession') {
      const session = getSession_(token);
      return jsonOut_({ ok: !!session, username: session ? session.username : null, role: session ? session.role : null });
    }

    // every other read requires a valid, logged-in session
    requireSession_(token);

    const ledgerSheet = getOrCreateSheet_(SHEET_LEDGER, LEDGER_HEADERS);
    const categorySheet = getOrCreateSheet_(SHEET_CATEGORIES, CATEGORY_HEADERS);
    const budgetSheet = getOrCreateSheet_(SHEET_BUDGET, BUDGET_HEADERS);

    if (action === 'ledger') {
      return jsonOut_({ ok: true, data: sheetToObjects_(ledgerSheet) });
    }
    if (action === 'categories') {
      return jsonOut_({ ok: true, data: sheetToObjects_(categorySheet) });
    }
    if (action === 'budget') {
      return jsonOut_({ ok: true, data: sheetToObjects_(budgetSheet) });
    }
    if (action === 'listUsers') {
      requireAdmin_(token);
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const users = sheetToObjects_(s).map(u => ({ Username: u.Username, Role: u.Role, CreatedOn: u.CreatedOn }));
      return jsonOut_({ ok: true, data: users });
    }
    if (action === 'events') {
      const s = getOrCreateSheet_(SHEET_EVENTS, EVENT_HEADERS);
      return jsonOut_({ ok: true, data: sheetToObjects_(s) });
    }
    if (action === 'eventEntries') {
      const s = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const all = sheetToObjects_(s);
      const entries = e.parameter.eventId ? all.filter(r => r.EventID === e.parameter.eventId) : all;
      return jsonOut_({ ok: true, data: entries });
    }

    // Fetches each billed expense's file from Drive (as a thumbnail/image
    // blob, base64-encoded) so the frontend can embed them into a single
    // "PDF with Bills" download. Done server-side because Drive's file
    // content isn't reachable from the browser due to CORS.
    if (action === 'eventBillBlobs') {
      const s = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const all = sheetToObjects_(s);
      const billed = all
        .filter(r => r.EventID === e.parameter.eventId && r.Type === 'Expense' && r.BillFileUrl)
        .sort((a, b) => new Date(a.Date) - new Date(b.Date));

      const bills = [];
      billed.forEach(r => {
        const urls = String(r.BillFileUrl).split(/\s+/).filter(Boolean);
        urls.forEach((u, idx) => {
          const base = {
            date: r.Date, description: r.Description || '', amount: r.Amount, url: u,
            page: idx + 1, pages: urls.length
          };
          try {
            const match = u.match(/[-\w]{25,}/);
            if (!match) { bills.push(Object.assign(base, { error: true })); return; }
            const file = DriveApp.getFileById(match[0]);
            const mt = file.getMimeType();

            let blob = null;
            // images: full-resolution file (thumbnails are tiny). Files over ~3 MB fall
            // back to the thumbnail so the response stays a sensible size.
            if (mt && mt.indexOf('image/') === 0 && file.getSize() <= 3 * 1024 * 1024) {
              blob = file.getBlob();
            }
            if (!blob) {
              try { blob = file.getThumbnail(); } catch (thumbErr) { blob = null; } // PDFs (first page) / oversized images
            }
            if (!blob && mt && mt.indexOf('image/') === 0) blob = file.getBlob();
            if (!blob) { bills.push(Object.assign(base, { error: true })); return; }

            bills.push(Object.assign(base, {
              mimeType: blob.getContentType(),
              base64: Utilities.base64Encode(blob.getBytes())
            }));
          } catch (err) {
            bills.push(Object.assign(base, { error: true }));
          }
        });
      });

      return jsonOut_({ ok: true, data: bills });
    }

    // default: everything the dashboard needs in one call
    const eventsSheet = getOrCreateSheet_(SHEET_EVENTS, EVENT_HEADERS);
    return jsonOut_({
      ok: true,
      ledger: sheetToObjects_(ledgerSheet),
      categories: sheetToObjects_(categorySheet),
      budget: sheetToObjects_(budgetSheet),
      events: sheetToObjects_(eventsSheet)
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

/* ---------------- POST (writes) ---------------- */

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'login') {
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const users = sheetToObjects_(s);
      const user = users.find(u => u.Username === body.username);
      if (!user || user.PasswordHash !== hashPassword_(body.password)) {
        return jsonOut_({ ok: false, error: 'Invalid username or password.' });
      }
      const token = createSession_(user.Username, user.Role);
      return jsonOut_({ ok: true, token: token, username: user.Username, role: user.Role });
    }

    if (action === 'logout') {
      if (body.token) PropertiesService.getScriptProperties().deleteProperty('SESSION_' + body.token);
      return jsonOut_({ ok: true });
    }

    // everything below requires a valid session
    const session = requireSession_(body.token);

    // One page (or one whole small file) of a bill. The frontend calls this once per
    // page so no single request ever has to carry a large PDF.
    if (action === 'uploadBillPage') {
      if (!body.billFileBase64) return jsonOut_({ ok: false, error: 'No file data received.' });
      try {
        return jsonOut_({ ok: true, url: saveBillFile_(body.billFileBase64, body.billFileName, body.billFileMimeType) });
      } catch (err) {
        return jsonOut_({ ok: false, error: 'Could not save the file to Drive: ' + err.message });
      }
    }

    // Cleans up pages that were uploaded but whose entry was never saved.
    if (action === 'discardBillFiles') {
      const folderId = getOrCreateBillFolder_().getId();
      (body.urls || []).forEach(u => {
        try {
          const m = String(u).match(/[-\w]{25,}/);
          if (!m) return;
          const f = DriveApp.getFileById(m[0]);
          const parents = f.getParents();
          while (parents.hasNext()) { if (parents.next().getId() === folderId) { f.setTrashed(true); break; } }
        } catch (err) { /* already gone */ }
      });
      return jsonOut_({ ok: true });
    }

    if (action === 'changePassword') {
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === session.username) {
          if (values[i][1] !== hashPassword_(body.currentPassword)) {
            return jsonOut_({ ok: false, error: 'Current password is incorrect.' });
          }
          s.getRange(i + 1, 2).setValue(hashPassword_(body.newPassword));
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'User not found.' });
    }

    if (action === 'addUser') {
      requireAdmin_(body.token);
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const values = s.getDataRange().getValues();
      const exists = values.slice(1).some(r => r[0] === body.username);
      if (exists) return jsonOut_({ ok: false, error: 'That username already exists.' });
      if (!body.username || !body.password) return jsonOut_({ ok: false, error: 'Username and password are required.' });
      s.appendRow([body.username, hashPassword_(body.password), body.role || 'user', new Date()]);
      return jsonOut_({ ok: true });
    }

    if (action === 'deleteUser') {
      requireAdmin_(body.token);
      if (body.username === session.username) {
        return jsonOut_({ ok: false, error: "You can't delete the account you're logged in as." });
      }
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.username) {
          s.deleteRow(i + 1);
          break;
        }
      }
      return jsonOut_({ ok: true });
    }

    if (action === 'resetUserPassword') {
      requireAdmin_(body.token);
      const s = getOrCreateSheet_(SHEET_USERS, USER_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.username) {
          s.getRange(i + 1, 2).setValue(hashPassword_(body.newPassword));
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'User not found.' });
    }

    if (action === 'addEntry') {
      const s = getOrCreateSheet_(SHEET_LEDGER, LEDGER_HEADERS);
      const id = Utilities.getUuid();
      let billFileUrl = '';
      let billUploadWarning = '';
      if (body.type === 'Expense' && body.billStatus === 'With Bill') {
        const nb = billFromBody_(body);
        billFileUrl = nb.url;
        if (nb.warning) billUploadWarning = 'Entry saved, but the bill file could not be uploaded: ' + nb.warning;
      }
      const rowObj = {
        ID: id,
        Date: body.date,
        Type: body.type,
        Category: body.category,
        SubCategory: body.subCategory || '',
        Description: body.description || '',
        Amount: Number(body.amount),
        PaymentMode: body.paymentMode || '',
        Reference: body.reference || '',
        EnteredOn: new Date(),
        BillStatus: body.type === 'Expense' ? (body.billStatus || '') : '',
        BillFileUrl: billFileUrl
      };
      const headers = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
      const row = headers.map(h => (rowObj[h] !== undefined ? rowObj[h] : ''));
      s.appendRow(row);
      return jsonOut_({ ok: true, id: id, billFileUrl: billFileUrl, warning: billUploadWarning });
    }

    if (action === 'deleteEntry') {
      const s = getOrCreateSheet_(SHEET_LEDGER, LEDGER_HEADERS);
      const values = s.getDataRange().getValues();
      const headers = values[0];
      const billUrlCol = headers.indexOf('BillFileUrl');
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          if (billUrlCol !== -1 && values[i][billUrlCol]) {
            deleteBillFileByUrl_(values[i][billUrlCol]);
          }
          s.deleteRow(i + 1);
          break;
        }
      }
      return jsonOut_({ ok: true });
    }

    if (action === 'updateEntry') {
      const s = getOrCreateSheet_(SHEET_LEDGER, LEDGER_HEADERS);
      const values = s.getDataRange().getValues();
      const headers = values[0];
      const billUrlCol = headers.indexOf('BillFileUrl');
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          let billFileUrl = billUrlCol !== -1 ? (values[i][billUrlCol] || '') : '';
          let billUploadWarning = '';
          const isExpense = body.type === 'Expense';

          if (isExpense && body.billStatus === 'With Bill' && (body.billFileBase64 || (body.billFileUrls && body.billFileUrls.length))) {
            // a new bill was supplied — replace whatever was there before (only once the new one is safely in place)
            const nb = billFromBody_(body);
            if (nb.url) {
              if (billFileUrl) deleteBillFileByUrl_(billFileUrl);
              billFileUrl = nb.url;
            } else if (nb.warning) {
              billUploadWarning = 'Entry updated, but the new bill file could not be uploaded: ' + nb.warning;
            }
          } else if (!isExpense || body.billStatus === 'Without Bill') {
            // no longer an expense, or explicitly marked without a bill — drop any old file
            if (billFileUrl) {
              deleteBillFileByUrl_(billFileUrl);
              billFileUrl = '';
            }
          }

          const rowObj = {
            Date: body.date,
            Type: body.type,
            Category: body.category,
            SubCategory: body.subCategory || '',
            Description: body.description || '',
            Amount: Number(body.amount),
            PaymentMode: body.paymentMode || '',
            Reference: body.reference || '',
            BillStatus: isExpense ? (body.billStatus || '') : '',
            BillFileUrl: billFileUrl
          };
          headers.forEach((h, idx) => {
            if (h === 'ID' || h === 'EnteredOn') return; // never touched on edit
            if (rowObj[h] !== undefined) {
              s.getRange(i + 1, idx + 1).setValue(rowObj[h]);
            }
          });
          return jsonOut_({ ok: true, billFileUrl: billFileUrl, warning: billUploadWarning });
        }
      }
      return jsonOut_({ ok: false, error: 'Entry not found.' });
    }

    if (action === 'addCategory') {
      const s = getOrCreateSheet_(SHEET_CATEGORIES, CATEGORY_HEADERS);
      s.appendRow([body.type, body.category]);
      return jsonOut_({ ok: true });
    }

    if (action === 'deleteCategory') {
      const s = getOrCreateSheet_(SHEET_CATEGORIES, CATEGORY_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.type && values[i][1] === body.category) {
          s.deleteRow(i + 1);
          break;
        }
      }
      return jsonOut_({ ok: true });
    }

    if (action === 'setBudget') {
      const s = getOrCreateSheet_(SHEET_BUDGET, BUDGET_HEADERS);
      const values = s.getDataRange().getValues();
      let found = false;
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(body.year) && values[i][1] === body.category) {
          s.getRange(i + 1, 3).setValue(Number(body.amount));
          found = true;
          break;
        }
      }
      if (!found) {
        s.appendRow([body.year, body.category, Number(body.amount)]);
      }
      return jsonOut_({ ok: true });
    }

    /* ---- Events module (fully separate from the main Ledger) ---- */

    if (action === 'addEvent') {
      if (!body.name) return jsonOut_({ ok: false, error: 'Event name is required.' });
      const s = getOrCreateSheet_(SHEET_EVENTS, EVENT_HEADERS);
      const id = Utilities.getUuid();
      s.appendRow([id, body.name, body.startDate || '', body.endDate || '', 'Open', new Date()]);
      return jsonOut_({ ok: true, id: id });
    }

    if (action === 'setEventStatus') {
      const s = getOrCreateSheet_(SHEET_EVENTS, EVENT_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          s.getRange(i + 1, 5).setValue(body.status); // 'Open' or 'Closed'
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'Event not found.' });
    }

    if (action === 'deleteEvent') {
      requireAdmin_(body.token);
      const s = getOrCreateSheet_(SHEET_EVENTS, EVENT_HEADERS);
      const values = s.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          s.deleteRow(i + 1);
          break;
        }
      }
      // cascade: remove this event's entries too, and any bill files they had
      const es = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const evalues = es.getDataRange().getValues();
      const eHeaders = evalues[0];
      const eBillUrlCol = eHeaders.indexOf('BillFileUrl');
      for (let i = evalues.length - 1; i >= 1; i--) {
        if (evalues[i][1] === body.id) {
          if (eBillUrlCol !== -1 && evalues[i][eBillUrlCol]) {
            deleteBillFileByUrl_(evalues[i][eBillUrlCol]);
          }
          es.deleteRow(i + 1);
        }
      }
      return jsonOut_({ ok: true });
    }

    if (action === 'addEventEntry') {
      const s = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const id = Utilities.getUuid();
      let billFileUrl = '';
      let billUploadWarning = '';
      if (body.type === 'Expense' && body.billStatus === 'With Bill') {
        const nb = billFromBody_(body);
        billFileUrl = nb.url;
        if (nb.warning) billUploadWarning = 'Entry saved, but the bill file could not be uploaded: ' + nb.warning;
      }
      const rowObj = {
        ID: id,
        EventID: body.eventId,
        Date: body.date,
        Type: body.type, // 'Income-Advance', 'Income-Sponsor', 'Income-Sales', or 'Expense'
        Description: body.description || '',
        Amount: Number(body.amount),
        PaymentMode: body.paymentMode || '',
        Reference: body.reference || '',
        EnteredOn: new Date(),
        BillStatus: body.type === 'Expense' ? (body.billStatus || '') : '', // 'With Bill' / 'Without Bill'
        BillFileUrl: billFileUrl
      };
      const headers = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
      const row = headers.map(h => (rowObj[h] !== undefined ? rowObj[h] : ''));
      s.appendRow(row);
      return jsonOut_({ ok: true, id: id, billFileUrl: billFileUrl, warning: billUploadWarning });
    }

    if (action === 'updateEventEntry') {
      const s = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const values = s.getDataRange().getValues();
      const headers = values[0];
      const billUrlCol = headers.indexOf('BillFileUrl');
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          let billFileUrl = billUrlCol !== -1 ? (values[i][billUrlCol] || '') : '';
          let billUploadWarning = '';
          const isExpense = body.type === 'Expense';

          if (isExpense && body.billStatus === 'With Bill' && (body.billFileBase64 || (body.billFileUrls && body.billFileUrls.length))) {
            // a new bill was supplied — replace whatever was there before (only once the new one is safely in place)
            const nb = billFromBody_(body);
            if (nb.url) {
              if (billFileUrl) deleteBillFileByUrl_(billFileUrl);
              billFileUrl = nb.url;
            } else if (nb.warning) {
              billUploadWarning = 'Entry updated, but the new bill file could not be uploaded: ' + nb.warning;
            }
          } else if (!isExpense || body.billStatus === 'Without Bill') {
            if (billFileUrl) {
              deleteBillFileByUrl_(billFileUrl);
              billFileUrl = '';
            }
          }

          const rowObj = {
            Date: body.date,
            Type: body.type,
            Description: body.description || '',
            Amount: Number(body.amount),
            PaymentMode: body.paymentMode || '',
            Reference: body.reference || '',
            BillStatus: isExpense ? (body.billStatus || '') : '',
            BillFileUrl: billFileUrl
          };
          headers.forEach((h, idx) => {
            if (h === 'ID' || h === 'EventID' || h === 'EnteredOn') return; // never touched on edit
            if (rowObj[h] !== undefined) {
              s.getRange(i + 1, idx + 1).setValue(rowObj[h]);
            }
          });
          return jsonOut_({ ok: true, billFileUrl: billFileUrl, warning: billUploadWarning });
        }
      }
      return jsonOut_({ ok: false, error: 'Entry not found.' });
    }

    if (action === 'deleteEventEntry') {
      const s = getOrCreateSheet_(SHEET_EVENT_ENTRIES, EVENT_ENTRY_HEADERS);
      const values = s.getDataRange().getValues();
      const headers = values[0];
      const billUrlCol = headers.indexOf('BillFileUrl');
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.id) {
          if (billUrlCol !== -1 && values[i][billUrlCol]) {
            deleteBillFileByUrl_(values[i][billUrlCol]);
          }
          s.deleteRow(i + 1);
          break;
        }
      }
      return jsonOut_({ ok: true });
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

/**
 * Run this once manually from the Apps Script editor to seed default
 * categories so the dashboard isn't empty on first load. Safe to skip
 * and add categories from the UI instead.
 */
function seedDefaultCategories() {
  const s = getOrCreateSheet_(SHEET_CATEGORIES, CATEGORY_HEADERS);
  const defaults = [
    ['Income', 'Offerings'],
    ['Income', 'Tithes'],
    ['Income', 'Special Collections'],
    ['Income', 'Donations'],
    ['Income', 'Harvest Festival'],
    ['Income', 'Other Income'],
    ['Expense', 'Utilities'],
    ['Expense', 'Maintenance'],
    ['Expense', 'Sunday School Supplies'],
    ['Expense', 'Charity & Outreach'],
    ['Expense', 'Honorariums'],
    ['Expense', 'Office & Admin'],
    ['Expense', 'Other Expense']
  ];
  defaults.forEach(row => s.appendRow(row));
}
