/** Factory Bill Manager - Google Apps Script server. Run setup() once. */
var FACTORIES = ['MCIL', 'UCCL', 'UWL', 'USPL', 'MPPL'];
var BILL_COLS = ['id','createdAt','factory','vendor','billNo','billDate','dueDate','amount','urgent','note',
  'status','enteredBy','enteredByName','receivedAt','paidAt','ownerRemark','files','newForOwner','newForUser','payType','accountsAt','advanceId'];
var USER_COLS = ['username','name','role','factory','email','pin','active'];
var MAX_BYTES = 10 * 1024 * 1024;
var TYPES = ['application/pdf','image/jpeg','image/png','image/webp'];

function setup() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('FOLDER_ID')) {
    props.setProperty('FOLDER_ID', DriveApp.createFolder('Factory Bill Scans').getId());
  }
  var bills = ss.getSheetByName('Bills') || ss.insertSheet('Bills');
  bills.getRange('A:S').setNumberFormat('@');
  bills.getRange('H:H').setNumberFormat('#,##0.00');
  bills.getRange(1, 1, 1, BILL_COLS.length).setValues([BILL_COLS]);
  var users = ss.getSheetByName('Users') || ss.insertSheet('Users');
  users.getRange('A:G').setNumberFormat('@');
  if (users.getLastRow() < 2) {
    var rows = [USER_COLS, ['rakibzia','Owner','owner','ALL',Session.getEffectiveUser().getEmail(),newPin_(),'yes']];
    for (var i = 1; i <= 5; i++) rows.push(['user' + i, 'Sub user ' + i, 'staff', FACTORIES[i - 1], '', newPin_(), 'yes']);
    users.getRange(1, 1, rows.length, USER_COLS.length).setValues(rows);
  }
}
function newPin_() { return String(Math.floor(100000 + Math.random() * 900000)); }

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Factory Bills')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- data helpers ---------- */
function sheet_(name) {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(name);
}
function read_(name, cols) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues().map(function (r, i) {
    var o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = String(r[j]); });
    return o;
  });
}
function safe_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function writeBill_(b) {
  var row = BILL_COLS.map(function (c) { return c === 'amount' ? Number(b.amount) : safe_(b[c]); });
  room_(b._row).getRange(b._row, 1, 1, BILL_COLS.length).setValues([row]);
}
/* A new sheet has 1000 rows; add more before writing past the end. */
function room_(lastRow) {
  var sh = sheet_('Bills'), max = sh.getMaxRows();
  if (lastRow > max) sh.insertRowsAfter(max, lastRow - max + 500);
  return sh;
}

/* ---------- bulk entry: all rows are saved, or none ---------- */
function saveBills(token, factory, rows) {
  noAccounts_(auth_(token));
  var u = auth_(token);
  if (!(u.role === 'owner' || u.factory === 'ALL')) factory = u.factory;
  if (FACTORIES.indexOf(factory) < 0) throw new Error('Choose a factory.');
  if (!rows || !rows.length) throw new Error('Enter at least one bill.');
  if (rows.length > 500) throw new Error('Save 500 bills or fewer at a time.');
  return locked_(function () {
    var seen = {}, errors = [], ids = [], out = [], total = 0, urgent = 0, date = /^\d{4}-\d{2}-\d{2}$/;
    function key(v, n) { return JSON.stringify([v.toLowerCase(), n.toLowerCase()]); }
    read_('Bills', BILL_COLS).forEach(function (b) { if (b.status !== 'Deleted') seen[key(b.vendor, b.billNo)] = true; });
    rows.forEach(function (d) {
      var vendor = String(d.vendor || '').trim().slice(0, 120), billNo = String(d.billNo || '').trim().slice(0, 60);
      var amount = Number(d.amount), k = key(vendor, billNo), msg = '';
      if (!vendor || !billNo) msg = 'supplier and bill number are required';
      else if (!(amount > 0)) msg = 'amount must be more than 0';
      else if (!date.test(d.billDate) || (d.dueDate && !date.test(d.dueDate))) msg = 'check the dates';
      else if (seen[k]) msg = 'this bill is already entered';
      if (msg) return errors.push({ row: d.row, msg: msg });
      seen[k] = true; total += amount; if (d.urgent) urgent++;
      var b = { id: Utilities.getUuid(), createdAt: now_(), factory: factory, vendor: vendor, billNo: billNo,
        billDate: d.billDate, dueDate: d.dueDate, urgent: d.urgent ? 'yes' : '', note: String(d.note || '').slice(0, 500),
        status: 'Pending', enteredBy: u.username, enteredByName: u.name, receivedAt: '', paidAt: '', ownerRemark: '',
        files: '[]', newForOwner: u.role === 'owner' ? '' : 'yes', newForUser: '' };
      ids.push({ row: d.row, id: b.id });
      out.push(BILL_COLS.map(function (c) { return c === 'amount' ? amount : safe_(b[c]); }));
    });
    if (errors.length) return { saved: 0, errors: errors };
    var start = sheet_('Bills').getLastRow() + 1;
    room_(start + out.length - 1).getRange(start, 1, out.length, BILL_COLS.length).setValues(out);
    return { saved: out.length, errors: [], ids: ids };
  });
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy-MM-dd HH:mm'); }
function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { var out = fn(); SpreadsheetApp.flush(); return out; } finally { lock.releaseLock(); }
}

/* ---------- login ---------- */
function findUser_(username) {
  return read_('Users', USER_COLS).filter(function (u) {
    return u.username.toLowerCase() === username && u.active.toLowerCase() === 'yes';
  })[0];
}
function login(username, pin) {
  username = String(username || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache(), key = 'fail_' + username;
  var fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Too many wrong tries. Wait 15 minutes.');
  var u = findUser_(username);
  if (!u || !u.pin || u.pin !== String(pin).trim()) {
    cache.put(key, String(fails + 1), 900);
    throw new Error('Wrong username or PIN.');
  }
  cache.remove(key);
  var token = Utilities.getUuid();
  cache.put('s_' + token, username, 21600);
  return token;
}
function logout(token) { CacheService.getScriptCache().remove('s_' + token); }
function auth_(token) {
  var name = CacheService.getScriptCache().get('s_' + token);
  var u = name && findUser_(name);
  if (!u) throw new Error('SESSION');
  return u;
}
function canSee_(u, b) {
  if (u.role === 'accounts') return b.status === 'Paid' && b.payType === 'A/C Pay';
  return b.status !== 'Deleted' && (u.role === 'owner' || u.factory === 'ALL' || u.factory === b.factory);
}
function getBill_(u, id) {
  var b = read_('Bills', BILL_COLS).filter(function (x) { return x.id === id; })[0];
  if (!b || !canSee_(u, b)) throw new Error('Bill not found.');
  return b;
}
function public_(u, b) {
  var o = {};
  BILL_COLS.forEach(function (c) { o[c] = b[c]; });
  o.amount = Number(b.amount);
  o.files = JSON.parse(b.files || '[]').map(function (f) { return f.name; });
  if (u.role === 'owner') o.links = JSON.parse(b.files || '[]').map(function (f) { return 'https://drive.google.com/file/d/' + f.id + '/view'; });
  o.isNew = (u.role === 'owner' ? b.newForOwner : b.newForUser) === 'yes';
  if (u.role === 'accounts') o.isNew = false;
  return o;
}
function getData(token) {
  var u = auth_(token);
  if (u.role === 'owner') { report_(); locked_(pdfFile_); }
  return {
    me: { name: u.name, role: u.role, factory: u.factory },
    factories: u.role === 'owner' || u.factory === 'ALL' ? FACTORIES : [u.factory],
    bills: read_('Bills', BILL_COLS).filter(function (b) { return canSee_(u, b); })
      .map(function (b) { return public_(u, b); })
  };
}

/* The company logo: an image named logo.png or logo.jpg in the scan folder */
function getLogo() {
  try {
    var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    var names = ['logo.png', 'logo.jpg', 'logo.jpeg'];
    for (var i = 0; i < names.length; i++) {
      var found = folder.getFilesByName(names[i]);
      if (found.hasNext()) {
        var blob = found.next().getBlob();
        return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
      }
    }
  } catch (e) { console.log('Logo: ' + e); }
  return '';
}
/* Mother file view: user ID first, filled automatically */
function report_() {
  try {
    var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    if (ss.getSheetByName('Report')) return;
    ss.insertSheet('Report').getRange(1, 1).setFormula('=QUERY(Bills!A:O, "select L,C,D,E,H,K,B,N where A is not null and K <> \'Deleted\' label L \'ID\', C \'Factory\', D \'Supplier\', E \'Bill no\', H \'Amount\', K \'Status\', B \'Entered on\', N \'Received on\'", 1)');
  } catch (e) { console.log('Report: ' + e); }
}

/* ---------- bills ---------- */
function saveBill(token, d) {
  noAccounts_(auth_(token));
  var u = auth_(token);
  return locked_(function () {
    var all = read_('Bills', BILL_COLS);
    var factory = u.role === 'owner' || u.factory === 'ALL' ? String(d.factory) : u.factory;
    var vendor = String(d.vendor || '').trim().slice(0, 120), billNo = String(d.billNo || '').trim().slice(0, 60);
    var amount = Number(d.amount);
    var date = /^\d{4}-\d{2}-\d{2}$/;
    if (FACTORIES.indexOf(factory) < 0) throw new Error('Choose a factory.');
    if (!vendor || !billNo) throw new Error('Supplier and bill number are required.');
    if (!(amount > 0)) throw new Error('Amount must be more than 0.');
    if (!date.test(d.billDate) || (d.dueDate && !date.test(d.dueDate))) throw new Error('Check the dates.');
    var dup = all.some(function (b) {
      return b.status !== 'Deleted' && b.id !== d.id && b.vendor.toLowerCase() === vendor.toLowerCase() &&
        b.billNo.toLowerCase() === billNo.toLowerCase();
    });
    if (dup) throw new Error('This supplier and bill number is already entered.');
    var b;
    if (d.id) {
      b = getBill_(u, d.id);
      if (b.status !== 'Pending') throw new Error('Only pending bills can be edited.');
    } else {
      b = { _row: sheet_('Bills').getLastRow() + 1, id: Utilities.getUuid(), createdAt: now_(), status: 'Pending',
        enteredBy: u.username, enteredByName: u.name, receivedAt: '', paidAt: '', ownerRemark: '', files: '[]', newForUser: '' };
    }
    b.factory = factory; b.vendor = vendor; b.billNo = billNo; b.amount = amount;
    b.billDate = d.billDate; b.dueDate = d.dueDate; b.urgent = d.urgent ? 'yes' : '';
    b.note = String(d.note || '').slice(0, 500);
    b.newForOwner = u.role === 'owner' ? '' : 'yes';
    writeBill_(b);
    return b.id;
  });
}
function addScan(token, id, name, type, base64) {
  noAccounts_(auth_(token));
  var u = auth_(token);
  if (TYPES.indexOf(type) < 0) throw new Error('Only PDF, JPG, PNG or WEBP files.');
  var bytes = Utilities.base64Decode(base64);
  if (bytes.length > MAX_BYTES) throw new Error('File is bigger than 10 MB.');
  return locked_(function () {
    var b = getBill_(u, id), files = JSON.parse(b.files || '[]');
    if (files.length >= 10) throw new Error('Maximum 10 scans for one bill.');
    name = String(name).replace(/[^\w.\- ]/g, '_').slice(-80);
    var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    var file = folder.createFile(Utilities.newBlob(bytes, type, b.factory + ' - ' + b.billNo + ' - ' + name));
    files.push({ id: file.getId(), name: name });
    b.files = JSON.stringify(files);
    if (u.role !== 'owner') b.newForOwner = 'yes';
    writeBill_(b);
    pdfFile_();
  });
}
function getScan(token, id, index) {
  var u = auth_(token);
  var f = JSON.parse(getBill_(u, id).files || '[]')[index];
  if (!f) throw new Error('File not found.');
  var blob = DriveApp.getFileById(f.id).getBlob();
  return { name: f.name, type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}
function setStatus(token, id, status, remark) {
  var u = auth_(token);
  if (u.role !== 'owner') throw new Error('Only the owner can do this.');
  if (['Pending','Received','Paid','Deleted'].indexOf(status) < 0) throw new Error('Unknown status.');
  return locked_(function () {
    var b = getBill_(u, id);
    if (held_(b, read_('Bills', BILL_COLS))) throw new Error('This bill is linked to an advance. Undo the link first.');
    b.status = status;
    b.ownerRemark = String(remark || '').slice(0, 300);
    if (status !== 'Paid') { b.payType = ''; b.accountsAt = ''; }
    if (status === 'Pending') { b.receivedAt = ''; b.paidAt = ''; }
    if (status === 'Received') { b.receivedAt = now_(); b.paidAt = ''; }
    if (status === 'Paid') { b.paidAt = now_(); }
    b.newForOwner = ''; b.newForUser = 'yes';
    writeBill_(b);
    var creator = findUser_(b.enteredBy.toLowerCase());
    if (creator && creator.role !== 'owner') {
      mail_(creator.email, 'Bill ' + (status === 'Pending' ? 'sent back to pending' : status.toLowerCase()) + ' - ' + b.billNo,
        b, b.ownerRemark ? 'Owner note: ' + b.ownerRemark : '');
    }
  });
}
/* Mark many bills in one go; each sub user gets one summary email. */
function setStatusMany(token, ids, status) {
  var u = auth_(token);
  if (u.role !== 'owner') throw new Error('Only the owner can do this.');
  if (['Received','Paid'].indexOf(status) < 0) throw new Error('Unknown status.');
  return locked_(function () {
    var all = read_('Bills', BILL_COLS), want = {}, count = {}, done = 0;
    ids.forEach(function (id) { want[id] = true; });
    all.forEach(function (b) {
      if (!want[b.id] || held_(b, all) || b.status === 'Deleted' || b.status === status || (status === 'Received' && b.status === 'Paid')) return;
      b.status = status;
      if (status === 'Received') b.receivedAt = now_(); else b.paidAt = now_();
      b.newForOwner = ''; b.newForUser = 'yes';
      count[b.enteredBy] = (count[b.enteredBy] || 0) + 1; done++;
    });
    if (done) sheet_('Bills').getRange(2, 1, all.length, BILL_COLS.length).setValues(all.map(function (b) {
      return BILL_COLS.map(function (c) { return c === 'amount' ? Number(b.amount) : safe_(b[c]); });
    }));
    Object.keys(count).forEach(function (name) {
      var c = findUser_(name.toLowerCase());
      if (!c || c.role === 'owner' || !c.email) return;
      try {
        MailApp.sendEmail(c.email, count[name] + ' bill(s) ' + status.toLowerCase(),
          'The owner marked ' + count[name] + ' of your bill(s) as ' + status.toLowerCase() + '.\n' + appUrl_());
      } catch (e) { console.log('Email failed: ' + e); }
    });
    return done;
  });
}
function markSeen(token, id) {
  var u = auth_(token);
  return locked_(function () {
    if (u.role === 'accounts') return;
    var b = getBill_(u, id);
    if (u.role === 'owner') b.newForOwner = '';
    else if (b.enteredBy === u.username) b.newForUser = '';
    writeBill_(b);
  });
}

/* ---------- Scan Bills: every scan in one place ---------- */
var SCAN_COLS = ['createdAt','factory','user','name','fileId'];
function scans_() {
  var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  var sh = ss.getSheetByName('Scans');
  if (!sh) {
    sh = ss.insertSheet('Scans');
    sh.getRange('A:E').setNumberFormat('@');
    sh.getRange(1, 1, 1, SCAN_COLS.length).setValues([SCAN_COLS]);
  }
  return sh;
}
function looseScans_(u) {
  if (u.role === 'accounts') return [];
  scans_();
  return read_('Scans', SCAN_COLS).filter(function (x) { return u.role === 'owner' || u.factory === 'ALL' || u.factory === x.factory; });
}
function uploadScan(token, factory, name, type, base64) {
  noAccounts_(auth_(token));
  var u = auth_(token);
  if (!(u.role === 'owner' || u.factory === 'ALL')) factory = u.factory;
  if (FACTORIES.indexOf(factory) < 0) throw new Error('Choose a factory.');
  if (TYPES.indexOf(type) < 0) throw new Error('Only PDF, JPG, PNG or WEBP files.');
  var bytes = Utilities.base64Decode(base64);
  if (bytes.length > MAX_BYTES) throw new Error('File is bigger than 10 MB.');
  return locked_(function () {
    name = String(name).replace(/[^\w.\- ]/g, '_').slice(-80);
    var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    var file = folder.createFile(Utilities.newBlob(bytes, type, factory + ' - ' + u.username + ' - ' + name));
    var sh = scans_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, SCAN_COLS.length).setValues([[now_(), factory, u.username, safe_(name), file.getId()]]);
    pdfFile_();
  });
}
function getScanBox(token) {
  var u = auth_(token);
  var out = looseScans_(u).map(function (x) {
    return { date: x.createdAt, factory: x.factory, user: x.user, name: x.name, bill: '', fileId: x.fileId };
  });
  read_('Bills', BILL_COLS).filter(function (b) { return canSee_(u, b); }).forEach(function (b) {
    JSON.parse(b.files || '[]').forEach(function (f) {
      out.push({ date: b.createdAt, factory: b.factory, user: b.enteredBy, name: f.name, bill: b.vendor + ' / ' + b.billNo, fileId: f.id });
    });
  });
  return out.sort(function (a, b) { return b.date.localeCompare(a.date); });
}
function openScan(token, fileId) {
  var found = getScanBox(token).filter(function (x) { return x.fileId === fileId; })[0];
  if (!found) throw new Error('File not found.');
  var blob = DriveApp.getFileById(fileId).getBlob();
  return { name: found.name, type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

/* Mother file tab "PDF Files": every scan with its link, oldest issue date first */
function pdfFile_() {
  try {
    var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    var sh = ss.getSheetByName('PDF Files');
    if (!sh) { sh = ss.insertSheet('PDF Files'); sh.getRange('A:F').setNumberFormat('@'); }
    var rows = [];
    function add(date, factory, user, supplier, billNo, name, id) {
      rows.push([date, factory, user, safe_(supplier), safe_(billNo), safe_(name),
        '=HYPERLINK("https://drive.google.com/file/d/' + String(id).replace(/[^\w\-]/g, '') + '/view","Open")']);
    }
    read_('Bills', BILL_COLS).forEach(function (b) {
      if (b.status !== 'Deleted') JSON.parse(b.files || '[]').forEach(function (f) { add(b.createdAt, b.factory, b.enteredBy, b.vendor, b.billNo, f.name, f.id); });
    });
    scans_(); read_('Scans', SCAN_COLS).forEach(function (x) { add(x.createdAt, x.factory, x.user, '', '', x.name, x.fileId); });
    rows.sort(function (a, b) { return a[0].localeCompare(b[0]); });
    rows.unshift(['Issue date', 'Factory', 'User ID', 'Supplier', 'Bill no', 'File name', 'PDF link']);
    if (rows.length > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows() + 500);
    sh.clearContents();
    sh.getRange(1, 1, rows.length, 7).setValues(rows);
  } catch (e) { console.log('PDF Files: ' + e); }
}

/* ---------- email ---------- */
function owners_() {
  return read_('Users', USER_COLS).filter(function (u) { return u.role === 'owner' && u.email; })
    .map(function (u) { return u.email; }).join(',');
}
function mail_(to, subject, b, extra) {
  if (!to) return;
  try {
    MailApp.sendEmail(to, subject, [b.factory, 'Supplier: ' + b.vendor, 'Bill no: ' + b.billNo,
      'Amount: Tk ' + Number(b.amount).toLocaleString('en-IN'), extra, '',
      appUrl_()].join('\n'));
  } catch (e) { console.log('Email failed: ' + e); }
}

/* Owner only: delete many bills at once. Rows stay in the sheet, marked "Deleted". */
function deleteBills(token, ids) {
  var u = auth_(token);
  if (u.role !== 'owner') throw new Error('Only the owner can do this.');
  return locked_(function () {
    var want = {}, done = 0, sh = sheet_('Bills'), col = BILL_COLS.indexOf('status') + 1;
    ids.forEach(function (id) { want[id] = true; });
    var all = read_('Bills', BILL_COLS);
    all.forEach(function (b) {
      if (!want[b.id] || held_(b, all) || b.status === 'Deleted') return;
      sh.getRange(b._row, col).setValue('Deleted'); done++;
    });
    if (done) pdfFile_();
    return done;
  });
}

/* ---------- Accounts (A/C Pay only, no cash) ---------- */
function noAccounts_(u) { if (u.role === 'accounts') throw new Error('Accounts users can only view and receive.'); }
/* Owner: mark as paid by A/C Pay and send to Accounts */
function sendToAccounts(token, ids) {
  var u = auth_(token);
  if (u.role !== 'owner') throw new Error('Only the owner can do this.');
  return locked_(function () {
    var want = {}, done = 0;
    ids.forEach(function (id) { want[id] = true; });
    var all = read_('Bills', BILL_COLS);
    all.forEach(function (b) {
      if (!want[b.id] || held_(b, all) || b.status === 'Deleted' || b.payType === 'A/C Pay') return;
      if (b.status !== 'Paid') { b.status = 'Paid'; b.paidAt = now_(); b.newForUser = 'yes'; }
      b.payType = 'A/C Pay'; b.accountsAt = ''; b.newForOwner = '';
      writeBill_(b); done++;
    });
    return done;
  });
}
/* Accounts user: "Received by Accounts" drop-down */
function setAccounts(token, id, received) {
  var u = auth_(token);
  if (u.role !== 'accounts') throw new Error('Only Accounts can do this.');
  return locked_(function () {
    var b = getBill_(u, id);
    b.accountsAt = received ? now_() : '';
    b.newForOwner = received ? 'yes' : '';
    writeBill_(b);
  });
}
/** Accounts advance payments. Add as a new script file named "Advance". */
function getFactories(token) {
  auth_(token);
  return FACTORIES;
}

/* Accounts only: record a bill that was already paid in advance by A/C Pay */
function addAdvance(token, d, file) {
  var u = auth_(token);
  if (u.role !== 'accounts') throw new Error('Only Accounts can enter an advance.');
  var factory = String(d.factory || '');
  var vendor = String(d.vendor || '').trim().slice(0, 120);
  var billNo = String(d.billNo || '').trim().slice(0, 60);
  var amount = Number(d.amount);
  var paid = String(d.paidDate || '');
  if (FACTORIES.indexOf(factory) < 0) throw new Error('Choose a factory.');
  if (!vendor || !billNo) throw new Error('Supplier and cheque number are required.');
  if (!(amount > 0)) throw new Error('Amount must be more than 0.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(paid) || paid > now_().slice(0, 10)) throw new Error('Check the payment date.');

  if (!file) throw new Error('Add the cheque photo.');
  var bytes = null;
  if (file) {
    if (TYPES.indexOf(file.type) < 0) throw new Error('Only PDF, JPG, PNG or WEBP files.');
    bytes = Utilities.base64Decode(file.data);
    if (bytes.length > MAX_BYTES) throw new Error('File is bigger than 10 MB.');
  }

  return locked_(function () {
    var dup = read_('Bills', BILL_COLS).some(function (b) {
      return b.status !== 'Deleted' && b.vendor.toLowerCase() === vendor.toLowerCase() &&
        b.billNo.toLowerCase() === billNo.toLowerCase();
    });
    if (dup) throw new Error('This supplier and cheque number is already entered.');

    var files = [];
    if (bytes) {
      var name = String(file.name).replace(/[^\w.\- ]/g, '_').slice(-80);
      var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
      var saved = folder.createFile(Utilities.newBlob(bytes, file.type, factory + ' - ' + billNo + ' - ' + name));
      files.push({ id: saved.getId(), name: name });
    }
    var now = now_(), note = String(d.note || '').trim().slice(0, 450);
    writeBill_({
      _row: sheet_('Bills').getLastRow() + 1, id: Utilities.getUuid(), createdAt: now, factory: factory,
      vendor: vendor, billNo: billNo, billDate: paid, dueDate: '', amount: amount, urgent: '',
      note: 'ADVANCE' + (note ? ': ' + note : ''), status: 'Paid',
      enteredBy: u.username, enteredByName: u.name, receivedAt: '', paidAt: paid + ' ' + now.slice(11),
      ownerRemark: '', files: JSON.stringify(files), newForOwner: 'yes', newForUser: '',
      payType: 'A/C Pay', accountsAt: now
    });
    if (files.length) pdfFile_();
  });
}

/* ---------- Link factory bills to advance cheques ---------- */
function held_(b, all) {
  return b.status === 'Adjusted' || all.some(function (x) { return x.status === 'Adjusted' && x.advanceId === b.id; });
}
function owner_(token) {
  if (auth_(token).role !== 'owner') throw new Error('Only the owner can do this.');
}
function linkAdvance(token, advanceId, billId) {
  owner_(token);
  return locked_(function () {
    var all = read_('Bills', BILL_COLS);
    function get(id) { return all.filter(function (x) { return x.id === id; })[0]; }
    var a = get(advanceId), b = get(billId);
    if (!a || a.status !== 'Paid' || a.payType !== 'A/C Pay' || !/^ADVANCE(:|$)/.test(a.note)) throw new Error('Advance not found.');
    if (!b || (b.status !== 'Pending' && b.status !== 'Received')) throw new Error('This bill cannot be linked.');
    var used = all.reduce(function (t, x) { return x.status === 'Adjusted' && x.advanceId === a.id ? t + Number(x.amount) : t; }, 0);
    var left = Math.round((Number(a.amount) - used) * 100) / 100;
    if (left <= 0) throw new Error('This advance is already fully used.');
    var short = Math.round((Number(b.amount) - left) * 100) / 100;

    var sh = sheet_('Bills');
    sh.getRange('V:V').setNumberFormat('@');
    sh.getRange(1, BILL_COLS.length).setValue('advanceId');
    b.status = 'Adjusted'; b.advanceId = a.id; b.payType = 'Advance'; b.paidAt = a.paidAt; b.newForOwner = ''; b.newForUser = 'yes';
    writeBill_(b);
    if (short > 0) {
      var rest = {};
      BILL_COLS.forEach(function (c) { rest[c] = b[c]; });
      rest._row = sh.getLastRow() + 1; rest.id = b.id + '-bal'; rest.billNo = b.billNo + ' (balance)'; rest.amount = short;
      rest.status = b.receivedAt ? 'Received' : 'Pending'; rest.advanceId = ''; rest.payType = ''; rest.paidAt = ''; rest.files = '[]';
      rest.note = 'Balance after advance cheque ' + a.billNo;
      writeBill_(rest);
    }
  });
}
function unlinkAdvance(token, billId) {
  owner_(token);
  return locked_(function () {
    var all = read_('Bills', BILL_COLS);
    var b = all.filter(function (x) { return x.id === billId; })[0];
    if (!b || b.status !== 'Adjusted') throw new Error('Linked bill not found.');
    var rest = all.filter(function (x) { return x.id === b.id + '-bal' && x.status !== 'Deleted'; })[0];
    if (rest) {
      if (rest.status === 'Paid' || rest.status === 'Adjusted') throw new Error('The balance is already paid, so this cannot be undone.');
      rest.status = 'Deleted'; writeBill_(rest);
    }
    b.status = b.receivedAt ? 'Received' : 'Pending'; b.advanceId = ''; b.payType = ''; b.paidAt = '';
    writeBill_(b);
  });
}

/* ---------- Owner: invite users by email ---------- */
function newPassword_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function sendInvite_(email, username, password) {
  MailApp.sendEmail(email, 'Your Factory Bills login',
    'You have been given access to Factory Bills.\n\nOpen: ' + appUrl_() +
    '\nUser name: ' + username + '\nPassword: ' + password + '\n\nPlease do not forward this email.');
}
function getUsers(token) {
  owner_(token);
  return read_('Users', USER_COLS).map(function (u) {
    return { username: u.username, name: u.name, role: u.role, factory: u.factory, email: u.email, active: u.active };
  });
}
function inviteUser(token, d) {
  owner_(token);
  var email = String(d.email || '').trim(), name = String(d.name || '').trim().slice(0, 60);
  var username = String(d.username || '').trim().toLowerCase();
  var role = String(d.role || ''), factory = String(d.factory || '');
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) throw new Error('Enter one correct email address.');
  if (!name) throw new Error('Enter the name.');
  if (!/^[a-z0-9._]{3,30}$/.test(username)) throw new Error('User name: 3 to 30 small letters, numbers, dot or underscore.');
  if (role === 'accounts') factory = '-';
  else if (role !== 'staff') throw new Error('Choose the user type.');
  else if (factory !== 'ALL' && FACTORIES.indexOf(factory) < 0) throw new Error('Choose a factory.');
  return locked_(function () {
    if (read_('Users', USER_COLS).some(function (u) { return u.username.toLowerCase() === username; })) throw new Error('This user name is already used.');
    var password = newPassword_(), sh = sheet_('Users'), row = sh.getLastRow() + 1;
    sendInvite_(email, username, password); // if the email fails, no user is added
    sh.getRange(row, 1, 1, 7).setNumberFormat('@')
      .setValues([[username, safe_(name), role, factory, safe_(email), password, 'yes']]);
  });
}
/* action: 'off', 'on' or 'password' (email a new password) */
function changeUser(token, username, action) {
  owner_(token);
  return locked_(function () {
    var u = read_('Users', USER_COLS).filter(function (x) { return x.username === username; })[0];
    if (!u || u.role === 'owner') throw new Error('This user cannot be changed.');
    var sh = sheet_('Users');
    if (action === 'off' || action === 'on') sh.getRange(u._row, 7).setValue(action === 'on' ? 'yes' : 'no');
    else if (action === 'password') {
      if (!u.email) throw new Error('This user has no email address.');
      var password = newPassword_();
      sendInvite_(u.email, u.username, password);
      sh.getRange(u._row, 6).setNumberFormat('@').setValue(password);
    } else throw new Error('Unknown request.');
    CacheService.getScriptCache().remove('fail_' + u.username.toLowerCase());
  });
}

/* ---------- Owner's personal expenses (not part of bill totals) ---------- */
var EXP_COLS = ['id','username','date','category','amount','note'];
function me_(token) {
  var u = auth_(token);
  if (u.role !== 'owner') throw new Error('Only the owner can do this.');
  return u.username;
}
function expSheet_() {
  var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  var sh = ss.getSheetByName('Expenses');
  if (!sh) {
    sh = ss.insertSheet('Expenses');
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, EXP_COLS.length).setValues([EXP_COLS]);
  }
  return sh;
}
function getExpenses(token) {
  var me = me_(token);
  expSheet_();
  return read_('Expenses', EXP_COLS).filter(function (x) { return x.username === me; }).map(function (x) {
    return { id: x.id, date: x.date, category: x.category, amount: Number(x.amount), note: x.note };
  });
}
function addExpense(token, d) {
  var me = me_(token);
  var date = String(d.date || ''), amount = Number(d.amount);
  var category = String(d.category || '').trim().slice(0, 40), note = String(d.note || '').trim().slice(0, 200);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date > now_().slice(0, 10)) throw new Error('Check the date.');
  if (!(amount > 0)) throw new Error('Amount must be more than 0.');
  if (!category) throw new Error('Choose a category.');
  return locked_(function () {
    var sh = expSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, EXP_COLS.length).setNumberFormat('@')
      .setValues([[Utilities.getUuid(), me, date, safe_(category), amount, safe_(note)]]);
  });
}
function deleteExpense(token, id) {
  var me = me_(token);
  return locked_(function () {
    var sh = expSheet_();
    var x = read_('Expenses', EXP_COLS).filter(function (e) { return e.id === id && e.username === me; })[0];
    if (!x) throw new Error('Expense not found.');
    sh.deleteRow(x._row);
  });
}

/* Link used in emails: SITE_URL (in Api) if set, else the Apps Script page */
function appUrl_() { return (typeof SITE_URL === 'string' && SITE_URL) || ScriptApp.getService().getUrl(); }
