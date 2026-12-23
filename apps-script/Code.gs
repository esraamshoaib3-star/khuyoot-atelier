/**
 * أتيليه وأكاديمية خيوط — سيرفر الحجوزات (Google Apps Script)
 * ---------------------------------------------------------
 * الطريقة: الصقي الملف ده كله في محرر سكربت جديد، وبعدين
 * Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 * الشيت بيتعمل لوحده أول مرة (اسمه: خيوط — الحجوزات).
 */

var VERSION = '1.0.0';

// نفس بصمة كلمة سر لوحة الإدارة اللي في config.js (SHA-256)
var ADMIN_HASH = 'f77441fc78866552bccb042858f778d59442cc0bfe35f5ee179f0c2feb42bb8e';

var TZ = 'Africa/Cairo';
var SHEET_NAME = 'خيوط — الحجوزات';

// سيبيه فاضي = يبعت الإشعارات على إيميل صاحب الشيت
var NOTIFY_EMAIL = '';

var SHEET_BOOKINGS = 'Bookings';
var SHEET_ORDERS = 'Orders';
var SHEET_SETTINGS = 'Settings';

var BOOKING_HEADERS = ['Code', 'CreatedAt', 'Student', 'Phone', 'CourseId', 'CourseTitle', 'GroupId', 'GroupLabel', 'Total', 'Paid', 'Remaining', 'Method', 'SenderWallet', 'TxRef', 'Status', 'Receipt', 'Notes'];
var ORDER_HEADERS = ['Id', 'CreatedAt', 'Client', 'Phone', 'ItemType', 'DueDate', 'Fabric', 'EstimatedPrice', 'Paid', 'Status', 'Bust', 'Waist', 'Hips', 'Shoulder', 'Sleeve', 'Length', 'Notes'];

/* ==================== أدوات ==================== */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (err) {
      props.deleteProperty('SHEET_ID');
    }
  }
  var ss = SpreadsheetApp.create(SHEET_NAME);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}

function rows_(sh) {
  var values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  var out = [];
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === '') continue;
    var o = {};
    for (var c = 0; c < headers.length; c++) o[headers[c]] = values[i][c];
    out.push(o);
  }
  return out;
}

function sha_(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function keyOk_(key) {
  if (!ADMIN_HASH) return false;
  return sha_(key || '') === ADMIN_HASH;
}

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function num_(v) { var n = Number(v); return isNaN(n) ? 0 : n; }

function nowIso_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
}

function notify_(subject, lines) {
  try {
    var to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    if (!to) return;
    MailApp.sendEmail(to, subject, lines.join('\n'));
  } catch (err) {}
}

/* ==================== الإعدادات ==================== */

function settingsMap_() {
  var sh = sheet_(SHEET_SETTINGS, ['Key', 'Value']);
  var map = {};
  rows_(sh).forEach(function (r) { map[str_(r.Key)] = r.Value; });
  return map;
}

function saveSettingsMap_(updates) {
  var sh = sheet_(SHEET_SETTINGS, ['Key', 'Value']);
  var values = sh.getDataRange().getValues();
  var index = {};
  for (var i = 1; i < values.length; i++) index[str_(values[i][0])] = i + 1;
  Object.keys(updates).forEach(function (k) {
    var v = updates[k];
    if (v === null || v === undefined) return;
    if (typeof v === 'object') v = JSON.stringify(v);
    var row = index[k];
    if (row) sh.getRange(row, 2).setValue(v);
    else sh.appendRow([k, v]);
  });
}

function withEnrollment_(groups) {
  var bookings = rows_(sheet_(SHEET_BOOKINGS, BOOKING_HEADERS));
  var counts = {};
  bookings.forEach(function (b) {
    if (str_(b.Status) === 'ملغي') return;
    var gid = str_(b.GroupId);
    counts[gid] = (counts[gid] || 0) + 1;
  });
  return (groups || []).map(function (g) {
    var copy = {};
    Object.keys(g).forEach(function (k) { copy[k] = g[k]; });
    copy.enrolled = counts[str_(g.id)] || 0;
    copy.capacity = num_(g.capacity) || 8;
    copy.closed = copy.enrolled >= copy.capacity;
    return copy;
  });
}

function parseGroups_() {
  var map = settingsMap_();
  try {
    return map.groups ? JSON.parse(map.groups) : [];
  } catch (err) {
    return [];
  }
}

function publicGroups_() {
  return withEnrollment_(parseGroups_());
}

function checkGroupCapacity_(b) {
  var groups = publicGroups_();
  var g = null;
  for (var i = 0; i < groups.length; i++) {
    if (str_(groups[i].id) === str_(b.groupId)) g = groups[i];
  }
  if (!g) return { ok: true };
  if (Number(g.enrolled) >= Number(g.capacity)) {
    return { ok: false, error: 'المجموعة دي اكتملت (' + g.enrolled + ' من ' + g.capacity + '). اختاري مجموعة تانية أو كلمينا.' };
  }
  return { ok: true };
}

var MONTHS_AR_ = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];

function parseIsoDate_(value) {
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(str_(value));
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

/* لما مجموعة تكمل: بتتقفل، وبتتفتح مجموعة جديدة بنفس الكورس والمواعيد وبنفس عدد المقاعد،
   بدايتها بعد 4 أسابيع (28 يوم) من بداية المجموعة اللي كملت. كل مجموعة بتفتح خليفتها مرة واحدة. */
function ensureNextGroup_(groupId) {
  groupId = str_(groupId);
  if (!groupId) return false;
  var groups = parseGroups_();
  if (!groups.length) return false;
  var decorated = withEnrollment_(groups);
  var src = null;
  for (var i = 0; i < decorated.length; i++) {
    if (str_(decorated[i].id) === groupId) src = decorated[i];
  }
  if (!src) return false;
  if (Number(src.enrolled) < Number(src.capacity)) return false;
  if (src.nextCreated === true || src.nextCreated === 'true') return false;
  var base = parseIsoDate_(src.startDate) || new Date();
  var next = new Date(base.getTime() + 28 * 24 * 60 * 60 * 1000);
  groups.push({
    id: 'g-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100),
    courseId: str_(src.courseId),
    label: 'دفعة جديدة — ' + MONTHS_AR_[next.getMonth()] + ' ' + next.getFullYear(),
    schedule: str_(src.schedule),
    startDate: Utilities.formatDate(next, TZ, 'yyyy-MM-dd'),
    capacity: Number(src.capacity) || 8,
    enrolled: 0,
    fromGroup: groupId
  });
  for (var j = 0; j < groups.length; j++) {
    if (str_(groups[j].id) === groupId) groups[j].nextCreated = true;
  }
  saveSettingsMap_({ groups: JSON.stringify(groups) });
  return true;
}

function publicSettings_() {
  var map = settingsMap_();
  var out = {};
  ['brandName', 'ownerName', 'whatsapp', 'address', 'vodafoneCash', 'instapay'].forEach(function (k) {
    if (map[k] !== undefined && map[k] !== '') out[k] = String(map[k]);
  });
  var groups = [];
  try {
    if (map.groups) groups = JSON.parse(map.groups);
  } catch (err) { groups = []; }
  out.groups = withEnrollment_(groups);
  try {
    out.courses = map.courses ? JSON.parse(map.courses) : [];
  } catch (err) {
    out.courses = [];
  }
  return out;
}

/* ==================== الحجوزات ==================== */

function nextCode_(sh, prefix) {
  var stamp = Utilities.formatDate(new Date(), TZ, 'yyMMdd');
  var values = sh.getDataRange().getValues();
  var head = prefix + '-' + stamp + '-';
  var count = 0;
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).indexOf(head) === 0) count++;
  }
  return head + (count + 1);
}

function appendBooking_(b) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var guard = checkGroupCapacity_(b);
    if (guard.ok === false) return guard;
    var sh = sheet_(SHEET_BOOKINGS, BOOKING_HEADERS);
    var code = nextCode_(sh, 'KH');
    var total = num_(b.totalPrice);
    var paid = num_(b.paidAmount);
    var remaining = Math.max(0, total - paid);
    var method = str_(b.paymentMethod);
    var receiptUrl = '';
    var receiptError = '';
    if (b.receipt && b.receipt.data) {
      try {
        receiptUrl = saveReceipt_(b.receipt, code);
      } catch (err) {
        receiptError = String(err && err.message ? err.message : err);
      }
    }
    var status;
    if (method === 'دفع نقدي في الأتيليه') status = 'قيد التأكيد';
    else if (receiptUrl || str_(b.senderWallet) || str_(b.txRef)) status = 'بانتظار مراجعة التحويل';
    else status = 'بانتظار الإيصال';

    var row = [
      code, nowIso_(), str_(b.studentName), str_(b.phone), str_(b.courseId), str_(b.courseTitle),
      str_(b.groupId), str_(b.groupLabel), total, paid, remaining, method,
      str_(b.senderWallet), str_(b.txRef), status, receiptUrl, str_(b.notes)
    ];
    sh.appendRow(row);
    var rowIndex = sh.getLastRow();
    var phoneCol = col_(sh, 'Phone');
    if (phoneCol) sh.getRange(rowIndex, phoneCol).setNumberFormat('@').setValue(str_(b.phone));
    var txCol = col_(sh, 'TxRef');
    if (txCol) sh.getRange(rowIndex, txCol).setNumberFormat('@').setValue(str_(b.txRef));
    notify_('حجز كورس جديد — ' + code, [
      'الاسم: ' + str_(b.studentName),
      'الموبايل: ' + str_(b.phone),
      'الكورس: ' + str_(b.courseTitle),
      'المجموعة: ' + str_(b.groupLabel),
      'العربون: ' + paid + ' من ' + total + ' (فاضل ' + remaining + ')',
      'طريقة الدفع: ' + method,
      'الإيصال: ' + (receiptUrl || 'مفيش')
    ]);
    ensureNextGroup_(str_(b.groupId));
    return { code: code, status: status, remaining: remaining, receiptUrl: receiptUrl, receiptError: receiptError, groups: publicGroups_() };
  } finally {
    lock.releaseLock();
  }
}
function appendOrder_(o) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
    var id = nextCode_(sh, 'ORD');
    var m = o.measurements || {};
    sh.appendRow([
      id, nowIso_(), str_(o.clientName), str_(o.phone), str_(o.itemType), str_(o.dueDate), str_(o.fabricStatus),
      num_(o.estimatedPrice), 0, 'طلب جديد', str_(m.bust), str_(m.waist), str_(m.hips), str_(m.shoulder), str_(m.sleeve), str_(m.length), str_(o.notes)
    ]);
    sh.getRange(sh.getLastRow(), 4).setNumberFormat('@').setValue(str_(o.phone));
    notify_('طلب تفصيل جديد — ' + id, [
      'الاسم: ' + str_(o.clientName),
      'الموبايل: ' + str_(o.phone),
      'القطعة: ' + str_(o.itemType),
      'موعد التسليم: ' + str_(o.dueDate),
      'حالة القماش: ' + str_(o.fabricStatus)
    ]);
    return { id: id, status: 'طلب جديد' };
  } finally {
    lock.releaseLock();
  }
}

function listBookings_() {
  return rows_(sheet_(SHEET_BOOKINGS, BOOKING_HEADERS)).map(function (r) {
    var total = num_(r.Total);
    var paid = num_(r.Paid);
    var remaining = (r.Remaining === '' || r.Remaining === null || r.Remaining === undefined) ? Math.max(0, total - paid) : num_(r.Remaining);
    return {
      code: str_(r.Code), createdAt: str_(r.CreatedAt), studentName: str_(r.Student), phone: str_(r.Phone),
      courseId: str_(r.CourseId), courseTitle: str_(r.CourseTitle), groupId: str_(r.GroupId), groupLabel: str_(r.GroupLabel),
      totalPrice: total, paidAmount: paid, remaining: remaining, paymentMethod: str_(r.Method),
      senderWallet: str_(r.SenderWallet), txRef: str_(r.TxRef), status: str_(r.Status),
      receiptUrl: str_(r.Receipt), notes: str_(r.Notes)
    };
  }).reverse();
}
function listOrders_() {
  return rows_(sheet_(SHEET_ORDERS, ORDER_HEADERS)).map(function (r) {
    return {
      id: str_(r.Id), createdAt: str_(r.CreatedAt), clientName: str_(r.Client), phone: str_(r.Phone),
      itemType: str_(r.ItemType), dueDate: str_(r.DueDate), fabricStatus: str_(r.Fabric),
      estimatedPrice: num_(r.EstimatedPrice), paidAmount: num_(r.Paid), status: str_(r.Status),
      measurements: { bust: str_(r.Bust), waist: str_(r.Waist), hips: str_(r.Hips), shoulder: str_(r.Shoulder), sleeve: str_(r.Sleeve), length: str_(r.Length) },
      notes: str_(r.Notes)
    };
  }).reverse();
}

function findRow_(sh, col, value) {
  var values = sh.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (str_(values[i][col - 1]) === str_(value)) return i + 1;
  }
  return 0;
}

function updateBooking_(payload) {
  var sh = sheet_(SHEET_BOOKINGS, BOOKING_HEADERS);
  var row = findRow_(sh, 1, payload.code);
  if (!row) return { ok: false, error: 'مفيش حجز بالكود ده' };
  var statusCol = col_(sh, 'Status');
  var paidCol = col_(sh, 'Paid');
  var totalCol = col_(sh, 'Total');
  var remCol = col_(sh, 'Remaining');
  var total = totalCol ? num_(sh.getRange(row, totalCol).getValue()) : 0;
  var paid = paidCol ? num_(sh.getRange(row, paidCol).getValue()) : 0;
  var nameCol = col_(sh, 'Student');
  var phoneCol = col_(sh, 'Phone');
  var notesCol = col_(sh, 'Notes');
  if (payload.studentName !== undefined && nameCol) sh.getRange(row, nameCol).setValue(str_(payload.studentName));
  if (payload.phone !== undefined && phoneCol) sh.getRange(row, phoneCol).setNumberFormat('@').setValue(str_(payload.phone));
  if (payload.notes !== undefined && notesCol) sh.getRange(row, notesCol).setValue(str_(payload.notes));
  if (payload.status !== undefined && statusCol) sh.getRange(row, statusCol).setValue(str_(payload.status));
  if (payload.paidAmount !== undefined && paidCol) {
    paid = num_(payload.paidAmount);
    sh.getRange(row, paidCol).setValue(paid);
  }
  var remaining = Math.max(0, total - paid);
  if (remCol) sh.getRange(row, remCol).setValue(remaining);
  return { ok: true, remaining: remaining, groups: publicGroups_() };
}
function updateOrder_(payload) {
  var sh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
  var row = findRow_(sh, 1, payload.id);
  if (!row) return { ok: false, error: 'مفيش طلب بالكود ده' };
  if (payload.status !== undefined) sh.getRange(row, 10).setValue(str_(payload.status));
  if (payload.paidAmount !== undefined) sh.getRange(row, 9).setValue(num_(payload.paidAmount));
  if (payload.estimatedPrice !== undefined) sh.getRange(row, 8).setValue(num_(payload.estimatedPrice));
  if (payload.notes !== undefined) sh.getRange(row, 17).setValue(str_(payload.notes));
  if (payload.measurements) {
    var m = payload.measurements;
    [['bust', 11], ['waist', 12], ['hips', 13], ['shoulder', 14], ['sleeve', 15], ['length', 16]].forEach(function (pair) {
      if (m[pair[0]] !== undefined && m[pair[0]] !== '') sh.getRange(row, pair[1]).setValue(str_(m[pair[0]]));
    });
  }
  return { ok: true };
}

function track_(q) {
  var key = str_(q).toLowerCase();
  var bookings = listBookings_().filter(function (b) {
    return str_(b.code).toLowerCase() === key || str_(b.phone) === q;
  });
  var orders = listOrders_().filter(function (o) {
    return str_(o.id).toLowerCase() === key || str_(o.phone) === q;
  });
  return { ok: true, bookings: bookings, orders: orders };
}

function col_(sh, name) {
  var width = Math.max(sh.getLastColumn(), 1);
  var headers = sh.getRange(1, 1, 1, width).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    if (str_(headers[i]) === name) return i + 1;
  }
  return 0;
}

/* ==================== إيصالات التحويل ==================== */

var RECEIPT_FOLDER = 'خيوط — الإيصالات';
var MAX_RECEIPT_BYTES = 5 * 1024 * 1024;

function saveReceipt_(receipt, code) {
  if (!receipt || !receipt.data) return '';
  var mime = str_(receipt.mime).toLowerCase();
  if (mime !== 'image/jpeg' && mime !== 'image/jpg' && mime !== 'image/png') {
    throw new Error('الإيصال لازم يكون صورة JPG أو PNG');
  }
  var bytes = Utilities.base64Decode(receipt.data);
  if (bytes.length > MAX_RECEIPT_BYTES) {
    throw new Error('حجم الإيصال أكبر من 5 ميجا');
  }
  var folders = DriveApp.getFoldersByName(RECEIPT_FOLDER);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(RECEIPT_FOLDER);
  var ext = mime.indexOf('png') !== -1 ? '.png' : '.jpg';
  var file = folder.createFile(Utilities.newBlob(bytes, mime, code + ext));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {}
  return file.getUrl();
}

/* ==================== تذكير حصص بكرة ==================== */

var DAY_NAMES_AR_ = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];

function tomorrowDate_() {
  var d = new Date();
  d.setDate(d.getDate() + 1);
  return d;
}

function groupMeetsOn_(group, dateObj) {
  var schedule = str_(group.schedule);
  var dow = Number(Utilities.formatDate(dateObj, TZ, 'u')) % 7;
  var dayName = DAY_NAMES_AR_[dow];
  if (!dayName) return false;
  return schedule.indexOf(dayName) !== -1;
}

function waLink_(phone) {
  var digits = str_(phone).replace(/[^0-9]/g, '');
  if (!digits) return '';
  if (digits.indexOf('20') === 0) return 'https://wa.me/' + digits;
  if (digits.charAt(0) === '0') return 'https://wa.me/2' + digits;
  return 'https://wa.me/20' + digits;
}

function tomorrowSessions_() {
  var when = tomorrowDate_();
  var groups = publicGroups_();
  var bookings = listBookings_();
  var out = [];
  groups.forEach(function (g) {
    if (!groupMeetsOn_(g, when)) return;
    var students = bookings.filter(function (b) {
      return str_(b.groupId) === str_(g.id) && str_(b.status) !== 'ملغي';
    });
    if (!students.length) return;
    out.push({
      groupId: str_(g.id),
      label: str_(g.label),
      schedule: str_(g.schedule),
      startDate: str_(g.startDate),
      students: students.map(function (b) {
        return { name: str_(b.studentName), phone: str_(b.phone), wa: waLink_(b.phone), remaining: num_(b.remaining) };
      })
    });
  });
  return out;
}

function dailyReminder_() {
  var sessions = tomorrowSessions_();
  var to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  if (!to) return;
  var lines = [];
  lines.push('حصص بكرة — ' + Utilities.formatDate(tomorrowDate_(), TZ, 'yyyy-MM-dd'));
  lines.push('');
  if (!sessions.length) {
    lines.push('مفيش حصص متسجلة بكرة.');
  } else {
    sessions.forEach(function (s) {
      lines.push('• ' + s.label + ' — ' + s.schedule + ' (عدد الطالبات: ' + s.students.length + ')');
      s.students.forEach(function (st) {
        lines.push('   - ' + st.name + ' — ' + st.phone + ' — ' + st.wa + (st.remaining > 0 ? ' — فاضل ' + st.remaining + ' ج' : ''));
      });
      lines.push('');
    });
  }
  MailApp.sendEmail(to, 'خيوط — حصص بكرة (' + sessions.length + ' مجموعة)', lines.join('\n'));
}

function ensureDailyTrigger_() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'dailyReminder_') return false;
    }
    ScriptApp.newTrigger('dailyReminder_').timeBased().atHour(18).nearMinute(0).everyDays(1).inTimezone(TZ).create();
    return true;
  } catch (err) {
    return false;
  }
}

/* ==================== نقاط الدخول ==================== */

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = p.action || 'ping';
    if (action === 'ping') {
      var ss = ss_();
      ensureDailyTrigger_();
      sheet_(SHEET_BOOKINGS, BOOKING_HEADERS);
      sheet_(SHEET_ORDERS, ORDER_HEADERS);
      sheet_(SHEET_SETTINGS, ['Key', 'Value']);
      return json_({ ok: true, version: VERSION, sheetUrl: ss.getUrl() });
    }
    if (action === 'public') return json_({ ok: true, version: VERSION, settings: publicSettings_() });
    if (action === 'track') return json_(track_(p.q || ''));
    if (action === 'admin') {
      if (!keyOk_(p.key)) return json_({ ok: false, error: 'كلمة السر غلط' });
      return json_({ ok: true, version: VERSION, settings: publicSettings_(), bookings: listBookings_(), orders: listOrders_() });
    }
    return json_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    var body = {};
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (err) {
      body = {};
    }
    var action = str_(body.action);

    if (action === 'booking') {
      var bookingResult = appendBooking_(body.booking || {});
      if (bookingResult && bookingResult.ok === false) return json_(bookingResult);
      return json_({ ok: true, booking: bookingResult });
    }
    if (action === 'order') {
      return json_({ ok: true, order: appendOrder_(body.order || {}) });
    }

    if (action === 'admin' || action === 'saveSettings' || action === 'updateBooking' || action === 'updateOrder' || action === 'deleteBooking' || action === 'deleteOrder') {
      if (!keyOk_(body.key)) return json_({ ok: false, error: 'كلمة السر غلط' });
    }

    if (action === 'admin') {
      return json_({ ok: true, version: VERSION, settings: publicSettings_(), bookings: listBookings_(), orders: listOrders_() });
    }
    if (action === 'saveSettings') {
      var updates = {};
      var s = body.settings || {};
      ['brandName', 'ownerName', 'whatsapp', 'address', 'vodafoneCash', 'instapay'].forEach(function (k) {
        if (s[k] !== undefined) updates[k] = str_(s[k]);
      });
      if (body.groups) updates.groups = JSON.stringify(body.groups);
      if (body.courses) updates.courses = JSON.stringify(body.courses);
      saveSettingsMap_(updates);
      return json_({ ok: true, settings: publicSettings_() });
    }
    if (action === 'updateBooking') {
      var r1 = updateBooking_(body);
      return json_(r1);
    }
    if (action === 'deleteBooking') {
      var dsh = sheet_(SHEET_BOOKINGS, BOOKING_HEADERS);
      var drow = findRow_(dsh, 1, body.code);
      if (!drow) return json_({ ok: false, error: 'مفيش حجز بالكود ده' });
      dsh.deleteRow(drow);
      return json_({ ok: true, groups: publicGroups_() });
    }
    if (action === 'deleteOrder') {
      var osh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
      var orow = findRow_(osh, 1, body.id);
      if (!orow) return json_({ ok: false, error: 'مفيش طلب بالكود ده' });
      osh.deleteRow(orow);
      return json_({ ok: true });
    }
    if (action === 'updateOrder') {
      var r2 = updateOrder_(body);
      return json_(r2);
    }

    return json_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
