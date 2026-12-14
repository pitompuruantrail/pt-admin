/**
 * PITOMPURUAN TRAIL - Fasa 1 & 2: Tempahan, Admin, Emel
 * Google Apps Script + Google Sheets
 */
var TZ = 'Asia/Kuala_Lumpur';
var TRAIL_ID = 'trail_pitompuruan_01';
var LOCATION_ID = 'loc_pitompuruan';
var ADMIN_EMAIL = 'pitompuruantrail@gmail.com'; // balasan pelanggan ke sini
// Yuran seorang (RM) mengikut kategori. Tiada harga khas kanak-kanak.
var PRICES = { COMMUNITY: 7, MY: 15, NON: 25 };
var LABELS = { COMMUNITY: 'Komuniti Bundu Tuhan', MY: 'Warganegara', NON: 'Bukan warganegara' };
// Komisyen guide (RM) bagi setiap pengunjung, mengikut kategori.
var COMMISSION = { COMMUNITY: 3, MY: 5, NON: 10 };
// Guide awal. Dimasukkan ke tab Guides oleh setup() hanya jika tab itu masih kosong.
var GUIDES_AWAL = [
  { name: 'Earol', phone: '0136967176' },
  { name: 'Wettey', phone: '01164009833' },
  { name: 'Christy', phone: '0164016101' }
];
var PAY_METHODS = ['Tunai', 'DuitNow QR', 'Pindahan bank', 'Lain-lain'];
var LAST_SLOT = '17:00'; // slot selepas masa ini tidak dipaparkan dan tidak boleh ditempah
var MAX_PAX = 20;
var ADMIN_NOTICE_RESERVE = 50; // notis admin berhenti bila baki kuota emel tinggal sebanyak ini // had peserta bagi satu tempahan

var SHEETS = {
  Slots: ['slotId', 'date', 'time', 'capacity', 'active'],
  Bookings: ['bookingId', 'createdAt', 'status', 'slotId', 'date', 'time', 'name',
             'email', 'phone', 'pax', 'lang', 'consentAt', 'clientRequestId',
             'trailId', 'locationId',
             'reviewedAt', 'reviewedBy', 'reason', 'emailStatus',
             'address', 'emergencyName', 'emergencyPhone', 'participants', 'total',
             'cntCommunity', 'cntCitizen', 'cntNon', 'paymentStatus', 'paidAt', 'paymentMethod', 'guideIds', 'guideNeeded'],
  Guides: ['guideId', 'name', 'phone', 'active'],
  AuditLog: ['at', 'action', 'bookingId', 'details']
};

/** Jalankan SEKALI dari editor Apps Script. Run ONCE from the editor. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  var isNew = !ss.getSheetByName('Slots');

  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEETS[name]);
      sh.setFrozenRows(1);
    } else {
      // tambah lajur baharu tanpa mengganggu data sedia ada
      sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]);
    }
    sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold');
  });

  var guideSheet = ss.getSheetByName('Guides');
  if (guideSheet.getLastRow() < 2) {
    GUIDES_AWAL.forEach(function (g, i) {
      guideSheet.appendRow(['GD-' + ('000' + (i + 1)).slice(-3), "'" + g.name, "'" + g.phone, 'YES']);
    });
  }

  var slots = ss.getSheetByName('Slots');
  slots.getRange('B:C').setNumberFormat('@'); // simpan tarikh & masa sebagai teks
  if (isNew) {
    // CONTOH SAHAJA - ganti dengan slot sebenar sebelum dikongsi
    for (var i = 1; i <= 3; i++) {
      var d = new Date(Date.now() + i * 7 * 24 * 60 * 60 * 1000);
      var date = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
      slots.appendRow(['SLOT-' + i, date, '06:00', 20, 'YES']);
    }
  }
}

function doGet(e) {
  var admin = e && e.parameter && e.parameter.page === 'admin';
  var out = HtmlService.createHtmlOutputFromFile(admin ? 'Admin' : 'Index')
    .setTitle('Pitompuruan Trail')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  // Hanya halaman admin boleh dibuka di dalam aplikasi pembalut (PWA di GitHub Pages)
  if (admin) out.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return out;
}

function db_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SETUP_REQUIRED');
  return SpreadsheetApp.openById(id);
}

function rows_(name) {
  var values = db_().getSheetByName(name).getDataRange().getValues();
  var head = values.shift();
  return values.map(function (r) {
    var o = {};
    head.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  });
}

function text_(v, pattern) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, pattern) : String(v).trim();
}

function getPrices() {
  return { COMMUNITY: PRICES.COMMUNITY, MY: PRICES.MY, NON: PRICES.NON };
}

/** Slot aktif yang belum berlalu, dengan baki tempat. */
function getSlots() {
  var held = {};
  rows_('Bookings').forEach(function (b) {
    if (b.status === 'PENDING' || b.status === 'APPROVED') {
      held[b.slotId] = (held[b.slotId] || 0) + Number(b.pax);
    }
  });
  var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  return rows_('Slots')
    .map(function (s) {
      return {
        slotId: String(s.slotId),
        date: text_(s.date, 'yyyy-MM-dd'),
        time: text_(s.time, 'HH:mm'),
        remaining: Math.max(0, Number(s.capacity) - (held[s.slotId] || 0)),
        active: String(s.active).toUpperCase() === 'YES'
      };
    })
    .filter(function (s) { return s.active && s.time <= LAST_SLOT && (s.date + ' ' + s.time) > now; })
    .sort(function (a, b) { return (a.date + a.time).localeCompare(b.date + b.time); });
}

/** Dipanggil oleh borang. Semua semakan dibuat di server. */
function createBooking(input) {
  input = input || {};
  if (input.website) return { ok: false, error: 'INVALID' }; // perangkap bot

  var name = String(input.name || '').trim();
  var email = String(input.email || '').trim().toLowerCase();
  var phone = String(input.phone || '').replace(/[\s-]/g, '');
  var pax = Number(input.pax);
  var requestId = String(input.clientRequestId || '');

  if (name.length < 2 || name.length > 100) return { ok: false, error: 'NAME' };
  if (email.length > 150 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'EMAIL' };
  if (!/^\+?\d{8,15}$/.test(phone)) return { ok: false, error: 'PHONE' };
  if (!(pax >= 1 && pax <= MAX_PAX && Math.floor(pax) === pax)) return { ok: false, error: 'PAX' };
  var clean = function (v) { return String(v || '').replace(/\s+/g, ' ').trim(); };
  var people = Array.isArray(input.participants) ? input.participants : [];
  if (people.length !== pax) return { ok: false, error: 'PARTICIPANT' };
  var lines = [];
  var total = 0; // dikira di server, harga disimpan bersama tempahan
  var cnt = { COMMUNITY: 0, MY: 0, NON: 0 };
  for (var i = 0; i < people.length; i++) {
    var p = people[i] || {};
    var pName = clean(p.name), age = Number(p.age), address = clean(p.address);
    var eName = clean(p.emergencyName), ePhone = String(p.emergencyPhone || '').replace(/[\s-]/g, '');
    if (pName.length < 2 || pName.length > 100 || !(age >= 1 && age <= 100 && Math.floor(age) === age) ||
        !Object.prototype.hasOwnProperty.call(PRICES, p.nationality) ||
        address.length < 5 || address.length > 250 ||
        eName.length < 2 || eName.length > 100 || !/^\+?\d{8,15}$/.test(ePhone)) {
      return { ok: false, error: 'PARTICIPANT' };
    }
    total += PRICES[p.nationality];
    cnt[p.nationality]++;
    lines.push((i + 1) + '. ' + pName + ', ' + age + ' tahun, ' +
      LABELS[p.nationality] +
      '\n   Alamat: ' + address + '\n   Kecemasan: ' + eName + ' (' + ePhone + ')');
  }
  if (input.consent !== true) return { ok: false, error: 'CONSENT' };
  if (!/^[A-Za-z0-9-]{8,64}$/.test(requestId)) return { ok: false, error: 'INVALID' };

  var lock = LockService.getScriptLock(); // elak dua orang ambil tempat terakhir
  if (!lock.tryLock(20000)) return { ok: false, error: 'BUSY' };
  try {
    var existing = rows_('Bookings').filter(function (b) { return b.clientRequestId === requestId; })[0];
    if (existing) return { ok: true, bookingId: existing.bookingId };

    var slot = getSlots().filter(function (s) { return s.slotId === String(input.slotId); })[0];
    if (!slot) return { ok: false, error: 'SLOT' };
    if (pax > slot.remaining) return { ok: false, error: 'FULL' };

    var now = new Date();
    var stamp = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss');
    var bookingId = 'PT-' + Utilities.formatDate(now, TZ, 'yyyyMMdd') + '-' +
      Utilities.getUuid().slice(0, 4).toUpperCase();
    var lang = input.lang === 'en' ? 'en' : 'ms';

    // Tanda ' memaksa teks: kekalkan 0 di depan telefon & halang formula berbahaya
    var t = function (v) { return "'" + v; };
    db_().getSheetByName('Bookings').appendRow([
      bookingId, t(stamp), 'PENDING', t(slot.slotId), t(slot.date), t(slot.time), t(name),
      t(email), t(phone), pax, lang, t(stamp), t(requestId), TRAIL_ID, LOCATION_ID,
      '', '', '', '', '', '', '', t(lines.join('\n')), total,
      cnt.COMMUNITY, cnt.MY, cnt.NON, 'UNPAID', '', '', '', ''
    ]);
    db_().getSheetByName('AuditLog').appendRow([t(stamp), 'BOOKING_CREATED', bookingId, 'pax=' + pax]);
    SpreadsheetApp.flush();
    lock.releaseLock(); // jangan tahan pelanggan lain semasa menghantar emel
    notifyAdmin_(bookingId, slot, pax);
    return { ok: true, bookingId: bookingId };
  } finally {
    lock.releaseLock();
  }
}

/** Notis tempahan baharu. Tiada data peribadi. Kegagalan emel tidak membatalkan tempahan. */
function notifyAdmin_(bookingId, slot, pax) {
  try {
    if (MailApp.getRemainingDailyQuota() <= ADMIN_NOTICE_RESERVE) return; // simpan untuk pelanggan
    MailApp.sendEmail(ADMIN_EMAIL, 'Tempahan baharu ' + bookingId, [
      'Ada tempahan baharu menunggu kelulusan.',
      '',
      'Rujukan: ' + bookingId,
      'Tarikh: ' + slot.date.split('-').reverse().join('/'),
      'Masa: ' + slot.time,
      'Peserta: ' + pax,
      '',
      'Lulus atau tolak di sini:',
      ScriptApp.getService().getUrl() + '?page=admin'
    ].join('\n'), { name: 'Sistem Tempahan' });
  } catch (err) {
    console.error(err);
  }
}

/* ===================== FASA 2: ADMIN ===================== */

function adminLogin(name, password) {
  name = String(name || '').trim().slice(0, 40);
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real || real.length < 12) return { ok: false, error: 'Tetapkan ADMIN_PASSWORD (sekurang-kurangnya 12 aksara) di Script Properties.' };
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 10) return { ok: false, error: 'Terlalu banyak cubaan. Tunggu 15 minit.' };
  if (!name || String(password) !== real) {
    cache.put('fails', String(fails + 1), 900);
    return { ok: false, error: 'Nama atau kata laluan salah.' };
  }
  var token = Utilities.getUuid();
  cache.put('session:' + token, name, 21600); // sah selama 6 jam
  return { ok: true, token: token };
}

function requireAdmin_(token) {
  var name = CacheService.getScriptCache().get('session:' + token);
  if (!name) throw new Error('SESSION_EXPIRED');
  return name;
}

function adminList(token) {
  requireAdmin_(token);
  return rows_('Bookings').map(function (b) {
    return {
      bookingId: String(b.bookingId), status: String(b.status),
      date: text_(b.date, 'yyyy-MM-dd'), time: text_(b.time, 'HH:mm'),
      name: String(b.name), email: String(b.email), phone: String(b.phone),
      pax: Number(b.pax), reason: String(b.reason || ''), emailStatus: String(b.emailStatus || ''),
      address: String(b.address || ''), emergencyName: String(b.emergencyName || ''),
      emergencyPhone: String(b.emergencyPhone || ''), participants: String(b.participants || ''),
      total: Number(b.total || 0), counts: counts_(b),
      paymentStatus: String(b.paymentStatus || 'UNPAID'), paymentMethod: String(b.paymentMethod || ''),
      guideIds: String(b.guideIds || '').split(',').filter(Boolean),
      guideNeeded: guideState_(b)
    };
  }).filter(function (b) { return b.bookingId; }).reverse();
}

/** Bilangan peserta setiap kategori. Tempahan lama (tanpa lajur kiraan) dibaca daripada senarai peserta. */
function counts_(b) {
  var c = { COMMUNITY: Number(b.cntCommunity || 0), MY: Number(b.cntCitizen || 0), NON: Number(b.cntNon || 0) };
  if (c.COMMUNITY + c.MY + c.NON === 0 && b.participants) {
    String(b.participants).split('\n').forEach(function (line) {
      if (!/^\d+\. /.test(line)) return;
      if (/, Komuniti Bundu Tuhan$/.test(line)) c.COMMUNITY++;
      else if (/, Bukan warganegara$/.test(line)) c.NON++;
      else if (/, Warganegara$/.test(line)) c.MY++;
    });
  }
  return c;
}

/** Tandakan tempahan yang diluluskan sebagai dibayar (atau batalkan tanda itu). */
function adminSetPayment(token, bookingId, paid, method) {
  var admin = requireAdmin_(token);
  paid = paid === true;
  method = String(method || '');
  if (paid && PAY_METHODS.indexOf(method) < 0) return { ok: false, error: 'Sila pilih cara bayaran.' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'Sistem sibuk, cuba lagi.' };
  try {
    var all = rows_('Bookings');
    var i = all.map(function (b) { return b.bookingId; }).indexOf(bookingId);
    if (i < 0) return { ok: false, error: 'Tempahan tidak dijumpai.' };
    if (all[i].status !== 'APPROVED') return { ok: false, error: 'Hanya tempahan yang diluluskan boleh ditandakan dibayar.' };
    var sheet = db_().getSheetByName('Bookings');
    var set = function (field, value) {
      sheet.getRange(i + 2, SHEETS.Bookings.indexOf(field) + 1).setValue(value);
    };
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    set('paymentStatus', paid ? 'PAID' : 'UNPAID');
    set('paidAt', paid ? "'" + stamp : '');
    set('paymentMethod', paid ? "'" + method : '');
    db_().getSheetByName('AuditLog').appendRow(["'" + stamp, paid ? 'PAID' : 'UNPAID', bookingId,
      "'" + admin + (paid ? ' | ' + method + ' | RM ' + Number(all[i].total || 0) : '')]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Guide (hanya untuk admin; tidak pernah dihantar ke laman pelanggan atau emel) ---------- */

function adminGuides(token) {
  requireAdmin_(token);
  return rows_('Guides').filter(function (g) { return g.guideId; }).map(function (g) {
    return { guideId: String(g.guideId), name: String(g.name), phone: String(g.phone || ''),
             active: String(g.active).toUpperCase() === 'YES' };
  });
}

/** Tambah guide baharu (tanpa guideId) atau kemas kini yang sedia ada. */
function adminSaveGuide(token, g) {
  var admin = requireAdmin_(token);
  g = g || {};
  var name = String(g.name || '').replace(/\s+/g, ' ').trim();
  var phone = String(g.phone || '').replace(/[\s-]/g, '');
  if (name.length < 2 || name.length > 60) return { ok: false, error: 'Nama guide mesti 2 hingga 60 aksara.' };
  if (phone && !/^\+?\d{8,15}$/.test(phone)) return { ok: false, error: 'Nombor telefon tidak sah.' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'Sistem sibuk, cuba lagi.' };
  try {
    var all = rows_('Guides').filter(function (x) { return x.guideId; });
    var id = String(g.guideId || '');
    var i = all.map(function (x) { return String(x.guideId); }).indexOf(id);
    if (id && i < 0) return { ok: false, error: 'Guide tidak dijumpai.' };
    var dup = all.some(function (x) { return String(x.guideId) !== id && String(x.name).toLowerCase() === name.toLowerCase(); });
    if (dup) return { ok: false, error: 'Nama guide itu sudah ada.' };
    var sheet = db_().getSheetByName('Guides');
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var active = g.active === false ? 'NO' : 'YES';
    if (i < 0) {
      if (all.length >= 100) return { ok: false, error: 'Had 100 guide dicapai.' };
      var max = 0;
      all.forEach(function (x) { max = Math.max(max, Number(String(x.guideId).replace(/\D/g, '')) || 0); });
      id = 'GD-' + ('000' + (max + 1)).slice(-3);
      sheet.appendRow([id, "'" + name, "'" + phone, active]);
    } else {
      sheet.getRange(i + 2, 2).setValue("'" + name);
      sheet.getRange(i + 2, 3).setValue("'" + phone);
      sheet.getRange(i + 2, 4).setValue(active);
    }
    db_().getSheetByName('AuditLog').appendRow(["'" + stamp, i < 0 ? 'GUIDE_ADDED' : 'GUIDE_UPDATED', id, "'" + admin + ' | ' + name + ' | ' + active]);
    SpreadsheetApp.flush();
    return { ok: true, guideId: id, name: name, phone: phone };
  } finally {
    lock.releaseLock();
  }
}

/** Status guide: 'YES' (dengan guide), 'NO' (tidak perlu), 'ONSITE' (ditentukan di lokasi) atau '' (data lama, belum diputuskan). Data lama yang sudah ada guide dianggap YES. */
function guideState_(b) {
  var v = String(b.guideNeeded || '').toUpperCase();
  if (v === 'YES' || v === 'NO' || v === 'ONSITE') return v;
  return String(b.guideIds || '').split(',').filter(Boolean).length ? 'YES' : '';
}

/** Admin putuskan: perlu guide (needed=true) atau tidak perlu (false). 'Tidak perlu' mengosongkan guide yang telah ditetapkan. */
function adminSetGuideNeeded(token, bookingId, needed) {
  var admin = requireAdmin_(token);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'Sistem sibuk, cuba lagi.' };
  try {
    var all = rows_('Bookings');
    var i = all.map(function (b) { return b.bookingId; }).indexOf(bookingId);
    if (i < 0) return { ok: false, error: 'Tempahan tidak dijumpai.' };
    var b = all[i];
    if (b.status !== 'APPROVED') return { ok: false, error: 'Hanya tempahan yang diluluskan boleh ditetapkan.' };
    var val = needed === true ? 'YES' : needed === 'ONSITE' ? 'ONSITE' : 'NO';
    var cleared = false;
    var sh = db_().getSheetByName('Bookings');
    sh.getRange(i + 2, SHEETS.Bookings.indexOf('guideNeeded') + 1).setValue(val);
    if (val !== 'YES' && String(b.guideIds || '').split(',').filter(Boolean).length) {
      sh.getRange(i + 2, SHEETS.Bookings.indexOf('guideIds') + 1).setValue('');
      cleared = true;
    }
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    db_().getSheetByName('AuditLog').appendRow(["'" + stamp, 'GUIDE_NEEDED_' + val, bookingId, "'" + admin + (cleared ? ' | guide dikosongkan' : '')]);
    SpreadsheetApp.flush();
    return { ok: true, cleared: cleared };
  } finally {
    lock.releaseLock();
  }
}

/** Tetapkan guide bagi tempahan yang diluluskan. Amaran jika guide sudah bertugas pada masa yang sama. */
function adminAssignGuides(token, bookingId, guideIds) {
  var admin = requireAdmin_(token);
  var ids = Array.isArray(guideIds) ? guideIds.map(String) : [];
  ids = ids.filter(function (x, n) { return ids.indexOf(x) === n; });
  if (ids.length > 5) return { ok: false, error: 'Maksimum 5 guide bagi satu tempahan.' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'Sistem sibuk, cuba lagi.' };
  try {
    var all = rows_('Bookings');
    var i = all.map(function (b) { return b.bookingId; }).indexOf(bookingId);
    if (i < 0) return { ok: false, error: 'Tempahan tidak dijumpai.' };
    var b = all[i];
    if (b.status !== 'APPROVED') return { ok: false, error: 'Guide hanya boleh ditetapkan bagi tempahan yang diluluskan.' };
    var gstate = guideState_(b);
    if (gstate !== 'YES' && gstate !== 'ONSITE') return { ok: false, error: 'Pilih "Guided" dahulu sebelum menetapkan guide.' };
    var before = String(b.guideIds || '').split(',').filter(Boolean);
    var guides = {};
    rows_('Guides').forEach(function (g) { if (g.guideId) guides[String(g.guideId)] = g; });
    for (var k = 0; k < ids.length; k++) {
      var g = guides[ids[k]];
      if (!g) return { ok: false, error: 'Guide tidak dijumpai.' };
      if (String(g.active).toUpperCase() !== 'YES' && before.indexOf(ids[k]) < 0) {
        return { ok: false, error: g.name + ' tidak aktif.' };
      }
    }
    var date = text_(b.date, 'yyyy-MM-dd'), time = text_(b.time, 'HH:mm');
    var warnings = [];
    all.forEach(function (o, n) {
      if (n === i || o.status !== 'APPROVED') return;
      if (text_(o.date, 'yyyy-MM-dd') !== date || text_(o.time, 'HH:mm') !== time) return;
      String(o.guideIds || '').split(',').forEach(function (id) {
        if (id && ids.indexOf(id) > -1) {
          warnings.push(guides[id].name + ' sudah ditugaskan pada tempahan ' + o.bookingId + ' pada masa yang sama.');
        }
      });
    });
    db_().getSheetByName('Bookings').getRange(i + 2, SHEETS.Bookings.indexOf('guideIds') + 1).setValue(ids.join(','));
    if (gstate === 'ONSITE' && ids.length) {
      db_().getSheetByName('Bookings').getRange(i + 2, SHEETS.Bookings.indexOf('guideNeeded') + 1).setValue('YES');
    }
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    db_().getSheetByName('AuditLog').appendRow(["'" + stamp, 'GUIDES_SET', bookingId, "'" + admin + ' | ' + (ids.join(',') || '-')]);
    SpreadsheetApp.flush();
    return { ok: true, warnings: warnings };
  } finally {
    lock.releaseLock();
  }
}

/** Statistik mengikut tarikh pendakian. from/to: yyyy-MM-dd, kosong = tiada had. */
function adminStats(token, from, to) {
  requireAdmin_(token);
  var valid = function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(String(d)); };
  from = valid(from) ? String(from) : '';
  to = valid(to) ? String(to) : '';
  var out = {
    ok: true, from: from, to: to,
    approvedBookings: 0, visitors: 0, byCategory: { COMMUNITY: 0, MY: 0, NON: 0 },
    expected: 0, collected: 0, outstanding: 0, paidBookings: 0, unpaidBookings: 0,
    pendingBookings: 0, pendingVisitors: 0, rejectedBookings: 0, rejectedVisitors: 0,
    daily: [], byTime: [],
    rates: { COMMUNITY: COMMISSION.COMMUNITY, MY: COMMISSION.MY, NON: COMMISSION.NON },
    guides: [], commissionTotal: 0, unassigned: { bookings: 0, visitors: 0, commission: 0 },
    undecided: { bookings: 0, visitors: 0 }, onSite: { bookings: 0, visitors: 0, commission: 0 }, noGuide: { bookings: 0, visitors: 0 }
  };
  var daily = {}, times = {};
  var names = {}, gmap = {}, round2 = function (n) { return Math.round(n * 100) / 100; };
  rows_('Guides').forEach(function (g) { if (g.guideId) names[String(g.guideId)] = String(g.name); });
  rows_('Bookings').forEach(function (b) {
    if (!b.bookingId) return;
    var date = text_(b.date, 'yyyy-MM-dd');
    if ((from && date < from) || (to && date > to)) return;
    var pax = Number(b.pax) || 0, total = Number(b.total) || 0;
    if (b.status === 'PENDING') {
      out.pendingBookings++; out.pendingVisitors += pax;
    } else if (b.status === 'REJECTED') {
      out.rejectedBookings++; out.rejectedVisitors += pax;
    } else if (b.status === 'APPROVED') {
      var paid = String(b.paymentStatus) === 'PAID';
      var c = counts_(b);
      out.approvedBookings++;
      out.visitors += pax;
      out.byCategory.COMMUNITY += c.COMMUNITY; out.byCategory.MY += c.MY; out.byCategory.NON += c.NON;
      out.expected += total;
      if (paid) { out.collected += total; out.paidBookings++; } else { out.outstanding += total; out.unpaidBookings++; }
      var d = daily[date] = daily[date] || { date: date, visitors: 0, expected: 0, collected: 0 };
      d.visitors += pax; d.expected += total; d.collected += paid ? total : 0;
      var time = text_(b.time, 'HH:mm');
      times[time] = (times[time] || 0) + pax;

      // komisyen guide: dibahagi sama rata jika beberapa guide bagi satu tempahan
      var ids = String(b.guideIds || '').split(',').filter(Boolean);
      var com = c.COMMUNITY * COMMISSION.COMMUNITY + c.MY * COMMISSION.MY + c.NON * COMMISSION.NON;
      var gs = guideState_(b);
      if (gs === 'NO') {
        out.noGuide.bookings++; out.noGuide.visitors += pax;
      } else if (gs === 'ONSITE') {
        out.onSite.bookings++; out.onSite.visitors += pax; out.onSite.commission += com;
      } else if (gs === '') {
        out.undecided.bookings++; out.undecided.visitors += pax;
      } else if (!ids.length) {
        out.unassigned.bookings++; out.unassigned.visitors += pax; out.unassigned.commission += com;
      } else {
        ids.forEach(function (id) {
          var e = gmap[id] = gmap[id] || { guideId: id, name: names[id] || id, bookings: 0, visitors: 0,
            byCategory: { COMMUNITY: 0, MY: 0, NON: 0 }, commission: 0 };
          e.bookings++; e.visitors += pax;
          e.byCategory.COMMUNITY += c.COMMUNITY; e.byCategory.MY += c.MY; e.byCategory.NON += c.NON;
          e.commission += com / ids.length;
          out.commissionTotal += com / ids.length;
        });
      }
    }
  });
  out.daily = Object.keys(daily).sort().map(function (k) { return daily[k]; });
  out.guides = Object.keys(gmap).map(function (k) { gmap[k].commission = round2(gmap[k].commission); return gmap[k]; })
    .sort(function (a, b) { return b.commission - a.commission || a.name.localeCompare(b.name); });
  out.commissionTotal = round2(out.commissionTotal);
  out.unassigned.commission = round2(out.unassigned.commission);
  out.onSite.commission = round2(out.onSite.commission);
  out.byTime = Object.keys(times).sort().map(function (k) { return { time: k, visitors: times[k] }; });
  return out;
}

/** action: APPROVE, REJECT atau RESEND */
function adminReview(token, bookingId, action, reason, guide) {
  var admin = requireAdmin_(token);
  reason = String(reason || '').trim().slice(0, 300);
  if (action === 'REJECT' && !reason) return { ok: false, error: 'Sila tulis sebab penolakan.' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'Sistem sibuk, cuba lagi.' };
  try {
    var all = rows_('Bookings');
    var i = all.map(function (b) { return b.bookingId; }).indexOf(bookingId);
    if (i < 0) return { ok: false, error: 'Tempahan tidak dijumpai.' };
    var b = all[i];
    var sheet = db_().getSheetByName('Bookings');
    var set = function (field, value) {
      sheet.getRange(i + 2, SHEETS.Bookings.indexOf(field) + 1).setValue(value);
    };
    var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var gset = null;

    if (action === 'APPROVE' || action === 'REJECT') {
      if (b.status !== 'PENDING') return { ok: false, error: 'Tempahan ini sudah diproses.' };
      if (action === 'APPROVE') {
        // keputusan guide wajib semasa approve: YES (dengan nama), NO atau ONSITE
        var mode = guide && String(guide.mode || '').toUpperCase();
        if (mode !== 'YES' && mode !== 'NO' && mode !== 'ONSITE') return { ok: false, error: 'Pilih status guide sebelum approve.' };
        var gids = [];
        if (mode === 'YES') {
          gids = (Array.isArray(guide.guideIds) ? guide.guideIds : []).map(String);
          gids = gids.filter(function (x, n) { return gids.indexOf(x) === n; });
          if (!gids.length) return { ok: false, error: 'Pilih sekurang-kurangnya seorang guide.' };
          if (gids.length > 5) return { ok: false, error: 'Maksimum 5 guide bagi satu tempahan.' };
          var gm = {};
          rows_('Guides').forEach(function (g) { if (g.guideId) gm[String(g.guideId)] = g; });
          for (var k = 0; k < gids.length; k++) {
            var gg = gm[gids[k]];
            if (!gg) return { ok: false, error: 'Guide tidak dijumpai.' };
            if (String(gg.active).toUpperCase() !== 'YES') return { ok: false, error: gg.name + ' tidak aktif.' };
          }
          var dt = text_(b.date, 'yyyy-MM-dd'), tm = text_(b.time, 'HH:mm');
          gset = { mode: mode, ids: gids, warnings: [] };
          all.forEach(function (o, n) {
            if (n === i || o.status !== 'APPROVED') return;
            if (text_(o.date, 'yyyy-MM-dd') !== dt || text_(o.time, 'HH:mm') !== tm) return;
            String(o.guideIds || '').split(',').forEach(function (id) {
              if (id && gids.indexOf(id) > -1) gset.warnings.push(gm[id].name + ' sudah ditugaskan pada tempahan ' + o.bookingId + ' pada masa yang sama.');
            });
          });
        } else {
          gset = { mode: mode, ids: [], warnings: [] };
        }
      }
      b.status = action === 'APPROVE' ? 'APPROVED' : 'REJECTED';
      b.reason = action === 'REJECT' ? reason : '';
      set('status', b.status);
      set('reviewedAt', "'" + stamp);
      set('reviewedBy', "'" + admin);
      set('reason', "'" + b.reason);
      if (gset) { set('guideNeeded', gset.mode); set('guideIds', gset.ids.join(',')); }
    } else if (action !== 'RESEND' || b.status === 'PENDING') {
      return { ok: false, error: 'Tindakan tidak sah.' };
    }

    var emailStatus = sendStatusEmail_(b);
    set('emailStatus', emailStatus);
    db_().getSheetByName('AuditLog').appendRow(["'" + stamp, action, bookingId, "'" + admin + ' | emel=' + emailStatus +
      (gset ? ' | guide=' + gset.mode + (gset.ids.length ? ':' + gset.ids.join(',') : '') : '')]);
    SpreadsheetApp.flush();
    return { ok: true, emailStatus: emailStatus, warnings: gset ? gset.warnings : [] };
  } finally {
    lock.releaseLock();
  }
}

function sendStatusEmail_(b) {
  var en = b.lang === 'en';
  var approved = b.status === 'APPROVED';
  var date = text_(b.date, 'yyyy-MM-dd').split('-').reverse().join('/');
  var subject = 'Pitompuruan Trail ' + b.bookingId + ': ' +
    (approved ? (en ? 'Booking approved' : 'Tempahan diluluskan')
              : (en ? 'Booking not approved' : 'Tempahan tidak diluluskan'));
  var body = [
    (en ? 'Hello ' : 'Salam ') + b.name + ',',
    '',
    approved ? (en ? 'Your booking has been APPROVED.' : 'Tempahan anda telah DILULUSKAN.')
             : (en ? 'Sorry, your booking was NOT approved.' : 'Maaf, tempahan anda TIDAK diluluskan.'),
    (en ? 'Reference: ' : 'Rujukan: ') + b.bookingId,
    (en ? 'Date: ' : 'Tarikh: ') + date,
    (en ? 'Time: ' : 'Masa: ') + text_(b.time, 'HH:mm'),
    (en ? 'Participants: ' : 'Peserta: ') + b.pax,
    approved && b.total ? (en ? 'Amount to pay on site: RM ' : 'Jumlah perlu dibayar di lokasi: RM ') + b.total : '',
    approved ? (en ? 'Registration location: ' : 'Lokasi pendaftaran: ') + 'Syarikat Tunas Baru, Kg. Gondohon, Bundu Tuhan' : '',
    approved ? (en ? 'Bring: water, hiking stick (if needed) and suitable hiking shoes. No littering. All hikers must fill in the registration link provided.'
                 : 'Bawa: air, tongkat hiking (sekiranya perlu) dan kasut hiking yang sesuai. Dilarang membuang sampah merata-rata. Semua pendaki wajib mengisi pautan pendaftaran yang disediakan.') : '',
    (en ? 'Enquiries: ' : 'Pertanyaan: ') + '013-696 7176 (Earol) / 011-6400 9833 (Wettey) / 016-401 6101 (Christy)',
    b.reason ? (en ? 'Reason: ' : 'Sebab: ') + b.reason : '',
    '',
    'PITOMPURUAN TRAIL'
  ].join('\n');
  try {
    MailApp.sendEmail(String(b.email), subject, body, { name: 'Pitompuruan Trail', replyTo: ADMIN_EMAIL });
    return 'SENT';
  } catch (err) {
    console.error(err);
    return 'FAILED';
  }
}
