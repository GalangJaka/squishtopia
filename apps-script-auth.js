/**
 * ============================================================================
 * SQUISHTOPIA BACKEND API — GOOGLE APPS SCRIPT (USERS & ORDERS)
 * ============================================================================
 *
 * CARA DEPLOY KE GOOGLE SHEETS:
 * 1. Buka Google Sheets Squishtopia (ID: 1M8Jd3FOhqGRWU-j25YO74ZZQIOtt1-TG_b4LxzF4L8k).
 * 2. Klik menu: Extensions (Ekstensi) -> Apps Script.
 * 3. Buat file script baru (atau ganti kode jika khusus API ini) lalu paste seluruh kode ini.
 * 4. Klik "Save" (ikon disket / Ctrl+S).
 * 5. Klik tombol "Deploy" -> "New deployment":
 *    - Select type: "Web app"
 *    - Description: Squishtopia Auth & Orders API
 *    - Execute as: "Me" (akun pemilik sheet)
 *    - Who has access: "Anyone" (WAJIB agar pengunjung website bisa daftar/login)
 * 6. Klik "Deploy", salin "Web app URL" (berakhiran /exec), lalu tempel ke
 *    konstanta `AUTH_API_URL` di dalam file `index.html`.
 */

const SPREADSHEET_ID = '1M8Jd3FOhqGRWU-j25YO74ZZQIOtt1-TG_b4LxzF4L8k';
const USERS_SHEET_NAME = 'Users';
const ORDERS_SHEET_NAME = 'Orders';

const USERS_HEADERS = [
  'user_id',
  'created_at',
  'name',
  'email',
  'phone',
  'address',
  'password_hash',
  'utm_source',
  'last_login'
];

const ORDERS_HEADERS = [
  'order_no',
  'created_at',
  'user_id',
  'email',
  'name',
  'phone',
  'address',
  'courier',
  'payment',
  'subtotal',
  'shipping',
  'total',
  'items_summary',
  'utm_source',
  'utm_campaign'
];

function getSpreadsheet_() {
  try {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  } catch (err) {
    return SpreadsheetApp.getActiveSpreadsheet();
  }
}

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function findUserRow_(usersSheet, email) {
  const target = normalizeEmail_(email);
  const rows = usersSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][3]) === target) {
      return { rowIndex: i + 1, row: rows[i] };
    }
  }
  return null;
}

function rowToUser_(row) {
  return {
    user_id: String(row[0] || ''),
    created_at: String(row[1] || ''),
    name: String(row[2] || ''),
    email: normalizeEmail_(row[3]),
    phone: String(row[4] || ''),
    address: String(row[5] || '')
  };
}

function getUserOrders_(ss, userId, email) {
  const ordersSheet = getOrCreateSheet_(ss, ORDERS_SHEET_NAME, ORDERS_HEADERS);
  const rows = ordersSheet.getDataRange().getValues();
  const targetEmail = normalizeEmail_(email);
  const targetId = String(userId || '').trim();
  const list = [];

  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const rowId = String(r[2] || '').trim();
    const rowEmail = normalizeEmail_(r[3]);
    if ((targetEmail && rowEmail === targetEmail) || (targetId && rowId === targetId)) {
      list.push({
        order_no: String(r[0] || ''),
        created_at: String(r[1] || ''),
        courier: String(r[7] || ''),
        payment: String(r[8] || ''),
        subtotal: Number(r[9]) || 0,
        shipping: Number(r[10]) || 0,
        total: Number(r[11]) || 0,
        items_summary: String(r[12] || '')
      });
      if (list.length >= 25) break;
    }
  }
  return list;
}

function doGet() {
  return jsonOut_({
    ok: true,
    service: 'Squishtopia Auth & Orders API',
    status: 'ready'
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '').trim();
    const ss = getSpreadsheet_();

    if (action === 'register') {
      const usersSheet = getOrCreateSheet_(ss, USERS_SHEET_NAME, USERS_HEADERS);
      const name = String(body.name || '').trim();
      const email = normalizeEmail_(body.email);
      const phone = String(body.phone || '').trim();
      const address = String(body.address || '').trim();
      const passwordHash = String(body.password_hash || '').trim();
      const utmSource = String(body.utm_source || 'direct').trim();

      if (!name || !email || !passwordHash) {
        return jsonOut_({ ok: false, error: 'Nama, email, dan password wajib diisi.' });
      }
      if (findUserRow_(usersSheet, email)) {
        return jsonOut_({ ok: false, error: 'Email sudah terdaftar. Silakan masuk ke akun Anda.' });
      }

      const now = new Date().toISOString();
      const userId = 'USR-' + Math.floor(100000 + Math.random() * 900000);
      const newRow = [userId, now, name, email, phone, address, passwordHash, utmSource, now];
      usersSheet.appendRow(newRow);

      return jsonOut_({
        ok: true,
        user: rowToUser_(newRow),
        orders: []
      });
    }

    if (action === 'login') {
      const usersSheet = getOrCreateSheet_(ss, USERS_SHEET_NAME, USERS_HEADERS);
      const email = normalizeEmail_(body.email);
      const passwordHash = String(body.password_hash || '').trim();

      const found = findUserRow_(usersSheet, email);
      if (!found) {
        return jsonOut_({ ok: false, error: 'Email belum terdaftar.' });
      }
      if (String(found.row[6] || '').trim() !== passwordHash) {
        return jsonOut_({ ok: false, error: 'Password tidak sesuai.' });
      }

      const now = new Date().toISOString();
      usersSheet.getRange(found.rowIndex, 9).setValue(now);

      const user = rowToUser_(found.row);
      const orders = getUserOrders_(ss, user.user_id, user.email);
      return jsonOut_({ ok: true, user, orders });
    }

    if (action === 'update_profile') {
      const usersSheet = getOrCreateSheet_(ss, USERS_SHEET_NAME, USERS_HEADERS);
      const email = normalizeEmail_(body.email);
      const passwordHash = String(body.password_hash || '').trim();

      const found = findUserRow_(usersSheet, email);
      if (!found) {
        return jsonOut_({ ok: false, error: 'Akun tidak ditemukan.' });
      }
      if (String(found.row[6] || '').trim() !== passwordHash) {
        return jsonOut_({ ok: false, error: 'Sesi akun tidak valid. Silakan login ulang.' });
      }

      const name = String(body.name || found.row[2]).trim();
      const phone = String(body.phone || '').trim();
      const address = String(body.address || '').trim();

      usersSheet.getRange(found.rowIndex, 3).setValue(name);
      usersSheet.getRange(found.rowIndex, 5).setValue(phone);
      usersSheet.getRange(found.rowIndex, 6).setValue(address);

      const updatedRow = [
        found.row[0], found.row[1], name, email, phone, address
      ];
      return jsonOut_({ ok: true, user: rowToUser_(updatedRow) });
    }

    if (action === 'save_order') {
      const ordersSheet = getOrCreateSheet_(ss, ORDERS_SHEET_NAME, ORDERS_HEADERS);
      const now = new Date().toISOString();
      const orderNo = String(body.order_no || ('SQ-' + Math.floor(100000 + Math.random() * 900000)));
      const row = [
        orderNo,
        now,
        String(body.user_id || 'GUEST'),
        normalizeEmail_(body.email),
        String(body.name || ''),
        String(body.phone || ''),
        String(body.address || ''),
        String(body.courier || ''),
        String(body.payment || ''),
        Number(body.subtotal) || 0,
        Number(body.shipping) || 0,
        Number(body.total) || 0,
        String(body.items_summary || ''),
        String(body.utm_source || 'direct'),
        String(body.utm_campaign || 'none')
      ];
      ordersSheet.appendRow(row);
      return jsonOut_({ ok: true, order_no: orderNo });
    }

    return jsonOut_({ ok: false, error: 'Aksi tidak dikenali.' });
  } catch (error) {
    return jsonOut_({ ok: false, error: error.message || 'Terjadi kesalahan pada server.' });
  } finally {
    lock.releaseLock();
  }
}
