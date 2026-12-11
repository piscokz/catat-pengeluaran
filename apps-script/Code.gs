/**
 * KasHarian — Google Apps Script Backend (100% Gratis)
 * =====================================================================
 * Tempel seluruh kode ini ke: Google Spreadsheet -> Extensions -> Apps Script.
 *
 * Langkah singkat:
 * 1. Ubah DEFAULT_TOKEN di bawah (atau atur Script Property "API_TOKEN").
 * 2. Pilih fungsi "setupSpreadsheet" lalu klik Run (beri izin akses saat diminta).
 * 3. Klik Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Salin URL Web App ke dialog "Pengaturan" di website KasHarian.
 * 5. (Opsional) Untuk auto-catat QRIS dari Android, hubungkan MacroDroid/Tasker
 *    ke URL Web App yang sama dengan action "ingest_notification".
 */

const API_VERSION = '1.2.0';
const SHEET_DATA = 'Pengeluaran';
const SHEET_SUMMARY = 'Ringkasan';
const SHEET_NOTIF_LOG = 'Log_Notifikasi';

const DEFAULT_TIMEZONE = 'Asia/Jakarta';
const DEDUP_WINDOW_SECONDS = 120;
const CROSS_APP_DEDUP_WINDOW_SECONDS = 60;
const ENABLE_NOTIFICATION_LOG = true;
const MAX_NOTIF_LOG_ROWS = 200;

// Ganti token ini dengan kata sandi/PIN rahasia Anda sendiri sebelum deploy.
// Jika Anda mengisi string kosong '' (tidak disarankan), akses dibuka tanpa token.
const DEFAULT_TOKEN = 'GANTI_TOKEN_RAHASIA_ANDA';

// (Opsional) Kata kunci nama pemilik rekening / nomor rekening / kantong sendiri
// agar transfer antar-rekening pribadi selalu diabaikan (bisa juga diatur di
// Script Property "SELF_TRANSFER_KEYWORDS" dipisah koma).
const SELF_TRANSFER_KEYWORDS = [];

const DATA_HEADERS = [
  'ID',
  'Tanggal',
  'Kategori',
  'Deskripsi',
  'Nominal',
  'Metode',
  'Catatan',
  'Dibuat_Pada',
  'Diubah_Pada',
];

const NOTIF_LOG_HEADERS = [
  'Waktu',
  'Aplikasi',
  'Judul',
  'Teks',
  'Status',
  'Alasan',
  'ID_Transaksi',
  'Nominal',
  'Merchant',
];

const CATEGORIES = [
  'Makan & Minum',
  'Transportasi',
  'Belanja Harian',
  'Tagihan & Utilitas',
  'Kesehatan',
  'Hiburan',
  'Pendidikan',
  'Lainnya',
];

const PAYMENT_METHODS = [
  'QRIS',
  'Tunai',
  'Transfer Bank',
  'E-Wallet',
  'Kartu',
];

const HEADER_BG = '#0f766e';
const HEADER_FG = '#ffffff';
const ACCENT_ROW_BG = '#f0fdfa';

/**
 * Jalankan fungsi ini satu kali dari editor Apps Script untuk membuat
 * sheet "Pengeluaran" dan sheet "Ringkasan" beserta rumus otomatisnya.
 */
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = setupDataSheet_(ss);
  setupSummarySheet_(ss);
  return {
    spreadsheetName: ss.getName(),
    dataSheet: dataSheet.getName(),
  };
}

function setupDataSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_DATA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DATA, 0);
  }

  const firstRow = sheet.getRange(1, 1, 1, DATA_HEADERS.length).getValues()[0];
  const needsHeaders = DATA_HEADERS.some((label, idx) => String(firstRow[idx] || '').trim() !== label);

  if (needsHeaders) {
    const headerRange = sheet.getRange(1, 1, 1, DATA_HEADERS.length);
    headerRange.setValues([DATA_HEADERS]);
    headerRange
      .setBackground(HEADER_BG)
      .setFontColor(HEADER_FG)
      .setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 32);
  }

  sheet.setFrozenRows(1);

  const maxRows = Math.max(sheet.getMaxRows() - 1, 100);
  // Simpan Tanggal & timestamp sebagai plain text agar tidak bergeser oleh timezone sheet
  sheet.getRange(2, 2, maxRows, 1).setNumberFormat('@');
  sheet.getRange(2, 5, maxRows, 1).setNumberFormat('"Rp"#,##0');
  sheet.getRange(2, 8, maxRows, 2).setNumberFormat('@');

  const widths = [150, 115, 160, 240, 145, 140, 220, 180, 180];
  widths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, 1, DATA_HEADERS.length).createFilter();
  }

  return sheet;
}

function setupSummarySheet_(ss) {
  let summary = ss.getSheetByName(SHEET_SUMMARY);
  const isNew = !summary;
  if (!summary) {
    summary = ss.insertSheet(SHEET_SUMMARY, 1);
  }

  const hasTitle = String(summary.getRange('A1').getValue() || '').trim() !== '';
  if (!isNew && hasTitle) {
    return summary;
  }

  summary.clear();
  summary.getRange('A1:C1').merge();
  summary
    .getRange('A1')
    .setValue('Ringkasan Pengeluaran KasHarian')
    .setBackground(HEADER_BG)
    .setFontColor(HEADER_FG)
    .setFontWeight('bold')
    .setFontSize(13)
    .setVerticalAlignment('middle');
  summary.setRowHeight(1, 36);

  const kpiRows = [
    ['Total Pengeluaran (Semua)', `=SUM(${SHEET_DATA}!E2:E)`],
    ['Jumlah Transaksi', `=COUNTA(${SHEET_DATA}!A2:A)`],
    ['Rata-rata per Transaksi', `=IFERROR(AVERAGE(${SHEET_DATA}!E2:E), 0)`],
  ];
  summary.getRange(3, 1, kpiRows.length, 2).setValues(kpiRows);
  summary.getRange('A3:A5').setFontWeight('bold');
  summary.getRange('B3').setNumberFormat('"Rp"#,##0').setFontWeight('bold');
  summary.getRange('B4').setNumberFormat('#,##0');
  summary.getRange('B5').setNumberFormat('"Rp"#,##0');
  summary.getRange('A3:B5').setBackground(ACCENT_ROW_BG);

  // Tabel ringkasan per Kategori
  summary.getRange('A7:C7').setValues([['Kategori', 'Jumlah Transaksi', 'Total Nominal']]);
  summary
    .getRange('A7:C7')
    .setBackground(HEADER_BG)
    .setFontColor(HEADER_FG)
    .setFontWeight('bold');

  const catStartRow = 8;
  const catRows = CATEGORIES.map((cat, idx) => {
    const row = catStartRow + idx;
    return [
      cat,
      `=COUNTIF(${SHEET_DATA}!$C$2:$C, A${row})`,
      `=SUMIF(${SHEET_DATA}!$C$2:$C, A${row}, ${SHEET_DATA}!$E$2:$E)`,
    ];
  });
  summary.getRange(catStartRow, 1, catRows.length, 3).setValues(catRows);

  const catTotalRow = catStartRow + catRows.length;
  summary
    .getRange(catTotalRow, 1, 1, 3)
    .setValues([
      ['Total', `=SUM(B${catStartRow}:B${catTotalRow - 1})`, `=SUM(C${catStartRow}:C${catTotalRow - 1})`],
    ])
    .setFontWeight('bold')
    .setBackground(ACCENT_ROW_BG);

  summary.getRange(catStartRow, 2, catRows.length + 1, 1).setNumberFormat('#,##0');
  summary.getRange(catStartRow, 3, catRows.length + 1, 1).setNumberFormat('"Rp"#,##0');

  // Tabel ringkasan per Metode Pembayaran
  const methodHeaderRow = catTotalRow + 2;
  summary
    .getRange(methodHeaderRow, 1, 1, 3)
    .setValues([['Metode Pembayaran', 'Jumlah Transaksi', 'Total Nominal']])
    .setBackground(HEADER_BG)
    .setFontColor(HEADER_FG)
    .setFontWeight('bold');

  const methodStartRow = methodHeaderRow + 1;
  const methodRows = PAYMENT_METHODS.map((method, idx) => {
    const row = methodStartRow + idx;
    return [
      method,
      `=COUNTIF(${SHEET_DATA}!$F$2:$F, A${row})`,
      `=SUMIF(${SHEET_DATA}!$F$2:$F, A${row}, ${SHEET_DATA}!$E$2:$E)`,
    ];
  });
  summary.getRange(methodStartRow, 1, methodRows.length, 3).setValues(methodRows);

  const methodTotalRow = methodStartRow + methodRows.length;
  summary
    .getRange(methodTotalRow, 1, 1, 3)
    .setValues([
      ['Total', `=SUM(B${methodStartRow}:B${methodTotalRow - 1})`, `=SUM(C${methodStartRow}:C${methodTotalRow - 1})`],
    ])
    .setFontWeight('bold')
    .setBackground(ACCENT_ROW_BG);

  summary.getRange(methodStartRow, 2, methodRows.length + 1, 1).setNumberFormat('#,##0');
  summary.getRange(methodStartRow, 3, methodRows.length + 1, 1).setNumberFormat('"Rp"#,##0');

  summary.setColumnWidth(1, 210);
  summary.setColumnWidth(2, 160);
  summary.setColumnWidth(3, 180);

  return summary;
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dataSheet = ss.getSheetByName(SHEET_DATA);
  if (!dataSheet || dataSheet.getLastRow() < 1) {
    setupSpreadsheet();
    dataSheet = ss.getSheetByName(SHEET_DATA);
  }
  return { ss, dataSheet };
}

function getConfiguredToken_() {
  const prop = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (prop !== null) {
    return String(prop).trim();
  }
  return String(DEFAULT_TOKEN || '').trim();
}

function verifyToken_(incomingToken) {
  const expected = getConfiguredToken_();
  if (!expected) {
    return true;
  }
  return String(incomingToken || '').trim() === expected;
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function errorResponse_(code, message) {
  return jsonResponse_({
    ok: false,
    code,
    error: message,
  });
}

function sanitizeCellText_(value, maxLen) {
  const trimmed = String(value == null ? '' : value).trim().slice(0, maxLen);
  if (!trimmed) {
    return '';
  }
  // Cegah Spreadsheet Formula Injection jika input diawali =, +, -, @, tab, atau CR
  if (/^[=+\-@\t\r]/.test(trimmed)) {
    return `'${trimmed}`;
  }
  return trimmed;
}

function formatDateCell_(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const text = String(value == null ? '' : value).trim();
  const match = /^(\d{4}-\d{2}-\d{2})/.exec(text);
  return match ? match[1] : text;
}

function isValidIsoDate_(dateStr) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
    return false;
  }
  const parts = dateStr.split('-').map(Number);
  const year = parts[0];
  const month = parts[1];
  const day = parts[2];
  const probe = new Date(Date.UTC(year, month - 1, day));
  return (
    probe.getUTCFullYear() === year &&
    probe.getUTCMonth() + 1 === month &&
    probe.getUTCDate() === day
  );
}

function validateExpense_(raw) {
  if (!raw || typeof raw !== 'object') {
    return { valid: false, error: 'Payload item tidak valid.' };
  }

  const tanggal = String(raw.tanggal || '').trim();
  if (!isValidIsoDate_(tanggal)) {
    return { valid: false, error: 'Tanggal harus berformat YYYY-MM-DD yang valid.' };
  }

  const nominal = Number(raw.nominal);
  if (!Number.isFinite(nominal) || !Number.isInteger(nominal) || nominal <= 0 || nominal > 1000000000000) {
    return { valid: false, error: 'Nominal harus bilangan bulat antara 1 sampai 1.000.000.000.000.' };
  }

  const kategori = sanitizeCellText_(raw.kategori, 60);
  if (!kategori) {
    return { valid: false, error: 'Kategori wajib diisi.' };
  }

  const deskripsi = sanitizeCellText_(raw.deskripsi, 150);
  if (!deskripsi) {
    return { valid: false, error: 'Deskripsi wajib diisi.' };
  }

  const metode = sanitizeCellText_(raw.metode || 'QRIS', 40);
  if (!metode) {
    return { valid: false, error: 'Metode pembayaran wajib diisi.' };
  }

  const catatan = sanitizeCellText_(raw.catatan || '', 250);
  const rawId = String(raw.id || '').trim().slice(0, 80);
  const id = rawId || Utilities.getUuid();

  return {
    valid: true,
    item: {
      id,
      tanggal,
      kategori,
      deskripsi,
      nominal,
      metode,
      catatan,
    },
  };
}

function readAllItems_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, DATA_HEADERS.length).getValues();
  const items = [];

  for (let i = 0; i < values.length; i += 1) {
    const row = values[i];
    const id = String(row[0] || '').trim();
    if (!id) continue;

    items.push({
      id,
      tanggal: formatDateCell_(row[1]),
      kategori: String(row[2] || '').trim(),
      deskripsi: String(row[3] || '').trim(),
      nominal: Number(row[4]) || 0,
      metode: String(row[5] || '').trim(),
      catatan: String(row[6] || '').trim(),
      createdAt: String(row[7] || '').trim(),
      updatedAt: String(row[8] || '').trim(),
    });
  }

  return items;
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !id) {
    return -1;
  }
  const target = String(id).trim();
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i += 1) {
    if (String(ids[i][0] || '').trim() === target) {
      return i + 2;
    }
  }
  return -1;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || 'list').trim().toLowerCase();
    const token = params.token || '';

    if (!verifyToken_(token)) {
      return errorResponse_('UNAUTHORIZED', 'Token rahasia tidak valid.');
    }

    const { ss, dataSheet } = ensureSheets_();

    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        version: API_VERSION,
        supportsNotificationIngest: true,
        supportsCrossAppDedup: true,
        spreadsheetName: ss.getName(),
        sheetName: dataSheet.getName(),
        totalRows: Math.max(0, dataSheet.getLastRow() - 1),
      });
    }

    if (action === 'list') {
      const month = String(params.month || '').trim();
      let items = readAllItems_(dataSheet);

      if (/^\d{4}-\d{2}$/.test(month)) {
        items = items.filter((item) => item.tanggal.startsWith(month));
      }

      items.sort((a, b) => {
        if (a.tanggal !== b.tanggal) {
          return a.tanggal < b.tanggal ? 1 : -1;
        }
        return (b.createdAt || '').localeCompare(a.createdAt || '');
      });

      return jsonResponse_({
        ok: true,
        items,
        syncedAt: new Date().toISOString(),
      });
    }

    return errorResponse_('UNKNOWN_ACTION', `Aksi GET "${action}" tidak dikenali.`);
  } catch (err) {
    return errorResponse_('INTERNAL_ERROR', err && err.message ? err.message : 'Terjadi kesalahan pada server Apps Script.');
  }
}

function decodeURIComponentSafe_(str) {
  try {
    return decodeURIComponent(str);
  } catch (_err) {
    return str;
  }
}

function parseFormUrlEncoded_(raw) {
  const out = {};
  if (!raw) return out;
  const pairs = String(raw).split('&');
  for (let i = 0; i < pairs.length; i += 1) {
    const part = pairs[i];
    if (!part) continue;
    const eqIdx = part.indexOf('=');
    const rawKey = eqIdx === -1 ? part : part.slice(0, eqIdx);
    const rawVal = eqIdx === -1 ? '' : part.slice(eqIdx + 1);
    const key = decodeURIComponentSafe_(rawKey.replace(/\+/g, ' '));
    const val = decodeURIComponentSafe_(rawVal.replace(/\+/g, ' '));
    if (key) {
      out[key] = val;
    }
  }
  return out;
}

function tryParseLenientJson_(raw) {
  let inString = false;
  let escaped = false;
  let fixed = '';
  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (!inString) {
      if (ch === '"') inString = true;
      fixed += ch;
    } else if (escaped) {
      fixed += ch;
      escaped = false;
    } else if (ch === '\\') {
      fixed += ch;
      escaped = true;
    } else if (ch === '"') {
      inString = false;
      fixed += ch;
    } else if (ch === '\n') {
      fixed += '\\n';
    } else if (ch === '\r') {
      fixed += '\\r';
    } else if (ch === '\t') {
      fixed += '\\t';
    } else {
      fixed += ch;
    }
  }
  try {
    return JSON.parse(fixed);
  } catch (_err) {
    return null;
  }
}

function parsePostPayload_(e) {
  const rawBody = e && e.postData && typeof e.postData.contents === 'string' ? e.postData.contents : '';
  const contentType = e && e.postData && e.postData.type ? String(e.postData.type).toLowerCase() : '';
  const params = e && e.parameter && typeof e.parameter === 'object' ? e.parameter : {};

  const paramObj = {};
  const paramKeys = Object.keys(params);
  for (let i = 0; i < paramKeys.length; i += 1) {
    const key = paramKeys[i];
    if (params[key] !== undefined && params[key] !== null) {
      paramObj[key] = String(params[key]);
    }
  }

  let bodyObj = null;
  const trimmedBody = rawBody.trim();

  if (trimmedBody) {
    if (contentType.indexOf('application/x-www-form-urlencoded') !== -1 && !trimmedBody.startsWith('{')) {
      bodyObj = parseFormUrlEncoded_(rawBody);
    } else if (trimmedBody.startsWith('{') || contentType.indexOf('json') !== -1) {
      try {
        bodyObj = JSON.parse(rawBody);
      } catch (_parseErr) {
        bodyObj = tryParseLenientJson_(rawBody);
        if (!bodyObj) {
          return { ok: false, code: 'BAD_JSON', error: 'Body permintaan harus berupa JSON yang valid.' };
        }
      }
      if (!bodyObj || typeof bodyObj !== 'object' || Array.isArray(bodyObj)) {
        return { ok: false, code: 'BAD_PAYLOAD', error: 'Payload JSON tidak valid.' };
      }
    } else if (trimmedBody.indexOf('=') !== -1) {
      bodyObj = parseFormUrlEncoded_(rawBody);
    } else {
      try {
        bodyObj = JSON.parse(rawBody);
      } catch (_otherErr) {
        return { ok: false, code: 'BAD_JSON', error: 'Body permintaan harus berupa JSON yang valid.' };
      }
      if (!bodyObj || typeof bodyObj !== 'object' || Array.isArray(bodyObj)) {
        return { ok: false, code: 'BAD_PAYLOAD', error: 'Payload JSON tidak valid.' };
      }
    }
  }

  const merged = bodyObj ? Object.assign({}, bodyObj) : {};
  for (let i = 0; i < paramKeys.length; i += 1) {
    const key = paramKeys[i];
    if (merged[key] === undefined || merged[key] === '') {
      merged[key] = paramObj[key];
    }
  }

  if (Object.keys(merged).length === 0) {
    return { ok: false, code: 'BAD_PAYLOAD', error: 'Payload JSON tidak valid.' };
  }

  return { ok: true, payload: merged };
}

function cleanAutomationField_(value) {
  const s = String(value == null ? '' : value).trim();
  if (!s) return '';
  if (/^\[(?:not_|notification)[a-z0-9_]*\]$/i.test(s) || /^%(?:evtprm\d+|an[a-z0-9_]+)$/i.test(s)) {
    return '';
  }
  return s;
}

function resolveNotificationDate_(rawDate, rawTimestamp) {
  const cleanedDate = cleanAutomationField_(rawDate);
  if (isValidIsoDate_(cleanedDate)) {
    return cleanedDate;
  }

  const ts = cleanAutomationField_(rawTimestamp);
  if (ts) {
    let dt = null;
    if (/^\d{10}$/.test(ts)) {
      dt = new Date(Number(ts) * 1000);
    } else if (/^\d{13}$/.test(ts)) {
      dt = new Date(Number(ts));
    } else {
      const probe = new Date(ts);
      if (!Number.isNaN(probe.getTime())) {
        dt = probe;
      }
    }
    if (dt && !Number.isNaN(dt.getTime())) {
      return Utilities.formatDate(dt, DEFAULT_TIMEZONE, 'yyyy-MM-dd');
    }
  }

  return Utilities.formatDate(new Date(), DEFAULT_TIMEZONE, 'yyyy-MM-dd');
}

function normalizePaymentApp_(app, pkg) {
  const cleanApp = cleanAutomationField_(app);
  const cleanPkg = cleanAutomationField_(pkg);
  const hay = `${cleanApp} ${cleanPkg}`.toLowerCase();

  const knownApps = [
    [/mybca|com\.bca\.mybca/i, 'myBCA', false],
    [/bca\s*mobile|com\.bca(?:\.|$)/i, 'BCA mobile', false],
    [/\bblu\b|bcadigital|com\.bcadigital/i, 'blu by BCA', false],
    [/sakuku/i, 'Sakuku', true],
    [/livin|mandiri/i, "Livin' Mandiri", false],
    [/brimo|bri\.co\.id|id\.co\.bri/i, 'BRImo', false],
    [/wondr|bni\.mobile|id\.co\.bni/i, 'wondr by BNI', false],
    [/gopay|com\.gopay/i, 'GoPay', true],
    [/gojek|com\.gojek/i, 'Gojek', true],
    [/\bovo\b|ovo\.id/i, 'OVO', true],
    [/\bdana\b|id\.dana/i, 'DANA', true],
    [/shopeepay|\bshopee\b|com\.shopee/i, 'ShopeePay', true],
    [/linkaja|com\.telkom\.mwallet/i, 'LinkAja', true],
    [/seabank|bankbkemobile|id\.co\.bankbkemobile/i, 'SeaBank', false],
    [/\bjago\b|com\.jago/i, 'Bank Jago', false],
    [/jenius|btpn/i, 'Jenius', false],
    [/\bbsi\b|byond|bankbsi/i, 'BSI / BYOND', false],
    [/octo|cimb/i, 'OCTO Mobile', false],
    [/ocbc/i, 'OCBC', false],
    [/permata/i, 'PermataMobile', false],
    [/danamon/i, 'Danamon', false],
    [/neobank|bankneo/i, 'Neobank', false],
    [/allobank|\ballo\b/i, 'Allo Bank', false],
    [/astrapay/i, 'AstraPay', true],
    [/i\.?saku/i, 'i.saku', true],
  ];

  for (let i = 0; i < knownApps.length; i += 1) {
    const [pattern, label, isEwallet] = knownApps[i];
    if (pattern.test(hay)) {
      return {
        label,
        isKnownPaymentApp: true,
        isEwallet,
      };
    }
  }

  return {
    label: cleanApp || cleanPkg,
    isKnownPaymentApp: false,
    isEwallet: false,
  };
}

function parseIdrNumber_(rawNum) {
  const s = String(rawNum || '').trim().replace(/[.,]+$/, '');
  if (!s) return NaN;

  let val = NaN;
  if (/^\d{1,3}(\.\d{3})+,\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(/\./g, '').replace(',', '.')));
  } else if (/^\d{1,3}(,\d{3})+\.\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(/,/g, '')));
  } else if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
    val = Number.parseInt(s.replace(/\./g, ''), 10);
  } else if (/^\d{1,3}(,\d{3})+$/.test(s)) {
    val = Number.parseInt(s.replace(/,/g, ''), 10);
  } else if (/^\d+[.,]\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(',', '.')));
  } else if (s.indexOf('.') !== -1 && s.indexOf(',') !== -1) {
    const lastDot = s.lastIndexOf('.');
    const lastComma = s.lastIndexOf(',');
    const decIdx = Math.max(lastDot, lastComma);
    const tail = s.slice(decIdx + 1);
    if (tail.length >= 1 && tail.length <= 2) {
      const intPart = s.slice(0, decIdx).replace(/[.,]/g, '');
      val = Math.round(Number(`${intPart}.${tail}`));
    } else {
      val = Number.parseInt(s.replace(/[.,]/g, ''), 10);
    }
  } else if (s.indexOf('.') !== -1 || s.indexOf(',') !== -1) {
    val = Number.parseInt(s.replace(/[.,]/g, ''), 10);
  } else {
    val = Number.parseInt(s, 10);
  }

  if (!Number.isFinite(val) || val < 1 || val > 1000000000000) {
    return NaN;
  }
  return val;
}

function extractNominalIdr_(text) {
  const src = String(text || '');
  const candidates = [];
  const prefixRegex = /(?:rp\.?|idr)\s*([0-9][0-9.,]*)/gi;
  let match;

  while ((match = prefixRegex.exec(src)) !== null) {
    const val = parseIdrNumber_(match[1]);
    if (Number.isFinite(val)) {
      candidates.push({ val, index: match.index });
    }
  }

  if (candidates.length === 0) {
    const suffixRegex = /\b([1-9][0-9.,]*)\s*(?:idr|rupiah)\b/gi;
    while ((match = suffixRegex.exec(src)) !== null) {
      const val = parseIdrNumber_(match[1]);
      if (Number.isFinite(val)) {
        candidates.push({ val, index: match.index });
      }
    }
  }

  if (candidates.length === 0) {
    return NaN;
  }

  let best = null;
  for (let i = 0; i < candidates.length; i += 1) {
    const item = candidates[i];
    const before = src.slice(Math.max(0, item.index - 45), item.index).toLowerCase();
    let score = 0;

    if (/(?:sisa\s+saldo|saldo\s+(?:[a-z0-9_]+\s+)?(?:akhir|tersisa|sekarang|anda|utama|tersedia|saat\s+ini)|tersisa|remaining\s+balance|ending\s+balance|current\s+balance|available\s+balance)/i.test(before)) {
      score -= 25;
    }
    if (/(?:cashback|diskon|potongan|hemat|voucher|bonus|poin|point|biaya\s+admin|admin\s+fee)/i.test(before.slice(-28))) {
      score -= 20;
    }
    if (/(?:sebesar|senilai|nominal|total|bayar|pembayaran|transaksi|qris|terpotong|terdebet|terdebit|didebet|paid|payment|amount|of)/i.test(before.slice(-35))) {
      score += 10;
    }

    if (!best || score > best.score) {
      best = { val: item.val, score };
    }
  }

  return best && best.score >= 0 ? best.val : NaN;
}

function extractRefId_(text) {
  const m = /(?:no\.?\s*ref(?:erensi)?|ref(?:erensi)?|rrn|id\s*transaksi|trx\s*id|transaction\s*id)\s*[:#\-]?\s*([A-Za-z0-9\-_]{5,40})/i.exec(String(text || ''));
  return m ? m[1].trim() : '';
}

function formatMerchantName_(raw) {
  let s = String(raw || '').replace(/\s+/g, ' ').trim();
  s = s.replace(/^[\s:;\-–—•|,."']+|[\s:;\-–—•|,."']+$/g, '').trim();
  if (!s) return '';

  const acronyms = new Set([
    'QRIS', 'SPBU', 'XXI', 'CGV', 'KFC', 'PLN', 'PDAM', 'BPJS', 'RSUD',
    'BRI', 'BCA', 'BNI', 'BSI', 'OVO', 'ATM', 'KRL', 'MRT', 'LRT',
    'ID', 'PT', 'CV', 'GM', 'K24', 'RS', 'JKT', 'BDG', 'SBY',
  ]);
  const brandCase = {
    GOFOOD: 'GoFood',
    GRABFOOD: 'GrabFood',
    SHOPEEFOOD: 'ShopeeFood',
    GOJEK: 'Gojek',
    GOPAY: 'GoPay',
    GORIDE: 'GoRide',
    GOCAR: 'GoCar',
    GOSEND: 'GoSend',
    GOMART: 'GoMart',
    SHOPEEPAY: 'ShopeePay',
    SEABANK: 'SeaBank',
  };

  if (s === s.toUpperCase() && /[A-Z]/.test(s) && s.length > 3) {
    s = s
      .split(' ')
      .map((word) => {
        const cleanWord = word.replace(/[^A-Z0-9]/g, '');
        if (Object.prototype.hasOwnProperty.call(brandCase, cleanWord)) {
          return word.replace(cleanWord, brandCase[cleanWord]);
        }
        if (acronyms.has(cleanWord)) return word;
        return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
      })
      .join(' ');
  }

  return s.slice(0, 120);
}

function cleanMerchantCandidate_(raw) {
  let s = String(raw || '').trim();
  if (!s) return '';

  s = s.split(/\s*[|\n•;!]|\.\s+/)[0].trim();
  s = s.replace(
    /\s+(?:telah\s+berhasil|sudah\s+berhasil|sukses\s+dilakukan|berhasil|sukses|selesai|telah|sudah|sebesar|senilai|nominal|dengan|menggunakan|pakai|via|melalui|dari\s+(?:kantong|rekening|saldo|akun|dompet|gopay|jago)|from\s+(?:your\s+)?(?:pocket|account|gopay|jago)|pada\s+(?:tanggal|tgl|pukul|jam)|ref(?:\s*id)?|no\.?\s*ref|id\s*transaksi|sisa\s+saldo|saldo|was\s+successful|successfully|succeeded|completed|using|with|(?:rp\.?|idr)\s*[0-9])\b.*$/i,
    '',
  );
  s = s.replace(/[\s,.\-–—:]+$/, '').trim();

  if (!s || s.length < 2) return '';
  if (/^[0-9\s.,:/\-]+$/.test(s)) return '';
  if (/^(?:qris|merchant|toko|penerima|rekening|aplikasi|saldo|tanggal|akun|dompet|pembayaran|transaksi|anda|kamu|berhasil|sukses|kantong)$/i.test(s)) {
    return '';
  }

  return formatMerchantName_(s);
}

function extractMerchant_(title, body, appLabel, metode) {
  const sources = [body, title];

  for (let i = 0; i < sources.length; i += 1) {
    const src = sources[i];
    if (!src) continue;
    const labeled = /(?:merchant|toko|penerima|tujuan|nama\s+merchant)\s*[:\-]\s*([^\n|•;]+)/i.exec(src);
    if (labeled) {
      const cleaned = cleanMerchantCandidate_(labeled[1]);
      if (cleaned) return cleaned;
    }
  }

  for (let i = 0; i < sources.length; i += 1) {
    const src = sources[i];
    if (!src) continue;
    const prepRegex = /\b(?:di|ke|pada|at|to)\s+/gi;
    let m;
    while ((m = prepRegex.exec(src)) !== null) {
      const rest = src.slice(m.index + m[0].length);
      if (/^qris\s+(?:di|ke|pada|at|to)\b/i.test(rest)) {
        continue;
      }
      const cleaned = cleanMerchantCandidate_(rest);
      if (cleaned) return cleaned;
    }
  }

  for (let i = 0; i < sources.length; i += 1) {
    const src = sources[i];
    if (!src) continue;
    const forRegex = /\buntuk\s+(?:pembayaran\s+|bayar\s+|transaksi\s+|pesanan\s+)?/gi;
    let m;
    while ((m = forRegex.exec(src)) !== null) {
      const rest = src.slice(m.index + m[0].length);
      const cleaned = cleanMerchantCandidate_(rest);
      if (cleaned) return cleaned;
    }
  }

  if (metode === 'QRIS') {
    return appLabel ? `Pembayaran QRIS (${appLabel})` : 'Pembayaran QRIS';
  }
  return appLabel ? `Pembayaran (${appLabel})` : 'Pembayaran Otomatis';
}

function inferCategory_(merchant, rawContext) {
  const rules = [
    [
      'Makan & Minum',
      /\b(?:gofood|go-?food|grabfood|grab-?food|shopeefood|shopee-?food|kopi|coffee|cafe|kafe|resto|restaurant|warung|warteg|bakmi|mie|bakso|soto|sate|geprek|ayam|nasi|padang|sushi|ramen|boba|tea|teh|chatime|mixue|starbucks|janji\s*jiwa|kenangan|fore|tuku|point\s*coffee|kfc|mcd|mcdonald|burger|pizza|hokben|solaria|richeese|gacoan|kuliner|makan|makanan|minum|jajan|roti|bakery|snack|kantin|food)\b/i,
    ],
    [
      'Transportasi',
      /\b(?:goride|go-?ride|gocar|go-?car|gosend|grabcar|grabbike|grabexpress|grab|maxim|bluebird|taksi|taxi|ojek|spbu|pertamina|shell|bp|vivo|bensin|bbm|pertamax|pertalite|parkir|parking|tol|e-?toll|etoll|krl|commuter|mrt|lrt|transjakarta|kai|kereta|busway|travel|tiket|pesawat|bandara|bengkel|tambal\s*ban|servis\s*motor|cuci\s*mobil)\b/i,
    ],
    [
      'Belanja Harian',
      /\b(?:gomart|grabmart|indomaret|alfamart|alfamidi|superindo|hypermart|transmart|lotte|ranch\s*market|farmers|familymart|lawson|circle\s*k|minimarket|supermarket|swalayan|kelontong|sembako|sayur|buah|pasar|\bshopee\b|tokopedia|lazada|blibli|belanja|[a-z0-9]+mart)\b/i,
    ],
    [
      'Tagihan & Utilitas',
      /\b(?:pln|listrik|token|pdam|air|bpjs|telkom|indihome|biznet|myrepublic|wifi|internet|pulsa|paket\s*data|telkomsel|indosat|\bxl\b|axis|smartfren|tagihan|iuran|pajak|pbb|asuransi)\b/i,
    ],
    [
      'Kesehatan',
      /\b(?:apotek|apotik|kimia\s*farma|k24|century|guardian|watsons|klinik|puskesmas|rumah\s*sakit|\brs\b|rsud|dokter|gigi|halodoc|alodokter|obat|vitamin|prodia|kesehatan)\b/i,
    ],
    [
      'Hiburan',
      /\b(?:xxi|cgv|cinepolis|bioskop|cinema|nonton|tiket\.com|traveloka|netflix|spotify|youtube|disney|vidio|game|steam|playstation|valorant|mobile\s*legends|karaoke|billiard|wisata|wahana|rekreasi|konser)\b/i,
    ],
    [
      'Pendidikan',
      /\b(?:buku|gramedia|alat\s*tulis|atk|fotokopi|fotocopy|print|cetak|kursus|les|bimbel|ruangguru|udemy|coursera|sekolah|kampus|kuliah|spp|ukt|pendidikan)\b/i,
    ],
  ];

  const targets = [String(merchant || ''), String(rawContext || '')];
  for (let t = 0; t < targets.length; t += 1) {
    const sample = targets[t];
    if (!sample) continue;
    for (let i = 0; i < rules.length; i += 1) {
      const [category, pattern] = rules[i];
      if (pattern.test(sample)) {
        return category;
      }
    }
  }

  return 'Lainnya';
}

function getConfiguredSelfKeywords_(payload) {
  const out = [];
  if (Array.isArray(SELF_TRANSFER_KEYWORDS)) {
    for (let i = 0; i < SELF_TRANSFER_KEYWORDS.length; i += 1) {
      const kw = String(SELF_TRANSFER_KEYWORDS[i] || '').trim().toLowerCase();
      if (kw.length >= 3) out.push(kw);
    }
  }

  const propVal = PropertiesService.getScriptProperties().getProperty('SELF_TRANSFER_KEYWORDS');
  if (propVal) {
    String(propVal)
      .split(',')
      .forEach((part) => {
        const kw = part.trim().toLowerCase();
        if (kw.length >= 3) out.push(kw);
      });
  }

  if (payload && payload.selfKeywords) {
    const rawList = Array.isArray(payload.selfKeywords)
      ? payload.selfKeywords
      : String(payload.selfKeywords).split(',');
    rawList.forEach((part) => {
      const kw = String(part || '').trim().toLowerCase();
      if (kw.length >= 3) out.push(kw);
    });
  }

  return out;
}

function buildDeterministicRefId_(refId) {
  const safe = String(refId || '').replace(/[^A-Za-z0-9_-]/g, '').toLowerCase();
  if (safe.length <= 48) {
    return `qris-ref-${safe}`;
  }
  let hash = 2166136261;
  for (let i = 0; i < safe.length; i += 1) {
    hash ^= safe.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return `qris-ref-${safe.slice(0, 32)}-${(hash >>> 0).toString(36)}`;
}

function parsePaymentNotification_(payload) {
  const appInfo = normalizePaymentApp_(payload.app || payload.appName, payload.pkg || payload.package || payload.packageName);
  const title = cleanAutomationField_(payload.title);
  const text = cleanAutomationField_(payload.text || payload.message || payload.body);
  const bigText = cleanAutomationField_(payload.bigText);

  let body = text;
  if (bigText && (!text || bigText.length >= text.length || bigText.toLowerCase().indexOf(text.toLowerCase()) !== -1)) {
    body = bigText;
  } else if (bigText && text && text.toLowerCase().indexOf(bigText.toLowerCase()) === -1) {
    body = `${text}\n${bigText}`;
  }

  const rawContext = [title, body].filter(Boolean).join('\n').trim();
  const fullText = [appInfo.label, rawContext].filter(Boolean).join('\n').trim();

  if (!rawContext) {
    return { matched: false, reason: 'Teks notifikasi kosong.' };
  }

  if (/\b(?:kode\s*otp|\botp\b|kode\s+verifikasi|verification\s+code|login\s+berhasil|perangkat\s+baru)\b/i.test(rawContext)) {
    return { matched: false, reason: 'Notifikasi OTP/keamanan diabaikan.' };
  }

  if (/\b(?:gagal|dibatalkan|batal|ditolak|kadaluarsa|kedaluwarsa|expired|menunggu\s+pembayaran|waiting\s+for\s+payment|pending|belum\s+dibayar|unpaid|failed|cancelled|canceled|declined|unsuccessful|tidak\s+berhasil)\b/i.test(rawContext)) {
    return { matched: false, reason: 'Status pembayaran gagal/pending/dibatalkan.' };
  }

  const hasCompletedCue = /\b(?:berhasil|sukses|selesai|successful|successfully|succeeded|completed|paid|terpotong|terdebet|terdebit|didebet)\b/i.test(rawContext);
  const isPromoPhrase = /\b(?:diskon\s+hingga|hemat\s+hingga|klaim\s+sekarang|gunakan\s+voucher|kode\s+promo|gratis\s+ongkir|menangkan|raih\s+hadiah|promo\s+spesial)\b/i.test(rawContext);
  if (isPromoPhrase || (/\b(?:promo|voucher|kupon)\b/i.test(rawContext) && !hasCompletedCue)) {
    return { matched: false, reason: 'Notifikasi promo/marketing diabaikan.' };
  }

  const hasQrisCue = /\b(?:qris|qr\s*payment|bayar\s*qr|scan\s*qr|qr\s*code)\b/i.test(rawContext);

  // Abaikan top-up, isi saldo, tarik/penarikan saldo, dan pindah kantong (bukan pengeluaran)
  if (
    !hasQrisCue &&
    /\b(?:top[\s\-]*up|isi\s+(?:ulang\s+)?saldo|pengisian\s+saldo|tarik\s+(?:saldo|dana)|penarikan\s+(?:saldo|dana)|pindah(?:kan)?\s+(?:saldo|dana|kantong)|move\s+(?:money|funds)|withdraw(?:al)?)\b/i.test(rawContext)
  ) {
    return { matched: false, reason: 'Notifikasi top-up/pindah saldo diabaikan.' };
  }

  // Abaikan dana masuk / terima transfer / saldo bertambah / refund
  if (
    /\b(?:terima\s+dana|dana\s+masuk|uang\s+masuk|saldo\s+masuk|saldo\s+bertambah|bertambah\s+sebesar|masuk\s+ke\s+(?:kantong|rekening|dompet|saldo)|diterima\s+di\s+(?:kantong|rekening)|kamu\s+menerima|anda\s+menerima|menerima\s+transfer|menerima\s+pembayaran|transfer\s+masuk|uang\s+diterima|dana\s+diterima|pembayaran\s+diterima|you\s+received|received\s+(?:rp\.?|idr)|credited\s+to|incoming\s+transfer|money\s+in|added\s+to\s+(?:your\s+)?(?:pocket|account|balance)|transferred\s+to\s+your|deposit\s+(?:of|berhasil|sukses|successful)|pencairan|refund|pengembalian\s+dana)\b/i.test(rawContext)
  ) {
    return { matched: false, reason: 'Notifikasi dana masuk/refund diabaikan.' };
  }

  const hasTransferOrBankMoveCue =
    /\b(?:transfer(?:\s+(?:ke|antar|dana|saldo|bank|rekening|sesama|keluar|berhasil|sukses))?|kirim\s+(?:uang|dana|saldo)|bank\s+transfer|virtual\s+account|\bva\b|bi-?fast|skn|rtgs|tarik\s+tunai|setor\s+tunai|\batm\b|auto\s*debit|kartu\s+kredit|credit\s+card)\b/i.test(rawContext);

  // Abaikan transfer ke rekening/kantong sendiri di semua mode jika cocok SELF_TRANSFER_KEYWORDS
  if (!hasQrisCue && hasTransferOrBankMoveCue) {
    const selfKeywords = getConfiguredSelfKeywords_(payload);
    if (selfKeywords.length > 0) {
      const lowerCtx = rawContext.toLowerCase();
      for (let i = 0; i < selfKeywords.length; i += 1) {
        if (lowerCtx.indexOf(selfKeywords[i]) !== -1) {
          return { matched: false, reason: 'Transfer ke rekening/kantong sendiri diabaikan.' };
        }
      }
    }
  }

  const hasStrongOutgoing =
    /\b(?:pembayaran(?:\s+qris)?|bayar(?:\s+qris)?|membayar|transaksi\s+(?:qris|gofood|go-?food|gojek|grabfood|shopeefood)|qris\s+payment|payment\s+(?:of|to|successful)|you\s+paid|paid\s+(?:rp\.?|idr|to|at)|saldo\s+(?:[a-z0-9_]+\s+)?terpotong|terpotong|terdebet|terdebit|didebet)\b/i.test(rawContext);
  if (/\b(?:cashback|bonus\s+saldo)\b/i.test(rawContext) && !hasStrongOutgoing) {
    return { matched: false, reason: 'Notifikasi cashback/bonus diabaikan.' };
  }

  const nominal = extractNominalIdr_(rawContext);
  if (!Number.isFinite(nominal)) {
    return { matched: false, reason: 'Nominal Rupiah pembayaran tidak ditemukan.' };
  }

  let filterMode = String(payload.filterMode || '').trim().toLowerCase();
  if (!filterMode) {
    const onlyQrisFlag = payload.onlyQris === true || String(payload.onlyQris || '').toLowerCase() === 'true';
    filterMode = onlyQrisFlag ? 'qris_only' : 'qris_smart';
  }

  const hasOutgoingCue =
    hasStrongOutgoing ||
    /\b(?:pembayaran|bayar|transaksi\s+berhasil|payment\s+successful|paid|terpotong|terdebet|terdebit|didebet|purchase|belanja)\b/i.test(rawContext);
  const isInAppOrderCue =
    /\b(?:gofood|go-?food|grabfood|grab-?food|shopeefood|shopee-?food|goride|go-?ride|gocar|go-?car|gosend|gomart|gojek|grabcar|grabbike|tokopedia|lazada|blibli|tiktok\s*shop|google\s*play|app\s*store|netflix|spotify|kantong\s*jago|jago\s*pocket)\b/i.test(rawContext);

  let metode = 'QRIS';
  if (filterMode === 'qris_only') {
    if (!hasQrisCue) {
      return { matched: false, reason: 'Mode qris_only: kata kunci QRIS tidak ditemukan.' };
    }
  } else if (filterMode === 'all_expenses') {
    if (!hasQrisCue && !hasOutgoingCue && !/\btransfer\b/i.test(rawContext)) {
      return { matched: false, reason: 'Bukan notifikasi pengeluaran yang terverifikasi.' };
    }
    if (hasQrisCue) {
      metode = 'QRIS';
    } else if (/\b(?:transfer|kirim\s+(?:uang|dana|saldo)|virtual\s+account|\bva\b|bi-?fast|skn|rtgs)\b/i.test(rawContext)) {
      metode = 'Transfer Bank';
    } else if (/\b(?:kartu\s+kredit|kartu\s+debit|credit\s+card|debit\s+card)\b/i.test(rawContext)) {
      metode = 'Kartu';
    } else if (isInAppOrderCue || appInfo.isEwallet) {
      metode = 'E-Wallet';
    }
  } else {
    // qris_smart (default): catat semua QRIS eksplisit (termasuk ShopeePay/bank),
    // serta pembayaran merchant/in-app keluar (misal GoFood via Jago / GoPay) sambil
    // memblokir transfer bank/pindah saldo (misal ShopeePay -> Bank Jago).
    if (!hasQrisCue && !(hasOutgoingCue && !hasTransferOrBankMoveCue)) {
      return {
        matched: false,
        reason: hasTransferOrBankMoveCue
          ? 'Transfer/pindah saldo antar rekening diabaikan pada mode QRIS.'
          : 'Bukan pembayaran QRIS/merchant (sinyal pembayaran kurang).',
      };
    }
    if (!hasQrisCue && isInAppOrderCue) {
      metode = 'E-Wallet';
    }
  }

  const merchant = extractMerchant_(title, body, appInfo.label, metode);
  const kategori = inferCategory_(merchant, rawContext);
  const refId = extractRefId_(rawContext);
  const tanggal = resolveNotificationDate_(payload.tanggal, payload.timestamp);
  const id = refId ? buildDeterministicRefId_(refId) : `kh-${Utilities.getUuid().slice(0, 12)}`;

  const noteParts = [metode === 'QRIS' ? 'Auto QRIS' : 'Auto Notif'];
  if (appInfo.label) noteParts.push(appInfo.label);
  let catatan = noteParts.join(' • ');
  if (refId) {
    catatan += ` | Ref: ${refId}`;
  }
  catatan = sanitizeCellText_(catatan, 250);

  return {
    matched: true,
    item: {
      id,
      tanggal,
      kategori,
      deskripsi: sanitizeCellText_(merchant, 150),
      nominal,
      metode,
      catatan,
    },
    meta: {
      app: appInfo.label,
      refId,
      filterMode,
      matchedBy: hasQrisCue ? 'qris_keyword' : (isInAppOrderCue ? 'in_app_payment' : 'payment_cue'),
      rawSnippet: fullText.slice(0, 160),
    },
  };
}

function parseAutoNoteMeta_(noteText) {
  const s = String(noteText || '').trim();
  const m = /^Auto\s+(?:QRIS|Notif)(?:\s*[•\-]\s*([^|]+))?/i.exec(s);
  if (!m) {
    return { isAuto: false, apps: [] };
  }
  const apps = m[1]
    ? m[1]
        .split('+')
        .map((part) => part.trim().toLowerCase())
        .filter(Boolean)
    : [];
  return { isAuto: true, apps };
}

function getMerchantSpecificity_(desc) {
  const s = String(desc || '').trim().toLowerCase();
  if (!s || /^pembayaran\b/.test(s)) return 0;
  if (/^(?:gojek|gopay|jago|bank\s*jago|shopee|shopeepay|grab|ovo|dana|tokopedia|blibli|lazada|mybca|bca\s*mobile|brimo|livin'?(?:\s*mandiri)?|seabank|blu(?:\s*by\s*bca)?|wondr(?:\s*by\s*bni)?)$/.test(s)) {
    return 1;
  }
  if (/^(?:gofood|go-?food|grabfood|grab-?food|shopeefood|shopee-?food|goride|go-?ride|gocar|go-?car|gosend|gomart|gojek\s*\/\s*gofood)$/.test(s)) {
    return 2;
  }
  return 3;
}

function canCrossAppMerge_(existingDesc, incomingDesc) {
  const specA = getMerchantSpecificity_(existingDesc);
  const specB = getMerchantSpecificity_(incomingDesc);
  // Jika salah satu generik (misal "Gojek", "GoFood", "Pembayaran (...)"), besar kemungkinan pasangan linked payment
  if (specA <= 2 || specB <= 2) {
    return true;
  }

  // Jika keduanya nama merchant spesifik, hanya gabung bila berbagi kata bermakna (misal nama resto yang sama)
  const stopWords = new Set(['pt', 'cv', 'tbk', 'id', 'indonesia', 'toko', 'warung', 'kedai', 'resto', 'cafe', 'kafe', 'the', 'dan', 'di', 'ke']);
  const tokenize = (text) =>
    String(text || '')
      .toLowerCase()
      .replace(/[^a-z0-9\s]/g, ' ')
      .split(/\s+/)
      .filter((w) => w.length >= 3 && !stopWords.has(w));

  const tokensA = new Set(tokenize(existingDesc));
  const tokensB = tokenize(incomingDesc);
  for (let i = 0; i < tokensB.length; i += 1) {
    if (tokensA.has(tokensB[i])) {
      return true;
    }
  }
  return false;
}

function mergeAutoNotes_(existingNote, incomingApp, incomingRefId) {
  let base = String(existingNote || '').trim();
  let refPart = '';
  const refIdx = base.indexOf('| Ref:');
  if (refIdx !== -1) {
    refPart = base.slice(refIdx).trim();
    base = base.slice(0, refIdx).trim();
  }

  if (incomingApp) {
    const cleanApp = String(incomingApp).trim();
    if (cleanApp && base.toLowerCase().indexOf(cleanApp.toLowerCase()) === -1) {
      if (base.indexOf('•') !== -1) {
        base = `${base} + ${cleanApp}`;
      } else if (base) {
        base = `${base} • ${cleanApp}`;
      } else {
        base = `Auto Notif • ${cleanApp}`;
      }
    }
  }

  if (!refPart && incomingRefId) {
    refPart = `| Ref: ${incomingRefId}`;
  }

  return sanitizeCellText_(refPart ? `${base} ${refPart}` : base, 250);
}

function findDuplicateMatch_(sheet, item, meta, nowDate) {
  if (meta && meta.refId) {
    const existingRowNum = findRowById_(sheet, item.id);
    if (existingRowNum !== -1) {
      return { type: 'ref_id', rowNum: existingRowNum, id: item.id };
    }
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const startRow = Math.max(2, lastRow - 29);
  const rowCount = lastRow - startRow + 1;
  const rows = sheet.getRange(startRow, 1, rowCount, DATA_HEADERS.length).getValues();
  const targetDesc = String(item.deskripsi || '').trim().toLowerCase();
  const incomingApp = String(meta && meta.app ? meta.app : '').trim().toLowerCase();
  const nowMs = nowDate.getTime();

  for (let i = rows.length - 1; i >= 0; i -= 1) {
    const row = rows[i];
    const rowNum = startRow + i;
    const rowId = String(row[0] || '').trim();
    const rowDate = formatDateCell_(row[1]);
    const rowDescRaw = String(row[3] || '').trim();
    const rowDesc = rowDescRaw.toLowerCase();
    const rowNominal = Number(row[4]) || 0;
    const rowMethod = String(row[5] || '').trim();
    const rowNote = String(row[6] || '').trim();
    const rowCreatedAt = String(row[7] || '').trim();

    if (rowDate !== item.tanggal || rowNominal !== item.nominal) {
      continue;
    }

    const createdMs = Date.parse(rowCreatedAt);
    if (!Number.isFinite(createdMs)) continue;
    const diffMs = Math.abs(nowMs - createdMs);

    // 1. Duplikat identik dari aplikasi/transaksi yang sama dalam 120 detik
    if (rowMethod === item.metode && rowDesc === targetDesc && diffMs <= DEDUP_WINDOW_SECONDS * 1000) {
      return { type: 'same_window', rowNum, id: rowId };
    }

    // 2. Deduplikasi lintas-aplikasi (misal Bank Jago + Gojek untuk GoFood yang sama) dalam 60 detik
    if (diffMs <= CROSS_APP_DEDUP_WINDOW_SECONDS * 1000 && incomingApp) {
      const noteMeta = parseAutoNoteMeta_(rowNote);
      if (
        noteMeta.isAuto &&
        noteMeta.apps.length > 0 &&
        noteMeta.apps.indexOf(incomingApp) === -1 &&
        canCrossAppMerge_(rowDescRaw, item.deskripsi)
      ) {
        return { type: 'cross_app', rowNum, id: rowId, existingRow: row };
      }
    }
  }

  return null;
}

function enrichCrossAppRow_(sheet, rowNum, existingRow, incomingItem, meta, nowIso) {
  const existingId = String(existingRow[0] || '').trim();
  const existingDate = formatDateCell_(existingRow[1]);
  const existingCat = String(existingRow[2] || '').trim() || 'Lainnya';
  const existingDesc = String(existingRow[3] || '').trim();
  const existingNominal = Number(existingRow[4]) || incomingItem.nominal;
  const existingMethod = String(existingRow[5] || '').trim() || incomingItem.metode;
  const existingNote = String(existingRow[6] || '').trim();
  const existingCreatedAt = String(existingRow[7] || '').trim() || nowIso;

  const nextDesc =
    getMerchantSpecificity_(incomingItem.deskripsi) > getMerchantSpecificity_(existingDesc)
      ? incomingItem.deskripsi
      : existingDesc;
  const nextCat =
    existingCat === 'Lainnya' && incomingItem.kategori !== 'Lainnya'
      ? incomingItem.kategori
      : existingCat;
  const nextMethod =
    existingMethod !== 'QRIS' && incomingItem.metode === 'QRIS'
      ? 'QRIS'
      : existingMethod;
  const nextNote = mergeAutoNotes_(existingNote, meta && meta.app, meta && meta.refId);

  const changed =
    nextDesc !== existingDesc ||
    nextCat !== existingCat ||
    nextMethod !== existingMethod ||
    nextNote !== existingNote;

  if (changed) {
    sheet.getRange(rowNum, 3, 1, 5).setValues([[
      nextCat,
      nextDesc,
      existingNominal,
      nextMethod,
      nextNote,
    ]]);
    sheet.getRange(rowNum, 5).setNumberFormat('"Rp"#,##0');
    sheet.getRange(rowNum, 9).setValue(nowIso);
    sheet.getRange(rowNum, 9).setNumberFormat('@');
  }

  return {
    id: existingId,
    tanggal: existingDate,
    kategori: nextCat,
    deskripsi: nextDesc,
    nominal: existingNominal,
    metode: nextMethod,
    catatan: nextNote,
    createdAt: existingCreatedAt,
    updatedAt: changed ? nowIso : String(existingRow[8] || '').trim() || existingCreatedAt,
  };
}

function appendNotificationLog_(ss, entry) {
  if (!ENABLE_NOTIFICATION_LOG || !ss) return;

  let logSheet = ss.getSheetByName(SHEET_NOTIF_LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_NOTIF_LOG);
    const headerRange = logSheet.getRange(1, 1, 1, NOTIF_LOG_HEADERS.length);
    headerRange.setValues([NOTIF_LOG_HEADERS]);
    headerRange
      .setBackground(HEADER_BG)
      .setFontColor(HEADER_FG)
      .setFontWeight('bold')
      .setVerticalAlignment('middle');
    logSheet.setRowHeight(1, 30);
    logSheet.setFrozenRows(1);
    const widths = [175, 130, 180, 320, 100, 220, 150, 120, 180];
    widths.forEach((w, idx) => logSheet.setColumnWidth(idx + 1, w));
  }

  const timeText = Utilities.formatDate(new Date(), DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const row = [
    timeText,
    sanitizeCellText_(entry.app || '', 60),
    sanitizeCellText_(entry.title || '', 120),
    sanitizeCellText_(entry.text || '', 240),
    sanitizeCellText_(entry.status || '', 30),
    sanitizeCellText_(entry.reason || '', 180),
    sanitizeCellText_(entry.txId || '', 80),
    Number(entry.nominal) > 0 ? Number(entry.nominal) : '',
    sanitizeCellText_(entry.merchant || '', 140),
  ];

  const nextRow = logSheet.getLastRow() + 1;
  logSheet.getRange(nextRow, 1, 1, NOTIF_LOG_HEADERS.length).setValues([row]);
  logSheet.getRange(nextRow, 1).setNumberFormat('@');
  if (row[7] !== '') {
    logSheet.getRange(nextRow, 8).setNumberFormat('"Rp"#,##0');
  }

  const dataRowCount = logSheet.getLastRow() - 1;
  if (dataRowCount > MAX_NOTIF_LOG_ROWS) {
    logSheet.deleteRows(2, dataRowCount - MAX_NOTIF_LOG_ROWS);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const parsedRequest = parsePostPayload_(e);
    if (!parsedRequest.ok) {
      return errorResponse_(parsedRequest.code, parsedRequest.error);
    }
    const payload = parsedRequest.payload;

    if (!verifyToken_(payload.token)) {
      return errorResponse_('UNAUTHORIZED', 'Token rahasia tidak valid.');
    }

    lock.waitLock(10000);
    const { ss, dataSheet } = ensureSheets_();
    const action = String(payload.action || '').trim().toLowerCase();
    const nowDate = new Date();
    const nowIso = nowDate.toISOString();

    if (action === 'ingest_notification') {
      const dryRun = payload.dryRun === true || String(payload.dryRun || '').toLowerCase() === 'true';
      const parsed = parsePaymentNotification_(payload);

      if (!parsed.matched) {
        if (!dryRun) {
          appendNotificationLog_(ss, {
            app: cleanAutomationField_(payload.app || payload.appName || payload.pkg || payload.package || payload.packageName),
            title: cleanAutomationField_(payload.title),
            text: cleanAutomationField_(payload.bigText || payload.text || payload.message),
            status: 'IGNORED',
            reason: parsed.reason,
          });
        }
        return jsonResponse_({
          ok: true,
          status: 'ignored',
          reason: parsed.reason,
        });
      }

      if (dryRun) {
        return jsonResponse_({
          ok: true,
          status: 'dry_run',
          item: parsed.item,
          meta: parsed.meta,
        });
      }

      const dupMatch = findDuplicateMatch_(dataSheet, parsed.item, parsed.meta, nowDate);
      if (dupMatch) {
        if (dupMatch.type === 'cross_app') {
          const mergedItem = enrichCrossAppRow_(
            dataSheet,
            dupMatch.rowNum,
            dupMatch.existingRow,
            parsed.item,
            parsed.meta,
            nowIso,
          );
          appendNotificationLog_(ss, {
            app: parsed.meta.app,
            title: cleanAutomationField_(payload.title),
            text: cleanAutomationField_(payload.bigText || payload.text || payload.message),
            status: 'MERGED',
            reason: `Digabung lintas aplikasi ke ${dupMatch.id}`,
            txId: dupMatch.id,
            nominal: mergedItem.nominal,
            merchant: mergedItem.deskripsi,
          });
          return jsonResponse_({
            ok: true,
            status: 'duplicate',
            merged: true,
            skipped: true,
            duplicateOf: dupMatch.id,
            item: mergedItem,
          });
        }

        appendNotificationLog_(ss, {
          app: parsed.meta.app,
          title: cleanAutomationField_(payload.title),
          text: cleanAutomationField_(payload.bigText || payload.text || payload.message),
          status: 'DUPLICATE',
          reason: `Duplikat dari ${dupMatch.id}`,
          txId: dupMatch.id,
          nominal: parsed.item.nominal,
          merchant: parsed.item.deskripsi,
        });
        return jsonResponse_({
          ok: true,
          status: 'duplicate',
          skipped: true,
          duplicateOf: dupMatch.id,
          item: parsed.item,
        });
      }

      const check = validateExpense_(parsed.item);
      if (!check.valid) {
        return errorResponse_('VALIDATION_ERROR', check.error);
      }
      const item = check.item;
      const newRow = dataSheet.getLastRow() + 1;
      const rowValues = [
        item.id,
        item.tanggal,
        item.kategori,
        item.deskripsi,
        item.nominal,
        item.metode,
        item.catatan,
        nowIso,
        nowIso,
      ];
      dataSheet.getRange(newRow, 1, 1, DATA_HEADERS.length).setValues([rowValues]);
      dataSheet.getRange(newRow, 2).setNumberFormat('@');
      dataSheet.getRange(newRow, 5).setNumberFormat('"Rp"#,##0');
      dataSheet.getRange(newRow, 8, 1, 2).setNumberFormat('@');

      appendNotificationLog_(ss, {
        app: parsed.meta.app,
        title: cleanAutomationField_(payload.title),
        text: cleanAutomationField_(payload.bigText || payload.text || payload.message),
        status: 'SAVED',
        reason: parsed.meta.matchedBy,
        txId: item.id,
        nominal: item.nominal,
        merchant: item.deskripsi,
      });

      return jsonResponse_({
        ok: true,
        status: 'saved',
        item: {
          ...item,
          createdAt: nowIso,
          updatedAt: nowIso,
        },
        meta: parsed.meta,
      });
    }

    if (action === 'create') {
      const check = validateExpense_(payload.item);
      if (!check.valid) {
        return errorResponse_('VALIDATION_ERROR', check.error);
      }
      const item = check.item;
      const existingRow = findRowById_(dataSheet, item.id);
      if (existingRow !== -1) {
        return errorResponse_('DUPLICATE_ID', 'ID transaksi sudah ada di spreadsheet.');
      }

      const createdAt = String(payload.item.createdAt || nowIso);
      const updatedAt = nowIso;
      const newRow = dataSheet.getLastRow() + 1;
      const rowValues = [
        item.id,
        item.tanggal,
        item.kategori,
        item.deskripsi,
        item.nominal,
        item.metode,
        item.catatan,
        createdAt,
        updatedAt,
      ];
      dataSheet.getRange(newRow, 1, 1, DATA_HEADERS.length).setValues([rowValues]);
      dataSheet.getRange(newRow, 2).setNumberFormat('@');
      dataSheet.getRange(newRow, 5).setNumberFormat('"Rp"#,##0');
      dataSheet.getRange(newRow, 8, 1, 2).setNumberFormat('@');

      return jsonResponse_({
        ok: true,
        item: {
          ...item,
          createdAt,
          updatedAt,
        },
      });
    }

    if (action === 'bulk_create') {
      const incoming = Array.isArray(payload.items) ? payload.items : [];
      if (incoming.length === 0) {
        return jsonResponse_({ ok: true, addedCount: 0, skippedCount: 0 });
      }
      if (incoming.length > 200) {
        return errorResponse_('BATCH_TOO_LARGE', 'Maksimal 200 item per batch sinkronisasi.');
      }

      const lastRow = dataSheet.getLastRow();
      const existingIds = new Set();
      if (lastRow >= 2) {
        const idCol = dataSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < idCol.length; i += 1) {
          const val = String(idCol[i][0] || '').trim();
          if (val) existingIds.add(val);
        }
      }

      const rowsToInsert = [];
      let skippedCount = 0;

      for (let i = 0; i < incoming.length; i += 1) {
        const raw = incoming[i];
        const check = validateExpense_(raw);
        if (!check.valid) {
          return errorResponse_('VALIDATION_ERROR', `Item ke-${i + 1}: ${check.error}`);
        }
        const item = check.item;
        if (existingIds.has(item.id)) {
          skippedCount += 1;
          continue;
        }
        existingIds.add(item.id);
        rowsToInsert.push([
          item.id,
          item.tanggal,
          item.kategori,
          item.deskripsi,
          item.nominal,
          item.metode,
          item.catatan,
          String(raw.createdAt || nowIso),
          nowIso,
        ]);
      }

      if (rowsToInsert.length > 0) {
        const startRow = dataSheet.getLastRow() + 1;
        dataSheet.getRange(startRow, 1, rowsToInsert.length, DATA_HEADERS.length).setValues(rowsToInsert);
        dataSheet.getRange(startRow, 2, rowsToInsert.length, 1).setNumberFormat('@');
        dataSheet.getRange(startRow, 5, rowsToInsert.length, 1).setNumberFormat('"Rp"#,##0');
        dataSheet.getRange(startRow, 8, rowsToInsert.length, 2).setNumberFormat('@');
      }

      return jsonResponse_({
        ok: true,
        addedCount: rowsToInsert.length,
        skippedCount,
      });
    }

    if (action === 'update') {
      const check = validateExpense_(payload.item);
      if (!check.valid) {
        return errorResponse_('VALIDATION_ERROR', check.error);
      }
      const item = check.item;
      const rowNum = findRowById_(dataSheet, item.id);
      if (rowNum === -1) {
        return errorResponse_('NOT_FOUND', 'Transaksi tidak ditemukan di spreadsheet.');
      }

      const createdAt = String(dataSheet.getRange(rowNum, 8).getValue() || nowIso);
      dataSheet.getRange(rowNum, 2, 1, 6).setValues([[
        item.tanggal,
        item.kategori,
        item.deskripsi,
        item.nominal,
        item.metode,
        item.catatan,
      ]]);
      dataSheet.getRange(rowNum, 9).setValue(nowIso);
      dataSheet.getRange(rowNum, 2).setNumberFormat('@');
      dataSheet.getRange(rowNum, 5).setNumberFormat('"Rp"#,##0');

      return jsonResponse_({
        ok: true,
        item: {
          ...item,
          createdAt,
          updatedAt: nowIso,
        },
      });
    }

    if (action === 'delete') {
      const id = String(payload.id || '').trim();
      const rowNum = findRowById_(dataSheet, id);
      if (rowNum === -1) {
        return errorResponse_('NOT_FOUND', 'Transaksi tidak ditemukan di spreadsheet.');
      }
      dataSheet.deleteRow(rowNum);
      return jsonResponse_({ ok: true, id });
    }

    return errorResponse_('UNKNOWN_ACTION', `Aksi POST "${action}" tidak dikenali.`);
  } catch (err) {
    return errorResponse_('INTERNAL_ERROR', err && err.message ? err.message : 'Terjadi kesalahan saat menyimpan ke spreadsheet.');
  } finally {
    try {
      lock.releaseLock();
    } catch (_releaseErr) {
      // Lock belum sempat diambil atau sudah dilepas
    }
  }
}
