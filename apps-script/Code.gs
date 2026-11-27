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
 * 4. Salin URL Web App ke dialog "Pengaturan Sheets" di website KasHarian.
 */

const API_VERSION = '1.0.0';
const SHEET_DATA = 'Pengeluaran';
const SHEET_SUMMARY = 'Ringkasan';

// Ganti token ini dengan kata sandi/PIN rahasia Anda sendiri sebelum deploy.
// Jika Anda mengisi string kosong '' (tidak disarankan), akses dibuka tanpa token.
const DEFAULT_TOKEN = 'GANTI_TOKEN_RAHASIA_ANDA';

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

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '';
    let payload;
    try {
      payload = JSON.parse(rawBody);
    } catch (_parseErr) {
      return errorResponse_('BAD_JSON', 'Body permintaan harus berupa JSON yang valid.');
    }

    if (!payload || typeof payload !== 'object') {
      return errorResponse_('BAD_PAYLOAD', 'Payload JSON tidak valid.');
    }

    if (!verifyToken_(payload.token)) {
      return errorResponse_('UNAUTHORIZED', 'Token rahasia tidak valid.');
    }

    lock.waitLock(10000);
    const { dataSheet } = ensureSheets_();
    const action = String(payload.action || '').trim().toLowerCase();
    const nowIso = new Date().toISOString();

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
