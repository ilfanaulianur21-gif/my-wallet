/**
 * My Wallet — Google Apps Script Backend
 * Menyimpan & menyinkronkan data transaksi serta pengaturan ke Google Sheets.
 */

const SHEET_TRANSACTIONS = 'Transaksi';
const SHEET_SETTINGS = 'Pengaturan';

/**
 * Menampilkan aplikasi web My Wallet saat URL deployment dibuka.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('My Wallet — Keuangan Pribadi, Tabungan & Dana Darurat')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Mendapatkan Spreadsheet aktif (bound) atau fallback ke Spreadsheet standalone
 * yang ID-nya tersimpan di Script Properties (dibuat otomatis jika belum ada).
 */
function getSpreadsheet_() {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }
  if (ss) return ss;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
      if (ss) return ss;
    } catch (e) {
      // ID lama tidak valid atau file sudah dihapus, lanjut buat baru
    }
  }

  ss = SpreadsheetApp.create('My Wallet — Database Keuangan');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

/**
 * Jalankan fungsi ini satu kali secara manual dari editor Apps Script
 * untuk memicu izin otorisasi & memastikan sheet siap digunakan.
 */
function setupSpreadsheet() {
  const sheets = getOrCreateSheets_();
  return {
    success: true,
    spreadsheetName: sheets.ss.getName(),
    spreadsheetUrl: sheets.ss.getUrl()
  };
}

/**
 * Memastikan sheet "Transaksi" dan "Pengaturan" sudah tersedia dengan header rapi.
 */
function getOrCreateSheets_() {
  const ss = getSpreadsheet_();

  // 1. Sheet Transaksi
  let txSheet = ss.getSheetByName(SHEET_TRANSACTIONS);
  if (!txSheet) {
    txSheet = ss.insertSheet(SHEET_TRANSACTIONS);
    txSheet.appendRow(['ID', 'Tanggal', 'Jenis', 'Kategori', 'Nominal', 'Catatan']);
    txSheet.getRange(1, 1, 1, 6)
      .setFontWeight('bold')
      .setBackground('#059669')
      .setFontColor('#ffffff');
    txSheet.setFrozenRows(1);
    txSheet.setColumnWidths(1, 6, 140);
  }

  // 2. Sheet Pengaturan
  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['Kunci', 'Nilai']);
    settingsSheet.getRange(1, 1, 1, 2)
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    settingsSheet.setFrozenRows(1);

    // Nilai default awal
    const defaults = [
      ['emergencyTargetMode', 'auto3'],
      ['emergencyManualTarget', '15000000'],
      ['dailyBudgetMode', 'auto'],
      ['paydayDate', '1'],
      ['dailyManualBudget', '100000'],
      ['themeMode', 'default'],
      ['themePreset', 'default'],
      ['bgOverlay', '25'],
      ['bgBlur', '2'],
      ['cardOpacity', '95'],
      ['autoRandomBg', 'false'],
      ['uiTheme', 'minimalist'],
      ['uiCardStyle', 'default'],
      ['uiAccent', 'emerald'],
      ['uiRadius', 'rounded'],
      ['uiDensity', 'comfortable']
    ];
    settingsSheet.getRange(2, 1, defaults.length, 2).setValues(defaults);
  }

  return { ss: ss, txSheet: txSheet, settingsSheet: settingsSheet };
}

/**
 * Helper untuk memformat tanggal dari cell Google Sheets menjadi string YYYY-MM-DD.
 */
function formatDateCell_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone() || 'Asia/Makassar';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).slice(0, 10);
}

/**
 * Mengambil seluruh data transaksi dan pengaturan saat aplikasi pertama kali dibuka.
 */
function getInitialData() {
  try {
    const sheets = getOrCreateSheets_();
    const txValues = sheets.txSheet.getDataRange().getValues();
    const transactions = [];

    // Mulai dari baris ke-2 (indeks 1) untuk melewati header
    for (let i = 1; i < txValues.length; i++) {
      const row = txValues[i];
      if (!row[0] && !row[4]) continue; // Lewati baris kosong
      const parsedAmount = Number(row[4]);
      transactions.push({
        id: String(row[0] || ''),
        date: formatDateCell_(row[1]),
        type: String(row[2] || 'expense'),
        category: String(row[3] || 'Lainnya'),
        amount: isFinite(parsedAmount) ? parsedAmount : 0,
        note: String(row[5] || '')
      });
    }

    // Baca pengaturan
    const setValues = sheets.settingsSheet.getDataRange().getValues();
    const settings = {
      emergencyTargetMode: 'auto3',
      emergencyManualTarget: 15000000,
      dailyBudgetMode: 'auto',
      paydayDate: 1,
      dailyManualBudget: 100000,
      themeMode: 'default',
      themePreset: 'default',
      bgOverlay: 25,
      bgBlur: 2,
      cardOpacity: 95,
      autoRandomBg: false,
      uiTheme: 'minimalist',
      uiCardStyle: 'default',
      uiAccent: 'emerald',
      uiRadius: 'rounded',
      uiDensity: 'comfortable'
    };

    for (let j = 1; j < setValues.length; j++) {
      const key = String(setValues[j][0] || '').trim();
      const rawVal = setValues[j][1];
      if (!key) continue;

      if (
        key === 'emergencyManualTarget' ||
        key === 'paydayDate' ||
        key === 'dailyManualBudget' ||
        key === 'bgOverlay' ||
        key === 'bgBlur' ||
        key === 'cardOpacity'
      ) {
        const numVal = Number(rawVal);
        if (String(rawVal).trim() !== '' && isFinite(numVal)) {
          settings[key] = numVal;
        }
      } else if (key === 'autoRandomBg') {
        settings[key] = String(rawVal) === 'true';
      } else {
        settings[key] = String(rawVal);
      }
    }

    return {
      success: true,
      transactions: transactions,
      settings: settings,
      spreadsheetUrl: sheets.ss.getUrl()
    };
  } catch (err) {
    return {
      success: false,
      error: err && err.message ? err.message : String(err)
    };
  }
}

/**
 * Menambahkan satu atau beberapa transaksi sekaligus (misal: Gaji + alokasi tabungan otomatis).
 * @param {Array<Object>} txList Daftar objek transaksi
 */
function addTransactions(txList) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (!Array.isArray(txList) || txList.length === 0) {
      return { success: false, error: 'Daftar transaksi kosong.' };
    }

    const sheets = getOrCreateSheets_();
    const rows = txList.map(function (tx) {
      return [
        String(tx.id || ''),
        String(tx.date || ''),
        String(tx.type || 'expense'),
        String(tx.category || 'Lainnya'),
        Number(tx.amount) || 0,
        String(tx.note || '')
      ];
    });

    const startRow = sheets.txSheet.getLastRow() + 1;
    sheets.txSheet.getRange(startRow, 1, rows.length, 6).setValues(rows);

    // Format kolom Nominal sebagai angka ribuan
    sheets.txSheet.getRange(startRow, 5, rows.length, 1).setNumberFormat('#,##0');

    return { success: true, count: rows.length };
  } catch (err) {
    return { success: false, error: err && err.message ? err.message : String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Menghapus satu transaksi berdasarkan ID.
 * @param {string} id ID transaksi
 */
function deleteTransactionById(id) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheets = getOrCreateSheets_();
    const data = sheets.txSheet.getDataRange().getValues();

    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]) === String(id)) {
        sheets.txSheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, error: 'Transaksi tidak ditemukan.' };
  } catch (err) {
    return { success: false, error: err && err.message ? err.message : String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Menyimpan perubahan pengaturan (Target Dana Darurat & Jatah Harian).
 * @param {Object} newSettings Objek pengaturan
 */
function saveSettings(newSettings) {
  const lock = LockService.getScriptLock();
  try {
    if (!newSettings || typeof newSettings !== 'object') {
      return { success: false, error: 'Data pengaturan tidak valid.' };
    }
    lock.waitLock(10000);
    const sheets = getOrCreateSheets_();
    const keys = [
      'emergencyTargetMode',
      'emergencyManualTarget',
      'dailyBudgetMode',
      'paydayDate',
      'dailyManualBudget',
      'themeMode',
      'themePreset',
      'bgOverlay',
      'bgBlur',
      'cardOpacity',
      'autoRandomBg',
      'uiTheme',
      'uiCardStyle',
      'uiAccent',
      'uiRadius',
      'uiDensity'
    ];

    const rows = keys.map(function (k) {
      return [k, String(newSettings[k] !== undefined ? newSettings[k] : '')];
    });

    // Bersihkan isi lama selain header, lalu tulis ulang
    const lastRow = sheets.settingsSheet.getLastRow();
    if (lastRow > 1) {
      sheets.settingsSheet.getRange(2, 1, lastRow - 1, 2).clearContent();
    }
    sheets.settingsSheet.getRange(2, 1, rows.length, 2).setValues(rows);

    return { success: true };
  } catch (err) {
    return { success: false, error: err && err.message ? err.message : String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Menghapus seluruh baris transaksi (mempertahankan header).
 */
function resetAllData() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheets = getOrCreateSheets_();
    const lastRow = sheets.txSheet.getLastRow();
    if (lastRow > 1) {
      sheets.txSheet.deleteRows(2, lastRow - 1);
    }
    return { success: true };
  } catch (err) {
    return { success: false, error: err && err.message ? err.message : String(err) };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}