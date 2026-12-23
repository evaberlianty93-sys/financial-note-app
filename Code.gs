/**
 * ============================================================================
 * FINANCIAL NOTE - Code.gs
 * Entry point Web App, HTML include helper, bootstrap konfigurasi UI,
 * dan wrapper pembayaran (termasuk Edit & Hapus).
 * ============================================================================
 */

function doGet() {
  const iconUrl = 'https://raw.githubusercontent.com/evaberlianty93-sys/financial-note-assets/c74dcb1840e8022bc6fc54f694b4700397e683c4/fn-icon.png';
  const template = HtmlService.createTemplateFromFile('Index');
  template.appName = APP_CONFIG.APP_NAME;
  template.appVersion = APP_CONFIG.APP_VERSION;

  return template
    .evaluate()
    .setTitle(APP_CONFIG.APP_NAME)
    .setFaviconUrl(iconUrl)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover');
}

/**
 * Helper untuk menyertakan file HTML terpisah (Styles.html, Scripts.html, Components.html).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Mengambil konfigurasi awal dan status database untuk kebutuhan frontend.
 */
function getBootstrapConfig() {
  try {
    const ss = getSpreadsheet_();
    const sheetsReady = Object.keys(SHEET_NAMES).every(function (key) {
      return !!ss.getSheetByName(SHEET_NAMES[key]);
    });

    return buildResponse_(true, {
      appName: APP_CONFIG.APP_NAME,
      version: APP_CONFIG.APP_VERSION,
      timezone: APP_CONFIG.TIMEZONE,
      currency: APP_CONFIG.CURRENCY,
      enums: ENUMS,
      sheetsReady: sheetsReady,
      todayIndo: formatDateIndo_(new Date())
    }, 'Konfigurasi aplikasi berhasil dimuat.');
  } catch (err) {
    return buildResponse_(false, null, err.message);
  }
}

/**
 * Mengambil informasi kesehatan database & daftar sheet.
 */
function getSystemStatus() {
  try {
    const ss = getSpreadsheet_();
    const sheetsInfo = Object.keys(SHEET_NAMES).map(function (key) {
      const name = SHEET_NAMES[key];
      const sheet = ss.getSheetByName(name);
      return {
        sheet: name,
        exists: !!sheet,
        rows: sheet ? Math.max(sheet.getLastRow() - 1, 0) : 0,
        columns: sheet ? sheet.getLastColumn() : 0
      };
    });
    return buildResponse_(true, {
      appName: APP_CONFIG.APP_NAME,
      version: APP_CONFIG.APP_VERSION,
      timezone: APP_CONFIG.TIMEZONE,
      currency: APP_CONFIG.CURRENCY,
      sheets: sheetsInfo
    }, 'Status sistem berhasil dimuat.');
  } catch (err) {
    return buildResponse_(false, null, err.message);
  }
}

/**
 * Memperbarui transaksi pembayaran (Hutang / Piutang) dan menyinkronkan ulang alokasi/saldo.
 */
function updatePayment(payload) {
  try {
    if (!payload || !payload.payment_id) {
      return buildResponse_(false, null, 'ID pembayaran tidak ditemukan.');
    }
    if (typeof updatePayment_ === 'function') {
      return updatePayment_(payload);
    }
    if (typeof PaymentService !== 'undefined' && typeof PaymentService.updatePayment === 'function') {
      return PaymentService.updatePayment(payload);
    }
    return buildResponse_(false, null, 'Fungsi backend updatePayment_ belum tersedia.');
  } catch (err) {
    return buildResponse_(false, null, err.message);
  }
}

/**
 * Menghapus transaksi pembayaran dan mengembalikan sisa kewajiban/piutang.
 */
function deletePayment(paymentId) {
  try {
    if (!paymentId) {
      return buildResponse_(false, null, 'ID pembayaran wajib diisi.');
    }
    if (typeof deletePayment_ === 'function') {
      return deletePayment_(paymentId);
    }
    if (typeof PaymentService !== 'undefined' && typeof PaymentService.deletePayment === 'function') {
      return PaymentService.deletePayment(paymentId);
    }
    return buildResponse_(false, null, 'Fungsi backend deletePayment_ belum tersedia.');
  } catch (err) {
    return buildResponse_(false, null, err.message);
  }
}

/**
 * Fungsi pengujian Fase 1 (tetap disimpan untuk pengecekan database).
 */
function testPhase1() {
  const initResult = initializeDatabase();
  Logger.log('=== HASIL INITIALIZE DATABASE ===');
  Logger.log(JSON.stringify(initResult, null, 2));

  const statusResult = getSystemStatus();
  Logger.log('=== STATUS SISTEM ===');
  Logger.log(JSON.stringify(statusResult, null, 2));
}
