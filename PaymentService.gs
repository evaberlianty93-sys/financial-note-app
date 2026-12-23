/**
 * ============================================================================
 * FINANCIAL NOTE - Payments.gs
 * Implementasi backend updatePayment_ & deletePayment_ + sinkronisasi saldo.
 * ============================================================================
 */

function fnPayGetPaymentSheet_(ss) {
  const candidates = [
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.PAYMENTS,
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.PAYMENT_HISTORY,
    'PAYMENTS',
    'PAYMENT_HISTORY',
    'Pembayaran'
  ].filter(Boolean);

  for (let i = 0; i < candidates.length; i++) {
    const sh = ss.getSheetByName(candidates[i]);
    if (sh) return sh;
  }
  throw new Error('Sheet pembayaran (PAYMENTS / PAYMENT_HISTORY) tidak ditemukan.');
}

function fnPayGetAllocationSheet_(ss) {
  const candidates = [
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.PAYMENT_ALLOCATIONS,
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.ALLOCATIONS,
    'PAYMENT_ALLOCATIONS',
    'ALLOCATIONS'
  ].filter(Boolean);

  for (let i = 0; i < candidates.length; i++) {
    const sh = ss.getSheetByName(candidates[i]);
    if (sh) return sh;
  }
  return null;
}

function fnPayFindCol_(headers, names) {
  const normalized = headers.map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  for (let i = 0; i < names.length; i++) {
    const idx = normalized.indexOf(String(names[i]).toLowerCase());
    if (idx !== -1) return idx;
  }
  return -1;
}

function fnPayParseDate_(val) {
  if (!val) return new Date();
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  const s = String(val).trim();
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  const indo = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (indo) return new Date(Number(indo[3]), Number(indo[2]) - 1, Number(indo[1]));
  const d = new Date(s);
  return isNaN(d.getTime()) ? new Date() : d;
}

function fnPayReleaseLockSafe_(lock) {
  try {
    if (lock && typeof lock.hasLock === 'function' && lock.hasLock()) {
      lock.releaseLock();
    }
  } catch (e) {
    // Abaikan jika lock sudah dilepas
  }
}

function updatePayment_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload || !payload.payment_id) {
      return buildResponse_(false, null, 'ID pembayaran wajib diisi.');
    }

    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return buildResponse_(false, null, 'Data pembayaran kosong.');

    const headers = data[0];
    const idCol = fnPayFindCol_(headers, ['payment_id', 'id_pembayaran', 'id']);
    if (idCol === -1) return buildResponse_(false, null, 'Kolom payment_id tidak ditemukan.');

    const targetId = String(payload.payment_id).trim();
    let rowIndex = -1;
    for (let r = 1; r < data.length; r++) {
      if (String(data[r][idCol] || '').trim() === targetId) {
        rowIndex = r + 1;
        break;
      }
    }
    if (rowIndex === -1) return buildResponse_(false, null, 'Transaksi pembayaran tidak ditemukan.');

    const newNominal = Number(payload.nominal);
    if (!newNominal || newNominal <= 0) {
      return buildResponse_(false, null, 'Nominal pembayaran harus lebih dari 0.');
    }

    const dateCol = fnPayFindCol_(headers, ['tanggal_transaksi', 'tanggal', 'tgl']);
    const nominalCol = fnPayFindCol_(headers, ['nominal', 'jumlah', 'amount']);
    const methodCol = fnPayFindCol_(headers, ['metode', 'metode_pembayaran']);
    const noteCol = fnPayFindCol_(headers, ['keterangan', 'catatan', 'note']);
    const updatedCol = fnPayFindCol_(headers, ['updated_at', 'diperbarui_pada']);

    if (dateCol !== -1 && payload.tanggal_transaksi) {
      sh.getRange(rowIndex, dateCol + 1).setValue(fnPayParseDate_(payload.tanggal_transaksi));
    }
    if (nominalCol !== -1) sh.getRange(rowIndex, nominalCol + 1).setValue(newNominal);
    if (methodCol !== -1 && payload.metode) sh.getRange(rowIndex, methodCol + 1).setValue(String(payload.metode).trim());
    if (noteCol !== -1) sh.getRange(rowIndex, noteCol + 1).setValue(String(payload.keterangan || '').trim());
    if (updatedCol !== -1) sh.getRange(rowIndex, updatedCol + 1).setValue(new Date());

    const rowValues = sh.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
    const debtIdCol = fnPayFindCol_(headers, ['debt_id', 'id_hutang', 'target_id']);
    const rcvIdCol = fnPayFindCol_(headers, ['receivable_id', 'id_piutang']);
    const typeCol = fnPayFindCol_(headers, ['jenis_transaksi', 'jenis']);

    const jenis = typeCol !== -1 ? String(rowValues[typeCol] || '') : '';
    const debtId = debtIdCol !== -1 ? String(rowValues[debtIdCol] || '') : '';
    const rcvId = rcvIdCol !== -1 ? String(rowValues[rcvIdCol] || '') : '';

    if (jenis.indexOf('Hutang') !== -1 && debtId) {
      recalculateDebtBalance_(ss, debtId);
    } else if (jenis.indexOf('Piutang') !== -1 && rcvId) {
      recalculateReceivableBalance_(ss, rcvId);
    }

    return buildResponse_(true, { payment_id: targetId }, 'Pembayaran berhasil diperbarui.');
  } catch (err) {
    return buildResponse_(false, null, err && err.message ? err.message : 'Gagal memperbarui pembayaran.');
  } finally {
    fnPayReleaseLockSafe_(lock);
  }
}

function deletePayment_(paymentId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!paymentId) {
      return buildResponse_(false, null, 'ID pembayaran wajib diisi.');
    }

    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return buildResponse_(false, null, 'Data pembayaran kosong.');

    const headers = data[0];
    const idCol = fnPayFindCol_(headers, ['payment_id', 'id_pembayaran', 'id']);
    if (idCol === -1) return buildResponse_(false, null, 'Kolom payment_id tidak ditemukan.');

    const targetId = String(paymentId).trim();
    let rowIndex = -1;
    let rowValues = null;

    for (let r = 1; r < data.length; r++) {
      if (String(data[r][idCol] || '').trim() === targetId) {
        rowIndex = r + 1;
        rowValues = data[r];
        break;
      }
    }
    if (rowIndex === -1) return buildResponse_(false, null, 'Transaksi pembayaran tidak ditemukan.');

    const typeCol = fnPayFindCol_(headers, ['jenis_transaksi', 'jenis']);
    const debtIdCol = fnPayFindCol_(headers, ['debt_id', 'id_hutang', 'target_id']);
    const rcvIdCol = fnPayFindCol_(headers, ['receivable_id', 'id_piutang']);

    const jenis = typeCol !== -1 ? String(rowValues[typeCol] || '') : '';
    const debtId = debtIdCol !== -1 ? String(rowValues[debtIdCol] || '') : '';
    const rcvId = rcvIdCol !== -1 ? String(rowValues[rcvIdCol] || '') : '';

    const allocSh = fnPayGetAllocationSheet_(ss);
    if (allocSh) {
      const allocData = allocSh.getDataRange().getValues();
      if (allocData.length > 1) {
        const payRefCol = fnPayFindCol_(allocData[0], ['payment_id', 'id_pembayaran']);
        if (payRefCol !== -1) {
          for (let r = allocData.length - 1; r >= 1; r--) {
            if (String(allocData[r][payRefCol] || '').trim() === targetId) {
              allocSh.deleteRow(r + 1);
            }
          }
        }
      }
    }

    sh.deleteRow(rowIndex);

    if (jenis.indexOf('Hutang') !== -1 && debtId) {
      recalculateDebtBalance_(ss, debtId);
    } else if (jenis.indexOf('Piutang') !== -1 && rcvId) {
      recalculateReceivableBalance_(ss, rcvId);
    }

    return buildResponse_(true, { payment_id: targetId }, 'Pembayaran berhasil dihapus.');
  } catch (err) {
    return buildResponse_(false, null, err && err.message ? err.message : 'Gagal menghapus pembayaran.');
  } finally {
    fnPayReleaseLockSafe_(lock);
  }
}

function recalculateDebtBalance_(ss, debtId) {
  const debtShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS) || 'DEBTS';
  const debtSh = ss.getSheetByName(debtShName);
  if (!debtSh) return;

  const debtData = debtSh.getDataRange().getValues();
  if (debtData.length < 2) return;

  const dHeaders = debtData[0];
  const dIdCol = fnPayFindCol_(dHeaders, ['debt_id', 'id_hutang', 'id']);
  const totalCol = fnPayFindCol_(dHeaders, ['total_kewajiban']);
  const paidCol = fnPayFindCol_(dHeaders, ['total_dibayar']);
  const remCol = fnPayFindCol_(dHeaders, ['sisa_kewajiban']);
  const statusCol = fnPayFindCol_(dHeaders, ['status']);
  if (dIdCol === -1) return;

  let debtRow = -1;
  let totalKewajiban = 0;
  for (let r = 1; r < debtData.length; r++) {
    if (String(debtData[r][dIdCol] || '').trim() === String(debtId).trim()) {
      debtRow = r + 1;
      totalKewajiban = totalCol !== -1 ? (Number(debtData[r][totalCol]) || 0) : 0;
      break;
    }
  }
  if (debtRow === -1) return;

  const paySh = fnPayGetPaymentSheet_(ss);
  const payData = paySh.getDataRange().getValues();
  const pHeaders = payData[0] || [];
  const pDebtCol = fnPayFindCol_(pHeaders, ['debt_id', 'id_hutang', 'target_id']);
  const pTypeCol = fnPayFindCol_(pHeaders, ['jenis_transaksi', 'jenis']);
  const pNomCol = fnPayFindCol_(pHeaders, ['nominal', 'jumlah']);

  let totalDibayar = 0;
  if (pDebtCol !== -1 && pNomCol !== -1) {
    for (let r = 1; r < payData.length; r++) {
      const sameId = String(payData[r][pDebtCol] || '').trim() === String(debtId).trim();
      const isDebtPay = pTypeCol === -1 || String(payData[r][pTypeCol] || '').indexOf('Hutang') !== -1;
      if (sameId && isDebtPay) {
        totalDibayar += Number(payData[r][pNomCol]) || 0;
      }
    }
  }

  const sisa = Math.max(0, totalKewajiban - totalDibayar);
  if (paidCol !== -1) debtSh.getRange(debtRow, paidCol + 1).setValue(totalDibayar);
  if (remCol !== -1) debtSh.getRange(debtRow, remCol + 1).setValue(sisa);
  if (statusCol !== -1) {
    const status = sisa <= 0 ? 'Lunas' : (totalDibayar > 0 ? 'Sebagian' : 'Aktif');
    debtSh.getRange(debtRow, statusCol + 1).setValue(status);
  }
}

function recalculateReceivableBalance_(ss, receivableId) {
  const rcvShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES) || 'RECEIVABLES';
  const rcvSh = ss.getSheetByName(rcvShName);
  if (!rcvSh) return;

  const rcvData = rcvSh.getDataRange().getValues();
  if (rcvData.length < 2) return;

  const rHeaders = rcvData[0];
  const rIdCol = fnPayFindCol_(rHeaders, ['receivable_id', 'id_piutang', 'id']);
  const totalCol = fnPayFindCol_(rHeaders, ['nominal_piutang']);
  const paidCol = fnPayFindCol_(rHeaders, ['total_diterima']);
  const remCol = fnPayFindCol_(rHeaders, ['sisa_piutang']);
  const statusCol = fnPayFindCol_(rHeaders, ['status']);
  if (rIdCol === -1) return;

  let rcvRow = -1;
  let totalPiutang = 0;
  for (let r = 1; r < rcvData.length; r++) {
    if (String(rcvData[r][rIdCol] || '').trim() === String(receivableId).trim()) {
      rcvRow = r + 1;
      totalPiutang = totalCol !== -1 ? (Number(rcvData[r][totalCol]) || 0) : 0;
      break;
    }
  }
  if (rcvRow === -1) return;

  const paySh = fnPayGetPaymentSheet_(ss);
  const payData = paySh.getDataRange().getValues();
  const pHeaders = payData[0] || [];
  const pRcvCol = fnPayFindCol_(pHeaders, ['receivable_id', 'id_piutang', 'target_id']);
  const pTypeCol = fnPayFindCol_(pHeaders, ['jenis_transaksi', 'jenis']);
  const pNomCol = fnPayFindCol_(pHeaders, ['nominal', 'jumlah']);

  let totalDiterima = 0;
  if (pRcvCol !== -1 && pNomCol !== -1) {
    for (let r = 1; r < payData.length; r++) {
      const sameId = String(payData[r][pRcvCol] || '').trim() === String(receivableId).trim();
      const isRcvPay = pTypeCol === -1 || String(payData[r][pTypeCol] || '').indexOf('Piutang') !== -1;
      if (sameId && isRcvPay) {
        totalDiterima += Number(payData[r][pNomCol]) || 0;
      }
    }
  }

  const sisa = Math.max(0, totalPiutang - totalDiterima);
  if (paidCol !== -1) rcvSh.getRange(rcvRow, paidCol + 1).setValue(totalDiterima);
  if (remCol !== -1) rcvSh.getRange(rcvRow, remCol + 1).setValue(sisa);
  if (statusCol !== -1) {
    const status = sisa <= 0 ? 'Lunas' : (totalDiterima > 0 ? 'Sebagian' : 'Belum Dibayar');
    rcvSh.getRange(rcvRow, statusCol + 1).setValue(status);
  }
}
/**
 * Mengambil seluruh riwayat pembayaran untuk halaman Kalender & Bayar.
 */
function getAllPayments(filterType) {
  try {
    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const allocSh = fnPayGetAllocationSheet_(ss);
    const debtShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS) || 'DEBTS';
    const rcvShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES) || 'RECEIVABLES';
    const debtSh = ss.getSheetByName(debtShName);
    const rcvSh = ss.getSheetByName(rcvShName);

    const debtMap = {};
    if (debtSh && debtSh.getLastRow() > 1) {
      const rows = debtSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['debt_id', 'id_hutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_utang', 'nama']);
      for (let i = 1; i < rows.length; i++) {
        const id = idIdx !== -1 ? String(rows[i][idIdx] || '').trim() : '';
        if (id) debtMap[id] = nameIdx !== -1 ? String(rows[i][nameIdx] || id) : id;
      }
    }

    const rcvMap = {};
    if (rcvSh && rcvSh.getLastRow() > 1) {
      const rows = rcvSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['receivable_id', 'id_piutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_piutang', 'nama']);
      for (let i = 1; i < rows.length; i++) {
        const id = idIdx !== -1 ? String(rows[i][idIdx] || '').trim() : '';
        if (id) rcvMap[id] = nameIdx !== -1 ? String(rows[i][nameIdx] || id) : id;
      }
    }

    const allocCountMap = {};
    if (allocSh && allocSh.getLastRow() > 1) {
      const aRows = allocSh.getDataRange().getValues();
      const aPayIdx = fnPayFindCol_(aRows[0], ['payment_id', 'id_pembayaran']);
      if (aPayIdx !== -1) {
        for (let i = 1; i < aRows.length; i++) {
          const pid = String(aRows[i][aPayIdx] || '').trim();
          if (pid) allocCountMap[pid] = (allocCountMap[pid] || 0) + 1;
        }
      }
    }

    const items = [];
    let totalBayarHutang = 0;
    let totalTerimaPiutang = 0;

    if (sh && sh.getLastRow() > 1) {
      const data = sh.getDataRange().getValues();
      const headers = data[0];
      const idCol = fnPayFindCol_(headers, ['payment_id', 'id_pembayaran', 'id']);
      const dateCol = fnPayFindCol_(headers, ['tanggal_transaksi', 'tanggal', 'tgl']);
      const typeCol = fnPayFindCol_(headers, ['jenis_transaksi', 'jenis']);
      const debtCol = fnPayFindCol_(headers, ['debt_id', 'id_hutang', 'target_id']);
      const rcvCol = fnPayFindCol_(headers, ['receivable_id', 'id_piutang']);
      const nomCol = fnPayFindCol_(headers, ['nominal', 'jumlah', 'amount']);
      const methodCol = fnPayFindCol_(headers, ['metode', 'metode_pembayaran']);
      const noteCol = fnPayFindCol_(headers, ['keterangan', 'catatan', 'note']);

      const filter = String(filterType || 'ALL');

      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        const paymentId = idCol !== -1 ? String(row[idCol] || '').trim() : '';
        if (!paymentId) continue;

        const rawJenis = typeCol !== -1 ? String(row[typeCol] || '').trim() : '';
        const debtId = debtCol !== -1 ? String(row[debtCol] || '').trim() : '';
        const rcvId = rcvCol !== -1 ? String(row[rcvCol] || '').trim() : '';
        const nominal = nomCol !== -1 ? (Number(row[nomCol]) || 0) : 0;

        let jenis = rawJenis;
        if (!jenis) {
          jenis = rcvId && !debtId ? 'Terima Piutang' : 'Bayar Hutang';
        }

        if (jenis.indexOf('Piutang') !== -1) totalTerimaPiutang += nominal;
        else totalBayarHutang += nominal;

        if (filter !== 'ALL' && jenis !== filter) continue;

        const targetName = jenis.indexOf('Piutang') !== -1
          ? (rcvMap[rcvId] || rcvId || 'Piutang')
          : (debtMap[debtId] || debtId || 'Hutang');

        const rawDate = dateCol !== -1 ? row[dateCol] : '';
        const dateFormatted = rawDate instanceof Date
          ? formatDateIndo_(rawDate)
          : String(rawDate || '');

        items.push({
          payment_id: paymentId,
          tanggal_transaksi: dateFormatted,
          jenis_transaksi: jenis,
          debt_id: debtId,
          receivable_id: rcvId,
          nama_target: targetName,
          nominal: nominal,
          metode: methodCol !== -1 ? String(row[methodCol] || 'Transfer') : 'Transfer',
          keterangan: noteCol !== -1 ? String(row[noteCol] || '') : '',
          allocations_count: allocCountMap[paymentId] || 0
        });
      }
    }

    items.reverse();

    return buildResponse_(true, {
      summary: {
        totalTransaksi: items.length,
        totalBayarHutang: totalBayarHutang,
        totalTerimaPiutang: totalTerimaPiutang
      },
      items: items
    }, 'Riwayat pembayaran dimuat.');
  } catch (err) {
    return buildResponse_(false, {
      summary: { totalTransaksi: 0, totalBayarHutang: 0, totalTerimaPiutang: 0 },
      items: []
    }, err && err.message ? err.message : 'Gagal memuat riwayat pembayaran.');
  }
}

/**
 * Mengambil daftar hutang & piutang aktif untuk form Catat Pembayaran Terpusat.
 */
function getPaymentFormOptions() {
  try {
    const ss = getSpreadsheet_();
    const debtShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS) || 'DEBTS';
    const rcvShName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES) || 'RECEIVABLES';
    const debtSh = ss.getSheetByName(debtShName);
    const rcvSh = ss.getSheetByName(rcvShName);

    const debts = [];
    if (debtSh && debtSh.getLastRow() > 1) {
      const rows = debtSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['debt_id', 'id_hutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_utang', 'nama']);
      const remIdx = fnPayFindCol_(h, ['sisa_kewajiban']);
      const instIdx = fnPayFindCol_(h, ['nominal_cicilan']);
      for (let i = 1; i < rows.length; i++) {
        const sisa = remIdx !== -1 ? (Number(rows[i][remIdx]) || 0) : 0;
        if (sisa > 0) {
          debts.push({
            debt_id: idIdx !== -1 ? String(rows[i][idIdx] || '') : '',
            nama_utang: nameIdx !== -1 ? String(rows[i][nameIdx] || '') : '',
            sisa_kewajiban: sisa,
            nominal_cicilan: instIdx !== -1 ? (Number(rows[i][instIdx]) || sisa) : sisa
          });
        }
      }
    }

    const receivables = [];
    if (rcvSh && rcvSh.getLastRow() > 1) {
      const rows = rcvSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['receivable_id', 'id_piutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_piutang', 'nama']);
      const remIdx = fnPayFindCol_(h, ['sisa_piutang']);
      for (let i = 1; i < rows.length; i++) {
        const sisa = remIdx !== -1 ? (Number(rows[i][remIdx]) || 0) : 0;
        if (sisa > 0) {
          receivables.push({
            receivable_id: idIdx !== -1 ? String(rows[i][idIdx] || '') : '',
            nama_piutang: nameIdx !== -1 ? String(rows[i][nameIdx] || '') : '',
            sisa_piutang: sisa
          });
        }
      }
    }

    return buildResponse_(true, { debts: debts, receivables: receivables }, 'Opsi pembayaran dimuat.');
  } catch (err) {
    return buildResponse_(false, { debts: [], receivables: [] }, err && err.message ? err.message : 'Gagal memuat opsi pembayaran.');
  }
}
