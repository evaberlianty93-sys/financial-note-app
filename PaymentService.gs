/**
 * ============================================================================
 * FINANCIAL NOTE - Payments.gs
 * Backend pembayaran: getAllPayments, getPaymentFormOptions,
 * recordDebtPayment, recordReceivablePayment, updatePayment_, deletePayment_,
 * serta sinkronisasi saldo DEBTS, DEBT_SCHEDULES, ALLOCATIONS & RECEIVABLES.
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

function fnPayGetScheduleSheet_(ss) {
  const candidates = [
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBT_SCHEDULES,
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.SCHEDULES,
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.INSTALLMENTS,
    'DEBT_SCHEDULES',
    'SCHEDULES',
    'INSTALLMENTS',
    'Jadwal_Hutang',
    'JADWAL_CICILAN'
  ].filter(Boolean);
  return fnPayGetSheetByCandidates_(ss, candidates);
}

function fnPayGetSheetByCandidates_(ss, candidates) {
  const list = (candidates || []).filter(Boolean);
  for (let i = 0; i < list.length; i++) {
    const sh = ss.getSheetByName(list[i]);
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

function getAllPayments(filterType) {
  try {
    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const allocSh = fnPayGetAllocationSheet_(ss);
    const debtSh = fnPayGetSheetByCandidates_(ss, [
      typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS,
      'DEBTS', 'Debts', 'Hutang', 'HUTANG'
    ]);
    const rcvSh = fnPayGetSheetByCandidates_(ss, [
      typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES,
      'RECEIVABLES', 'Receivables', 'Piutang', 'PIUTANG'
    ]);

    const debtMap = {};
    if (debtSh && debtSh.getLastRow() > 1) {
      const rows = debtSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['debt_id', 'id_hutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_utang', 'nama_hutang', 'nama']);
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

function getPaymentFormOptions() {
  try {
    const ss = getSpreadsheet_();
    const debtSh = fnPayGetSheetByCandidates_(ss, [
      typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS,
      'DEBTS', 'Debts', 'Hutang', 'HUTANG'
    ]);
    const rcvSh = fnPayGetSheetByCandidates_(ss, [
      typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES,
      'RECEIVABLES', 'Receivables', 'Piutang', 'PIUTANG'
    ]);

    const debts = [];
    if (debtSh && debtSh.getLastRow() > 1) {
      const rows = debtSh.getDataRange().getValues();
      const h = rows[0];
      const idIdx = fnPayFindCol_(h, ['debt_id', 'id_hutang', 'id']);
      const nameIdx = fnPayFindCol_(h, ['nama_utang', 'nama_hutang', 'nama']);
      const remIdx = fnPayFindCol_(h, ['sisa_kewajiban', 'sisa_hutang', 'sisa']);
      const totalIdx = fnPayFindCol_(h, ['total_kewajiban', 'total']);
      const paidIdx = fnPayFindCol_(h, ['total_dibayar', 'dibayar']);
      const instIdx = fnPayFindCol_(h, ['nominal_cicilan', 'cicilan']);

      for (let i = 1; i < rows.length; i++) {
        const id = idIdx !== -1 ? String(rows[i][idIdx] || '').trim() : '';
        if (!id) continue;

        let sisa = remIdx !== -1 ? (Number(rows[i][remIdx]) || 0) : 0;
        if (sisa <= 0 && totalIdx !== -1) {
          const total = Number(rows[i][totalIdx]) || 0;
          const paid = paidIdx !== -1 ? (Number(rows[i][paidIdx]) || 0) : 0;
          sisa = Math.max(0, total - paid);
        }

        if (sisa > 0) {
          debts.push({
            debt_id: id,
            nama_utang: nameIdx !== -1 ? String(rows[i][nameIdx] || id) : id,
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
      const remIdx = fnPayFindCol_(h, ['sisa_piutang', 'sisa']);
      const totalIdx = fnPayFindCol_(h, ['nominal_piutang', 'total']);
      const paidIdx = fnPayFindCol_(h, ['total_diterima', 'diterima']);

      for (let i = 1; i < rows.length; i++) {
        const id = idIdx !== -1 ? String(rows[i][idIdx] || '').trim() : '';
        if (!id) continue;

        let sisa = remIdx !== -1 ? (Number(rows[i][remIdx]) || 0) : 0;
        if (sisa <= 0 && totalIdx !== -1) {
          const total = Number(rows[i][totalIdx]) || 0;
          const paid = paidIdx !== -1 ? (Number(rows[i][paidIdx]) || 0) : 0;
          sisa = Math.max(0, total - paid);
        }

        if (sisa > 0) {
          receivables.push({
            receivable_id: id,
            nama_piutang: nameIdx !== -1 ? String(rows[i][nameIdx] || id) : id,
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

function recordDebtPayment(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload || !payload.debt_id) {
      return buildResponse_(false, null, 'ID hutang wajib dipilih.');
    }
    const nominal = Number(payload.nominal) || 0;
    if (nominal <= 0) {
      return buildResponse_(false, null, 'Nominal pembayaran harus lebih dari 0.');
    }

    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const data = sh.getDataRange().getValues();
    const headers = data[0] || [];

    const idCol = fnPayFindCol_(headers, ['payment_id', 'id_pembayaran', 'id']);
    const dateCol = fnPayFindCol_(headers, ['tanggal_transaksi', 'tanggal', 'tgl']);
    const typeCol = fnPayFindCol_(headers, ['jenis_transaksi', 'jenis']);
    const debtCol = fnPayFindCol_(headers, ['debt_id', 'id_hutang', 'target_id']);
    const nomCol = fnPayFindCol_(headers, ['nominal', 'jumlah', 'amount']);
    const methodCol = fnPayFindCol_(headers, ['metode', 'metode_pembayaran']);
    const noteCol = fnPayFindCol_(headers, ['keterangan', 'catatan', 'note']);
    const createdCol = fnPayFindCol_(headers, ['created_at', 'dibuat_pada']);
    const updatedCol = fnPayFindCol_(headers, ['updated_at', 'diperbarui_pada']);

    const now = new Date();
    const nowMs = now.getTime();
    const targetDebtId = String(payload.debt_id).trim();
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const targetDateStr = Utilities.formatDate(fnPayParseDate_(payload.tanggal_transaksi), tz, 'yyyy-MM-dd');

    // Guard anti-double (request_key atau duplikat < 15 detik)
    if (debtCol !== -1 && nomCol !== -1) {
      for (let r = data.length - 1; r >= 1; r--) {
        if (String(data[r][debtCol] || '').trim() !== targetDebtId) continue;
        if ((Number(data[r][nomCol]) || 0) !== nominal) continue;

        const rowDateRaw = dateCol !== -1 ? data[r][dateCol] : '';
        const rowDateStr = rowDateRaw instanceof Date
          ? Utilities.formatDate(rowDateRaw, tz, 'yyyy-MM-dd')
          : String(rowDateRaw || '').slice(0, 10);

        const createdRaw = createdCol !== -1 ? data[r][createdCol] : '';
        const createdMs = createdRaw instanceof Date ? createdRaw.getTime() : 0;
        const matchKey = payload.request_key && noteCol !== -1 &&
          String(data[r][noteCol] || '').indexOf(String(payload.request_key)) !== -1;

        if (matchKey || (rowDateStr === targetDateStr && createdMs && (nowMs - createdMs) < 15000)) {
          const existingId = idCol !== -1 ? String(data[r][idCol] || '').trim() : '';
          recalculateDebtBalance_(ss, targetDebtId);
          SpreadsheetApp.flush();
          return buildResponse_(true, { payment_id: existingId, deduplicated: true }, 'Pembayaran sudah tercatat (anti-double).');
        }
      }
    }

    const newId = 'PAY-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const newRow = new Array(headers.length).fill('');
    const noteText = payload.request_key
      ? (String(payload.keterangan || '').trim() + (payload.keterangan ? ' | ' : '') + '[' + payload.request_key + ']')
      : String(payload.keterangan || '').trim();

    if (idCol !== -1) newRow[idCol] = newId;
    if (dateCol !== -1) newRow[dateCol] = fnPayParseDate_(payload.tanggal_transaksi);
    if (typeCol !== -1) newRow[typeCol] = 'Bayar Hutang';
    if (debtCol !== -1) newRow[debtCol] = targetDebtId;
    if (nomCol !== -1) newRow[nomCol] = nominal;
    if (methodCol !== -1) newRow[methodCol] = String(payload.metode || 'Transfer').trim();
    if (noteCol !== -1) newRow[noteCol] = noteText;
    if (createdCol !== -1) newRow[createdCol] = now;
    if (updatedCol !== -1) newRow[updatedCol] = now;

    sh.appendRow(newRow);
    recalculateDebtBalance_(ss, targetDebtId);
    SpreadsheetApp.flush();

    return buildResponse_(true, { payment_id: newId }, 'Pembayaran hutang berhasil dicatat.');
  } catch (err) {
    return buildResponse_(false, null, err && err.message ? err.message : 'Gagal mencatat pembayaran hutang.');
  } finally {
    fnPayReleaseLockSafe_(lock);
  }
}

function recordReceivablePayment(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload || !payload.receivable_id) {
      return buildResponse_(false, null, 'ID piutang wajib dipilih.');
    }
    const nominal = Number(payload.nominal) || 0;
    if (nominal <= 0) {
      return buildResponse_(false, null, 'Nominal pembayaran harus lebih dari 0.');
    }

    const ss = getSpreadsheet_();
    const sh = fnPayGetPaymentSheet_(ss);
    const data = sh.getDataRange().getValues();
    const headers = data[0] || [];

    const idCol = fnPayFindCol_(headers, ['payment_id', 'id_pembayaran', 'id']);
    const dateCol = fnPayFindCol_(headers, ['tanggal_transaksi', 'tanggal', 'tgl']);
    const typeCol = fnPayFindCol_(headers, ['jenis_transaksi', 'jenis']);
    const rcvCol = fnPayFindCol_(headers, ['receivable_id', 'id_piutang', 'target_id']);
    const nomCol = fnPayFindCol_(headers, ['nominal', 'jumlah', 'amount']);
    const methodCol = fnPayFindCol_(headers, ['metode', 'metode_pembayaran']);
    const noteCol = fnPayFindCol_(headers, ['keterangan', 'catatan', 'note']);
    const createdCol = fnPayFindCol_(headers, ['created_at', 'dibuat_pada']);
    const updatedCol = fnPayFindCol_(headers, ['updated_at', 'diperbarui_pada']);

    const now = new Date();
    const nowMs = now.getTime();
    const targetRcvId = String(payload.receivable_id).trim();
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const targetDateStr = Utilities.formatDate(fnPayParseDate_(payload.tanggal_transaksi), tz, 'yyyy-MM-dd');

    if (rcvCol !== -1 && nomCol !== -1) {
      for (let r = data.length - 1; r >= 1; r--) {
        if (String(data[r][rcvCol] || '').trim() !== targetRcvId) continue;
        if ((Number(data[r][nomCol]) || 0) !== nominal) continue;

        const rowDateRaw = dateCol !== -1 ? data[r][dateCol] : '';
        const rowDateStr = rowDateRaw instanceof Date
          ? Utilities.formatDate(rowDateRaw, tz, 'yyyy-MM-dd')
          : String(rowDateRaw || '').slice(0, 10);

        const createdRaw = createdCol !== -1 ? data[r][createdCol] : '';
        const createdMs = createdRaw instanceof Date ? createdRaw.getTime() : 0;
        const matchKey = payload.request_key && noteCol !== -1 &&
          String(data[r][noteCol] || '').indexOf(String(payload.request_key)) !== -1;

        if (matchKey || (rowDateStr === targetDateStr && createdMs && (nowMs - createdMs) < 15000)) {
          const existingId = idCol !== -1 ? String(data[r][idCol] || '').trim() : '';
          recalculateReceivableBalance_(ss, targetRcvId);
          SpreadsheetApp.flush();
          return buildResponse_(true, { payment_id: existingId, deduplicated: true }, 'Pembayaran sudah tercatat (anti-double).');
        }
      }
    }

    const newId = 'PAY-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const newRow = new Array(headers.length).fill('');
    const noteText = payload.request_key
      ? (String(payload.keterangan || '').trim() + (payload.keterangan ? ' | ' : '') + '[' + payload.request_key + ']')
      : String(payload.keterangan || '').trim();

    if (idCol !== -1) newRow[idCol] = newId;
    if (dateCol !== -1) newRow[dateCol] = fnPayParseDate_(payload.tanggal_transaksi);
    if (typeCol !== -1) newRow[typeCol] = 'Terima Piutang';
    if (rcvCol !== -1) newRow[rcvCol] = targetRcvId;
    if (nomCol !== -1) newRow[nomCol] = nominal;
    if (methodCol !== -1) newRow[methodCol] = String(payload.metode || 'Transfer').trim();
    if (noteCol !== -1) newRow[noteCol] = noteText;
    if (createdCol !== -1) newRow[createdCol] = now;
    if (updatedCol !== -1) newRow[updatedCol] = now;

    sh.appendRow(newRow);
    recalculateReceivableBalance_(ss, targetRcvId);
    SpreadsheetApp.flush();

    return buildResponse_(true, { payment_id: newId }, 'Pembayaran piutang berhasil dicatat.');
  } catch (err) {
    return buildResponse_(false, null, err && err.message ? err.message : 'Gagal mencatat pembayaran piutang.');
  } finally {
    fnPayReleaseLockSafe_(lock);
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
    SpreadsheetApp.flush();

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
    SpreadsheetApp.flush();

    return buildResponse_(true, { payment_id: targetId }, 'Pembayaran berhasil dihapus.');
  } catch (err) {
    return buildResponse_(false, null, err && err.message ? err.message : 'Gagal menghapus pembayaran.');
  } finally {
    fnPayReleaseLockSafe_(lock);
  }
}

function syncDebtSchedulesAndAllocations_(ss, debtId) {
  const targetDebtId = String(debtId || '').trim();
  if (!targetDebtId) return;

  const paySh = fnPayGetPaymentSheet_(ss);
  const payData = paySh.getDataRange().getValues();
  const pHeaders = payData[0] || [];
  const pIdCol = fnPayFindCol_(pHeaders, ['payment_id', 'id_pembayaran', 'id']);
  const pDebtCol = fnPayFindCol_(pHeaders, ['debt_id', 'id_hutang', 'target_id']);
  const pTypeCol = fnPayFindCol_(pHeaders, ['jenis_transaksi', 'jenis']);
  const pNomCol = fnPayFindCol_(pHeaders, ['nominal', 'jumlah']);

  const debtPayments = [];
  let totalDibayar = 0;

  if (pDebtCol !== -1 && pNomCol !== -1) {
    for (let r = 1; r < payData.length; r++) {
      const dId = String(payData[r][pDebtCol] || '').trim();
      const jenis = pTypeCol !== -1 ? String(payData[r][pTypeCol] || '') : 'Bayar Hutang';
      if (dId === targetDebtId && jenis.indexOf('Piutang') === -1) {
        const nom = Number(payData[r][pNomCol]) || 0;
        if (nom > 0) {
          debtPayments.push({
            payment_id: pIdCol !== -1 ? String(payData[r][pIdCol] || '').trim() : '',
            nominal: nom
          });
          totalDibayar += nom;
        }
      }
    }
  }

  // 1. Sinkronkan status jadwal cicilan jika sheet tersedia
  const schSh = fnPayGetScheduleSheet_(ss);
  const scheduleRows = [];
  if (schSh && schSh.getLastRow() > 1) {
    const sData = schSh.getDataRange().getValues();
    const sHeaders = sData[0];
    const sDebtCol = fnPayFindCol_(sHeaders, ['debt_id', 'id_hutang']);
    const sPeriodCol = fnPayFindCol_(sHeaders, ['periode_ke', 'periode']);
    const sTagCol = fnPayFindCol_(sHeaders, ['nominal_tagihan', 'tagihan']);
    const sBayarCol = fnPayFindCol_(sHeaders, ['nominal_dibayar', 'dibayar']);
    const sSisaCol = fnPayFindCol_(sHeaders, ['sisa_tagihan', 'sisa']);
    const sStatCol = fnPayFindCol_(sHeaders, ['status']);

    let remainingCredit = totalDibayar;

    for (let r = 1; r < sData.length; r++) {
      if (sDebtCol === -1 || String(sData[r][sDebtCol] || '').trim() !== targetDebtId) continue;
      const rowNum = r + 1;
      const tagihan = sTagCol !== -1 ? (Number(sData[r][sTagCol]) || 0) : 0;
      const dibayar = Math.min(tagihan, Math.max(0, remainingCredit));
      remainingCredit = Math.max(0, remainingCredit - dibayar);
      const sisa = Math.max(0, tagihan - dibayar);
      const status = sisa <= 0 && tagihan > 0 ? 'Lunas' : (dibayar > 0 ? 'Sebagian' : 'Belum Dibayar');

      if (sBayarCol !== -1) schSh.getRange(rowNum, sBayarCol + 1).setValue(dibayar);
      if (sSisaCol !== -1) schSh.getRange(rowNum, sSisaCol + 1).setValue(sisa);
      if (sStatCol !== -1) schSh.getRange(rowNum, sStatCol + 1).setValue(status);

      scheduleRows.push({
        periode_ke: sPeriodCol !== -1 ? sData[r][sPeriodCol] : r,
        rowNum: rowNum
      });
    }
  }

  // 2. Rebuild alokasi untuk debt_id ini agar tidak double
  const allocSh = fnPayGetAllocationSheet_(ss);
  if (allocSh) {
    const aData = allocSh.getDataRange().getValues();
    const aHeaders = aData[0] || [];
    const aDebtCol = fnPayFindCol_(aHeaders, ['debt_id', 'id_hutang']);
    const aPayCol = fnPayFindCol_(aHeaders, ['payment_id', 'id_pembayaran']);
    const aTypeCol = fnPayFindCol_(aHeaders, ['jenis_target', 'jenis']);
    const aPeriodeCol = fnPayFindCol_(aHeaders, ['periode_ke', 'periode']);
    const aNomCol = fnPayFindCol_(aHeaders, ['nominal_alokasi', 'nominal']);
    const aStatCol = fnPayFindCol_(aHeaders, ['status_cicilan', 'status']);
    const aIdCol = fnPayFindCol_(aHeaders, ['allocation_id', 'id_alokasi', 'id']);

    for (let r = aData.length - 1; r >= 1; r--) {
      const matchDebt = aDebtCol !== -1 && String(aData[r][aDebtCol] || '').trim() === targetDebtId;
      const matchPay = aPayCol !== -1 && debtPayments.some(function (p) {
        return p.payment_id && p.payment_id === String(aData[r][aPayCol] || '').trim();
      });
      if (matchDebt || matchPay) {
        allocSh.deleteRow(r + 1);
      }
    }

    debtPayments.forEach(function (p, idx) {
      const newRow = new Array(aHeaders.length).fill('');
      if (aIdCol !== -1) newRow[aIdCol] = 'ALC-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      if (aPayCol !== -1) newRow[aPayCol] = p.payment_id;
      if (aDebtCol !== -1) newRow[aDebtCol] = targetDebtId;
      if (aTypeCol !== -1) newRow[aTypeCol] = 'Hutang';
      if (aPeriodeCol !== -1) newRow[aPeriodeCol] = scheduleRows[idx] ? scheduleRows[idx].periode_ke : (idx + 1);
      if (aNomCol !== -1) newRow[aNomCol] = p.nominal;
      if (aStatCol !== -1) newRow[aStatCol] = 'Tercatat';
      allocSh.appendRow(newRow);
    });
  }
}

function recalculateDebtBalance_(ss, debtId) {
  const debtSh = fnPayGetSheetByCandidates_(ss, [
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.DEBTS,
    'DEBTS', 'Debts', 'Hutang', 'HUTANG'
  ]);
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

  syncDebtSchedulesAndAllocations_(ss, debtId);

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
  const rcvSh = fnPayGetSheetByCandidates_(ss, [
    typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RECEIVABLES,
    'RECEIVABLES', 'Receivables', 'Piutang', 'PIUTANG'
  ]);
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
