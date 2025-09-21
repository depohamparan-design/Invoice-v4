// --- KONSTANTA SPESIFIK UNTUK BUKU TABUNGAN ---
const BUKUTABUNGAN_SHEET_NAME = 'Buku_Tabungan';
const KATEGORI_BUKUTABUNGAN_SHEET_NAME = 'Kategori_PotonganUM';

// =================================================================
// --- FUNGSI UTAMA YANG DIPANGGIL DARI CLIENT (FRONTEND) ---
// =================================================================

/**
 * Mengambil data awal untuk halaman Buku Tabungan.
 * @param {object} dateRange - Objek berisi startDate dan endDate.
 * @returns {object} Objek berisi transaksi, ringkasan, kategori, dan izin.
 */
function bt_getBukuTabunganInitialData(dateRange) {
  const effectiveDateRange = dateRange || {};

  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) throw new Error("Sesi tidak valid. Silakan login ulang.");

    // Cache pendek berdasarkan rentang tanggal + cachebuster
    const _cache = CacheService.getScriptCache();
    const _cb = _cache.get('bukutabungan_cb') || 'cb0';
    const _startKey = String(effectiveDateRange.startDate || '').replace(/[^0-9]/g, '');
    const _endKey = String(effectiveDateRange.endDate || '').replace(/[^0-9]/g, '');
    const _key = `bukutabungan_init_${_startKey}_${_endKey}_${_cb}`;
    const _cached = _cache.get(_key);
    if (_cached) {
      try { return JSON.parse(_cached); } catch (e) {}
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUTABUNGAN_SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${BUKUTABUNGAN_SHEET_NAME}" tidak ditemukan.`);

    if (sheet.getLastRow() === 0) {
      const headers = ["Row_ID", "Tanggal", "Jenis_Transaksi", "Kategori", "Deskripsi", "Jumlah_Unit", "Harga_Per_Unit", "Debit", "Kredit", "Saldo", "Catatan_Tambahan", "Foto_Nota_URL", "Dibuat_Oleh", "Terakhir_Diubah_Oleh", "Timestamp"];
      sheet.appendRow(headers);
    }

    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
      return {
        transactions: [],
        summary: { totalPemasukan: 0, totalPengeluaran: 0, sisaSaldo: 0 },
        categories: bt_getBukuTabunganCategories(ss),
        permissions: bt_getPermissionsForCurrentUser('bukutabungan')
      };
    }

    const data = dataRange.getValues();
    const headers = data.shift();

    const parseDate = (dateStr) => {
      if (!dateStr || typeof dateStr !== 'string') return null;
      const parts = dateStr.split(/[\/-]/);
      return parts.length === 3 ? new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0])) : null;
    };

    const startDate = effectiveDateRange.startDate ? parseDate(effectiveDateRange.startDate) : null;
    const endDate = effectiveDateRange.endDate ? parseDate(effectiveDateRange.endDate) : null;
    if (endDate) endDate.setHours(23, 59, 59, 999);

    const allTransactions = data.map(row => bt_mapRowToTransaction(row, headers));

    const transactions = allTransactions.filter(tx => {
      if (!startDate || !endDate) return true;
      const txDate = bt_parseDateFromString(tx.tanggal);
      return txDate ? txDate >= startDate && txDate <= endDate : false;
    });

    const summary = bt_calculateSummary(transactions);

    const result = {
      transactions: transactions,
      summary: summary,
      categories: bt_getBukuTabunganCategories(ss),
      permissions: bt_getPermissionsForCurrentUser('bukutabungan')
    };
    try { _cache.put(_key, JSON.stringify(result), 300); } catch (e) {}
    return result;

  } catch (e) {
    Logger.log(`Error in bt_getBukuTabunganInitialData: ${e.stack}`);
    throw new Error(`Gagal mengambil data: ${e.message}`);
  }
}

/**
 * Menambahkan transaksi baru dan mengembalikan data yang baru dibuat untuk update UI instan.
 * @param {object} txData - Data transaksi dari frontend.
 * @returns {object} Objek status keberhasilan dan data transaksi baru.
 */
function bt_addNewBukuTabunganTransaction(txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukutabungan_create')) throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUTABUNGAN_SHEET_NAME);

    let notaUrl = '';
    if (txData.fileInfo) notaUrl = uploadFileToDrive(txData.fileInfo, txData);

    const newRowId = `BT-${new Date().getTime()}`;
    const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
    const newRowData = [
      newRowId, new Date(txData.tanggal), txData.jenis, txData.kategori, txData.deskripsi,
      txData.jumlahUnit, txData.hargaPerUnit,
      txData.jenis === 'Pemasukan' ? totalAmount : 0,
      txData.jenis === 'Pengeluaran' ? totalAmount : 0,
      0, txData.catatan || '', notaUrl, session.fullName, session.fullName, new Date()
    ];

    sheet.appendRow(newRowData);
    bt_sortAndRecalculateSheet(sheet); // Proses ini tetap berjalan di background
    SpreadsheetApp.flush();

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const newTransactionObject = bt_mapRowToTransaction(newRowData, headers);
    
    const lastRow = sheet.getLastRow();
    if (lastRow > 2) {
      const prevSaldo = sheet.getRange(lastRow - 1, headers.indexOf('Saldo') + 1).getValue();
      newTransactionObject.saldo = prevSaldo + newTransactionObject.debit - newTransactionObject.kredit;
    } else {
      newTransactionObject.saldo = newTransactionObject.debit - newTransactionObject.kredit;
    }

    try { CacheService.getScriptCache().put('bukutabungan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil ditambahkan.", newTransaction: newTransactionObject };
  } catch (e) {
    Logger.log(`Error in bt_addNewBukuTabunganTransaction: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi: ${e.message}`);
  }
}

/**
 * Memperbarui transaksi dan mengembalikan data yang telah diperbarui.
 * @param {object} txData - Data transaksi dari frontend.
 * @returns {object} Objek status keberhasilan dan data transaksi yang diperbarui.
 */
function bt_updateBukuTabunganTransaction(txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukutabungan_edit')) throw new Error("Anda tidak memiliki izin untuk mengubah transaksi.");

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUTABUNGAN_SHEET_NAME);
    const { rowIndex, headers } = bt_findRowById(txData.id, sheet);

    let notaUrl = txData.nota_url_existing || '';
    if (txData.fileInfo) notaUrl = uploadFileToDrive(txData.fileInfo, txData);

    const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);

    const updatedRowValues = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
    updatedRowValues[headers.indexOf('Tanggal')] = new Date(txData.tanggal);
    updatedRowValues[headers.indexOf('Jenis_Transaksi')] = txData.jenis;
    updatedRowValues[headers.indexOf('Kategori')] = txData.kategori;
    updatedRowValues[headers.indexOf('Deskripsi')] = txData.deskripsi;
    updatedRowValues[headers.indexOf('Jumlah_Unit')] = txData.jumlahUnit;
    updatedRowValues[headers.indexOf('Harga_Per_Unit')] = txData.hargaPerUnit;
    updatedRowValues[headers.indexOf('Debit')] = txData.jenis === 'Pemasukan' ? totalAmount : 0;
    updatedRowValues[headers.indexOf('Kredit')] = txData.jenis === 'Pengeluaran' ? totalAmount : 0;
    updatedRowValues[headers.indexOf('Catatan_Tambahan')] = txData.catatan || '';
    updatedRowValues[headers.indexOf('Foto_Nota_URL')] = notaUrl;
    updatedRowValues[headers.indexOf('Terakhir_Diubah_Oleh')] = session.fullName;
    updatedRowValues[headers.indexOf('Timestamp')] = new Date();

    sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRowValues]);

    bt_sortAndRecalculateSheet(sheet); // Tetap jalankan di background

    const updatedTransactionObject = bt_mapRowToTransaction(updatedRowValues, headers);

    try { CacheService.getScriptCache().put('bukutabungan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil diperbarui.", updatedTransaction: updatedTransactionObject };
  } catch (e) {
    Logger.log(`Error in bt_updateBukuTabunganTransaction: ${e.stack}`);
    throw new Error(`Gagal memperbarui transaksi: ${e.message}`);
  }
}

/**
 * Menghapus baris transaksi dan mengembalikan ID yang dihapus.
 * @param {string} id - Row_ID dari transaksi yang akan dihapus.
 * @returns {object} Objek status keberhasilan dan ID yang dihapus.
 */
function bt_deleteBukuTabunganTransaction(id) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukutabungan_delete')) throw new Error("Anda tidak memiliki izin untuk menghapus transaksi.");

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUTABUNGAN_SHEET_NAME);
    const { rowIndex } = bt_findRowById(id, sheet);

    sheet.deleteRow(rowIndex);

    if (sheet.getLastRow() > 1) {
      bt_sortAndRecalculateSheet(sheet);
    }

    try { CacheService.getScriptCache().put('bukutabungan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil dihapus.", deletedId: id };
  } catch (e) {
    Logger.log(`Error in bt_deleteBukuTabunganTransaction: ${e.stack}`);
    throw new Error(`Gagal menghapus transaksi: ${e.message}`);
  }
}

/**
 * Menambahkan transaksi secara massal.
 * @param {Array} transactions - Array berisi objek transaksi.
 * @returns {object} Objek status keberhasilan.
 */
function bt_addBulkBukuTabunganTransactions(transactions) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukutabungan_create')) throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  if (!transactions || !Array.isArray(transactions) || transactions.length === 0) throw new Error("Tidak ada data transaksi untuk ditambahkan.");

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUTABUNGAN_SHEET_NAME);

    const rowsToAppend = [];
    const timestamp = new Date();

    transactions.forEach((tx, index) => {
      const totalAmount = parseFloat(tx.jumlahUnit) * parseFloat(tx.hargaPerUnit);
      rowsToAppend.push([
        `BT-${timestamp.getTime()}-${index}`, new Date(tx.tanggal), tx.jenis, tx.kategori,
        tx.deskripsi, tx.jumlahUnit, tx.hargaPerUnit,
        tx.jenis === 'Pemasukan' ? totalAmount : 0,
        tx.jenis === 'Pengeluaran' ? totalAmount : 0,
        0, '', '', session.fullName, session.fullName, timestamp
      ]);
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
    }

    bt_sortAndRecalculateSheet(sheet);

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('bukutabungan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: `${rowsToAppend.length} transaksi berhasil ditambahkan.` };
  } catch (e) {
    Logger.log(`Error in bt_addBulkBukuTabunganTransactions: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi massal: ${e.message}`);
  }
}


// --- FUNGSI HELPER ---

/**
 * Mengambil daftar kategori dari sheet Kategori_PotonganUM.
 */
function bt_getBukuTabunganCategories(ss) {
  const sheet = ss.getSheetByName(KATEGORI_BUKUTABUNGAN_SHEET_NAME);
  if (!sheet) return { pemasukan: [], pengeluaran: [] };

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { pemasukan: [], pengeluaran: [] };

  const headers = data.shift();
  const pemasukanIndex = headers.indexOf('Jenis_Pemasukan');
  const pengeluaranIndex = headers.indexOf('Jenis_Pengeluaran');

  const categories = { pemasukan: [], pengeluaran: [] };

  data.forEach(row => {
    if (pemasukanIndex !== -1 && row[pemasukanIndex]) categories.pemasukan.push(row[pemasukanIndex]);
    if (pengeluaranIndex !== -1 && row[pengeluaranIndex]) categories.pengeluaran.push(row[pengeluaranIndex]);
  });
  return categories;
}

/**
 * Mencari baris berdasarkan ID unik di kolom pertama.
 */
function bt_findRowById(id, sheet) {
  const idColumnValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
  const rowIndexInArray = idColumnValues.findIndex(rowId => rowId == id);
  if (rowIndexInArray === -1) throw new Error(`Transaksi dengan ID "${id}" tidak ditemukan.`);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return { rowIndex: rowIndexInArray + 2, headers: headers };
}

/**
 * Mengurutkan data berdasarkan tanggal dan menghitung ulang semua saldo.
 */
function bt_sortAndRecalculateSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const dataRange = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  dataRange.sort({ column: 2, ascending: true });
  SpreadsheetApp.flush();
  bt_recalculateBalancesFrom(2, sheet);
}

/**
 * Menghitung ulang saldo dari baris awal yang ditentukan.
 */
function bt_recalculateBalancesFrom(startRow, sheet) {
  const lastRow = sheet.getLastRow();
  if (startRow > lastRow) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const saldoIndex = headers.indexOf('Saldo');
  const debitIndex = headers.indexOf('Debit');
  const kreditIndex = headers.indexOf('Kredit');

  if (saldoIndex === -1 || debitIndex === -1 || kreditIndex === -1) return;

  let previousBalance = (startRow > 2) ? Number(sheet.getRange(startRow - 1, saldoIndex + 1).getValue()) || 0 : 0;
  const rangeToUpdate = sheet.getRange(startRow, 1, lastRow - startRow + 1, sheet.getLastColumn());
  const values = rangeToUpdate.getValues();

  values.forEach(row => {
    const debit = Number(row[debitIndex]) || 0;
    const kredit = Number(row[kreditIndex]) || 0;
    const currentBalance = previousBalance + debit - kredit;
    row[saldoIndex] = currentBalance;
    previousBalance = currentBalance;
  });

  rangeToUpdate.setValues(values);
  SpreadsheetApp.flush();
}

/**
 * Mendapatkan izin CRUD untuk pengguna saat ini pada modul tertentu.
 */
function bt_getPermissionsForCurrentUser(moduleName) {
  const session = getActiveUserSession();
  return {
    canCreate: isAuthorized(session.role, `${moduleName}_create`),
    canEdit: isAuthorized(session.role, `${moduleName}_edit`),
    canDelete: isAuthorized(session.role, `${moduleName}_delete`)
  };
}

// --- FUNGSI HELPER TAMBAHAN ---

function bt_formatDate(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function bt_parseDateFromString(dateString) {
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split(/[\/-]/);
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return null;
}

function bt_mapRowToTransaction(row, headers) {
  const tx = {};
  headers.forEach((header, i) => {
    if (header && typeof header === 'string') {
      let key = header.replace(/ /g, '_').toLowerCase();
      let value = row[i];
      if (value instanceof Date) {
        tx[key] = bt_formatDate(value);
      } else {
        tx[key] = value;
      }
    }
  });
  return tx;
}

function bt_calculateSummary(transactions) {
  const totalPemasukan = transactions.reduce((acc, tx) => acc + (Number(tx.debit) || 0), 0);
  const totalPengeluaran = transactions.reduce((acc, tx) => acc + (Number(tx.kredit) || 0), 0);
  const sisaSaldo = totalPemasukan - totalPengeluaran;
  return { totalPemasukan, totalPengeluaran, sisaSaldo };
}
