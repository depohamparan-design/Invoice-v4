

/**
 * Mengambil data awal untuk halaman Jurnal Uang Muka, termasuk transaksi,
 * ringkasan, kategori, dan izin pengguna.
 * @param {object} dateRange Objek berisi startDate dan endDate untuk filter.
 * @returns {object} Objek berisi data untuk ditampilkan di frontend.
 */
function getJurnalUMInitialData(dateRange) {
  const effectiveDateRange = dateRange || {};

  try {
    const session = getActiveUserSession(); // Asumsi fungsi ini ada untuk manajemen sesi
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }
    // Cache pendek berdasarkan rentang tanggal + cachebuster
    const _cache = CacheService.getScriptCache();
    const _cb = _cache.get('jurnalum_cb') || 'cb0';
    const _startKey = String(effectiveDateRange.startDate || '').replace(/[^0-9]/g,'');
    const _endKey = String(effectiveDateRange.endDate || '').replace(/[^0-9]/g,'');
    const _key = `jurnalum_init_${_startKey}_${_endKey}_${_cb}`;
    const _cached = _cache.get(_key);
    if (_cached) {
      try { return JSON.parse(_cached); } catch (e) {}
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL); // Asumsi SPREADSHEET_JURNAL didefinisikan di file lain
    const sheet = ss.getSheetByName(BUKU_POTONGAN_UM_SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${BUKU_POTONGAN_UM_SHEET_NAME}" tidak ditemukan.`);
    
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
        return {
            transactions: [],
            summary: { totalPemasukan: 0, totalPengeluaran: 0, sisaSaldo: 0 },
            categories: getJurnalUMCategories(ss),
            permissions: { 
              canCreate: isAuthorized(session.role, 'jurnalum_create'), // Ganti izin jika perlu
              canEdit: isAuthorized(session.role, 'jurnalum_edit'),
              canDelete: isAuthorized(session.role, 'jurnalum_delete')
            }
        };
    }

    const data = dataRange.getValues();
    const headers = data.shift();

    const parseDate = (dateStr) => {
        if (!dateStr || typeof dateStr !== 'string') return null;
        const parts = dateStr.split(/[\/\-]/);
        if (parts.length === 3) {
            return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
        }
        return null;
    };

    const startDate = effectiveDateRange.startDate ? parseDate(effectiveDateRange.startDate) : null;
    const endDate = effectiveDateRange.endDate ? parseDate(effectiveDateRange.endDate) : null;
    if(endDate) endDate.setHours(23, 59, 59, 999);

    const allTransactions = data.map(row => mapRowToTransactionUM(row, headers));

    const transactions = allTransactions.filter(tx => {
      if (!startDate || !endDate) return true;
      const txDate = parseDateFromStringUM(tx.tanggal);
      if (!txDate) return false;
      return txDate >= startDate && txDate <= endDate;
    });

    const summary = calculateSummaryUM(transactions);

    const result = {
      transactions: transactions,
      summary: summary,
      categories: getJurnalUMCategories(ss),
      permissions: {
        canCreate: isAuthorized(session.role, 'jurnalum_create'), // Ganti izin jika perlu
        canEdit: isAuthorized(session.role, 'jurnalum_edit'),
        canDelete: isAuthorized(session.role, 'jurnalum_delete')
      }
    };
    try { _cache.put(_key, JSON.stringify(result), 300); } catch (e) {}
    return result;

  } catch (e) {
    Logger.log(`Error in getJurnalUMInitialData: ${e.stack}`);
    throw new Error(`Gagal mengambil data Jurnal UM: ${e.message}`);
  }
}

/**
 * Menambahkan transaksi baru ke sheet Buku_PotonganUM.
 * @param {object} txData Data transaksi dari frontend.
 * @returns {object} Objek status keberhasilan.
 */
function addNewJurnalUMTransaction(txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'jurnalum_create')) { // Ganti izin jika perlu
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKU_POTONGAN_UM_SHEET_NAME);

    let notaUrl = '';
    if (txData.fileInfo) {
      notaUrl = uploadFileToDriveUM(txData.fileInfo, txData);
    }

    const newRow = [
      txData.id || `UM-${new Date().getTime()}`,
      new Date(txData.tanggal), txData.jenis, txData.kategori, txData.deskripsi,
      txData.jumlahUnit, txData.hargaPerUnit, 
      txData.jenis === 'Pemasukan' ? (parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit)) : 0, 
      txData.jenis === 'Pengeluaran' ? (parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit)) : 0, 
      0, // Saldo diisi 0 sementara, akan dihitung ulang
      txData.catatan || '', notaUrl, session.fullName, session.fullName, new Date()
    ];
    
    sheet.appendRow(newRow);
    
    sortAndRecalculateSheetUM(sheet);

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('jurnalum_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil ditambahkan." };
  } catch (e) {
    Logger.log(`Error in addNewJurnalUMTransaction: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi: ${e.message}`);
  }
}

/**
 * Menambahkan beberapa transaksi sekaligus (bulk).
 * @param {Array<Object>} transactions - Array dari objek transaksi.
 * @returns {object} Objek status keberhasilan.
 */
function addBulkJurnalUMTransactions(transactions) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'jurnalum_create')) { // Ganti izin jika perlu
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }
  if (!transactions || !Array.isArray(transactions) || transactions.length === 0) {
    throw new Error("Tidak ada data transaksi untuk ditambahkan.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKU_POTONGAN_UM_SHEET_NAME);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    const rowsToAppend = [];
    const timestamp = new Date();

    transactions.forEach((tx, index) => {
      const totalAmount = parseFloat(tx.jumlahUnit) * parseFloat(tx.hargaPerUnit);
      const debit = tx.jenis === 'Pemasukan' ? totalAmount : 0;
      const kredit = tx.jenis === 'Pengeluaran' ? totalAmount : 0;
      
      const newRow = [
        `UM-${timestamp.getTime()}-${index}`, new Date(tx.tanggal), tx.jenis, tx.kategori,
        tx.deskripsi, tx.jumlahUnit, tx.hargaPerUnit, debit, kredit,
        0, // Saldo diisi 0 sementara
        '', '', session.fullName, session.fullName, timestamp
      ];
      rowsToAppend.push(newRow);
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }
    
    sortAndRecalculateSheetUM(sheet);

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('jurnalum_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: `${rowsToAppend.length} transaksi berhasil ditambahkan.` };
  } catch (e) {
    Logger.log(`Error in addBulkJurnalUMTransactions: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi massal: ${e.message}`);
  }
}


/**
 * Memperbarui transaksi yang ada di sheet.
 * @param {object} txData Data transaksi yang akan diperbarui.
 * @returns {object} Objek status keberhasilan.
 */
function updateJurnalUMTransaction(txData) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'jurnalum_edit')) { // Ganti izin jika perlu
        throw new Error("Anda tidak memiliki izin untuk mengubah transaksi.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKU_POTONGAN_UM_SHEET_NAME);
        const { rowIndex, headers } = findRowByIdUM(txData.id, sheet);

        let notaUrl = txData.nota_url_existing || '';
        if (txData.fileInfo) {
            notaUrl = uploadFileToDriveUM(txData.fileInfo, txData);
        }

        const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
        const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
        const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;

        const updatedRow = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
        
        updatedRow[headers.indexOf('Tanggal')] = new Date(txData.tanggal);
        updatedRow[headers.indexOf('Jenis_Transaksi')] = txData.jenis;
        updatedRow[headers.indexOf('Kategori')] = txData.kategori;
        updatedRow[headers.indexOf('Deskripsi')] = txData.deskripsi;
        updatedRow[headers.indexOf('Jumlah_Unit')] = txData.jumlahUnit;
        updatedRow[headers.indexOf('Harga_Per_Unit')] = txData.hargaPerUnit;
        updatedRow[headers.indexOf('Debit')] = debit;
        updatedRow[headers.indexOf('Kredit')] = kredit;
        updatedRow[headers.indexOf('Foto_Nota_URL')] = notaUrl;
        updatedRow[headers.indexOf('Catatan_Tambahan')] = txData.catatan || updatedRow[headers.indexOf('Catatan_Tambahan')];
        updatedRow[headers.indexOf('Terakhir_Diubah_Oleh')] = session.fullName;
        updatedRow[headers.indexOf('Timestamp')] = new Date();

        sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRow]);
        
        sortAndRecalculateSheetUM(sheet);
        try { CacheService.getScriptCache().put('jurnalum_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil diperbarui." };
    } catch (e) {
        Logger.log(`Error in updateJurnalUMTransaction: ${e.stack}`);
        throw new Error(`Gagal memperbarui transaksi: ${e.message}`);
    }
}

/**
 * Menghapus transaksi berdasarkan ID.
 * @param {string} id ID transaksi yang akan dihapus.
 * @returns {object} Objek status keberhasilan.
 */
function deleteJurnalUMTransaction(id) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'jurnalum_delete')) { // Ganti izin jika perlu
        throw new Error("Anda tidak memiliki izin untuk menghapus transaksi.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKU_POTONGAN_UM_SHEET_NAME);
        const { rowIndex } = findRowByIdUM(id, sheet);

        sheet.deleteRow(rowIndex);
        
        sortAndRecalculateSheetUM(sheet);
        try { CacheService.getScriptCache().put('jurnalum_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil dihapus." };
    } catch (e) {
        Logger.log(`Error in deleteJurnalUMTransaction: ${e.stack}`);
        throw new Error(`Gagal menghapus transaksi: ${e.message}`);
    }
}


// --- FUNGSI HELPER ---

/**
 * Mencari baris berdasarkan ID unik di kolom pertama.
 */
function findRowByIdUM(id, sheet) {
    const idColumnIndex = 1; // Kolom 'Row_ID' adalah kolom pertama (index 1)
    const ids = sheet.getRange(2, idColumnIndex, sheet.getLastRow() - 1, 1).getValues();
    const rowIndexInArray = ids.findIndex(row => row[0] == id);
    
    if (rowIndexInArray === -1) {
        throw new Error(`Transaksi dengan ID "${id}" tidak ditemukan.`);
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return { rowIndex: rowIndexInArray + 2, headers: headers };
}

/**
 * Menghitung ulang saldo dari baris tertentu hingga akhir.
 */
function recalculateBalancesFromUM(startRow, sheet, headers) {
    const saldoIndex = headers.indexOf('Saldo');
    const debitIndex = headers.indexOf('Debit');
    const kreditIndex = headers.indexOf('Kredit');
    const lastRow = sheet.getLastRow();

    if (startRow > lastRow) return;

    let previousBalance = (startRow > 2) ? Number(sheet.getRange(startRow - 1, saldoIndex + 1).getValue()) || 0 : 0;

    const rangeToUpdate = sheet.getRange(startRow, 1, lastRow - startRow + 1, headers.length);
    const values = rangeToUpdate.getValues();

    values.forEach(row => {
        const debit = Number(row[debitIndex]) || 0;
        const kredit = Number(row[kreditIndex]) || 0;
        const currentBalance = previousBalance + debit - kredit;
        row[saldoIndex] = currentBalance;
        previousBalance = currentBalance;
    });

    rangeToUpdate.setValues(values);
}

/**
 * Mengurutkan seluruh sheet berdasarkan tanggal dan menghitung ulang semua saldo.
 */
function sortAndRecalculateSheetUM(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  
  if (lastRow <= 1) return; // Hentikan jika tidak ada data

  const dataRange = sheet.getRange(2, 1, lastRow - 1, lastColumn);
  
  // Mengurutkan data berdasarkan kolom Tanggal (kolom ke-2)
  const dateColumnIndex = 2;
  dataRange.sort({ column: dateColumnIndex, ascending: true });
  
  SpreadsheetApp.flush(); // Terapkan pengurutan
  
  // Setelah diurutkan, hitung ulang semua saldo dari baris pertama data (baris ke-2).
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  recalculateBalancesFromUM(2, sheet, headers);
}


/**
 * Memformat objek Date menjadi string "dd/MM/yyyy".
 */
function formatDateUM(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

/**
 * Mengubah string "dd/MM/yyyy" menjadi objek Date.
 */
function parseDateFromStringUM(dateString) {
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split(/[\/-]/);
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return null;
}

/**
 * Mengubah setiap kata dalam string menjadi huruf kapital di awal.
 */
function capitalizeEachWordUM(str) {
  if (typeof str !== 'string' || !str) {
    return '';
  }
  return str.replace(/\b\w/g, char => char.toUpperCase());
}

/**
 * Memetakan baris data dari sheet menjadi objek transaksi yang rapi.
 */
function mapRowToTransactionUM(row, headers) {
  const tx = {};
  headers.forEach((header, i) => {
    if (header && typeof header === 'string') {
      let key = header.toLowerCase().trim().replace(/ /g, '_');
      
      // Pemetaan khusus dari nama kolom sheet ke kunci objek
      if (key === 'row_id') key = 'id';
      if (key === 'jenis_transaksi') key = 'jenis';
      if (key === 'catatan_tambahan') key = 'catatan';
      if (key === 'foto_nota_url') key = 'nota_url';
      if (key === 'terakhir_diubah_oleh') key = 'diperbarui_oleh';

      let value = row[i];
      if (value instanceof Date) {
        tx[key] = formatDateUM(value);
      } else {
        if (key === 'deskripsi' && typeof value === 'string') {
          tx[key] = capitalizeEachWordUM(value);
        } else {
          tx[key] = value;
        }
      }
    }
  });
  return tx;
}

/**
 * Menghitung total pemasukan, pengeluaran, dan sisa saldo dari daftar transaksi.
 */
function calculateSummaryUM(transactions) {
    const totalPemasukan = transactions.reduce((acc, tx) => acc + (Number(tx.debit) || 0), 0);
    const totalPengeluaran = transactions.reduce((acc, tx) => acc + (Number(tx.kredit) || 0), 0);
    const sisaSaldo = totalPemasukan - totalPengeluaran;
    return { totalPemasukan, totalPengeluaran, sisaSaldo };
}

/**
 * Mengambil daftar kategori dari sheet Kategori_PotonganUM.
 */
function getJurnalUMCategories(ss) {
  const sheet = ss.getSheetByName(KATEGORI_POTONGAN_UM_SHEET_NAME);
  if (!sheet) return { pemasukan: [], pengeluaran: [] };
  
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { pemasukan: [], pengeluaran: [] };

  const headers = data.shift();
  const pemasukanIndex = headers.indexOf('Jenis_Pemasukan');
  const pengeluaranIndex = headers.indexOf('Jenis_Pengeluaran');

  const categories = { pemasukan: [], pengeluaran: [] };
  
  data.forEach(row => {
    if (pemasukanIndex !== -1 && row[pemasukanIndex]) {
      categories.pemasukan.push(row[pemasukanIndex]);
    }
    if (pengeluaranIndex !== -1 && row[pengeluaranIndex]) {
      categories.pengeluaran.push(row[pengeluaranIndex]);
    }
  });

  return categories;
}

/**
 * Mengunggah file nota ke Google Drive.
 */
function uploadFileToDriveUM(fileInfo, txData) {
  const folderId = txData.jenis === 'Pemasukan' ? PEMASUKAN_NOTA_FOLDER_ID_UM : PENGELUARAN_NOTA_FOLDER_ID_UM;
  const folder = DriveApp.getFolderById(folderId);
  
  const decodedData = Utilities.base64Decode(fileInfo.base64Data);
  const dateObj = new Date(txData.tanggal);
  const formattedDate = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyyMMdd");
  
  const cleanedDescription = txData.deskripsi.replace(/[^a-zA-Z0-9_ -]/g, '').replace(/ /g, '_');
  const cleanedCategory = txData.kategori.replace(/[^a-zA-Z0-9_ -]/g, '').replace(/ /g, '_');

  const newFileName = `${formattedDate}_${txData.jenis}_${cleanedCategory}_${cleanedDescription}.${fileInfo.fileName.split('.').pop()}`;

  const blob = Utilities.newBlob(decodedData, fileInfo.mimeType, newFileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  return `https://drive.google.com/thumbnail?id=${file.getId()}`;
}
