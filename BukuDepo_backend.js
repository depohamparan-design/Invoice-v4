/**
 * Mengambil data awal untuk halaman Buku Depo.
 */
function getBukuDepoInitialData(dateRange) {
  const effectiveDateRange = dateRange || {};

  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }
    // Cache pendek berdasarkan rentang tanggal + cachebuster
    const _cache = CacheService.getScriptCache();
    const _cb = _cache.get('bukudepo_cb') || 'cb0';
    const _startKey = String(effectiveDateRange.startDate || '').replace(/[^0-9]/g,'');
    const _endKey = String(effectiveDateRange.endDate || '').replace(/[^0-9]/g,'');
    const _key = `bukudepo_init_${_startKey}_${_endKey}_${_cb}`;
    const _cached = _cache.get(_key);
    if (_cached) {
      try { return JSON.parse(_cached); } catch (e) {}
    }
    
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${BUKUDEPO_SHEET_NAME}" tidak ditemukan.`);
    
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
        return {
            transactions: [],
            summary: { totalPemasukan: 0, totalPengeluaran: 0, sisaSaldo: 0 },
            categories: getBukuDepoCategories(ss),
            permissions: { 
              canCreate: isAuthorized(session.role, 'bukudepo_create'),
              canEdit: isAuthorized(session.role, 'bukudepo_edit'),
              canDelete: isAuthorized(session.role, 'bukudepo_delete')
            }
        };
    }

    const data = dataRange.getValues();
    const headers = data.shift();

    const parseDate = (dateStr) => {
        if (!dateStr || typeof dateStr !== 'string') return null;
        const parts = dateStr.split(/[\/-]/);
        if (parts.length === 3) {
            return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
        }
        return null;
    };

    const startDate = effectiveDateRange.startDate ? parseDate(effectiveDateRange.startDate) : null;
    const endDate = effectiveDateRange.endDate ? parseDate(effectiveDateRange.endDate) : null;
    if(endDate) endDate.setHours(23, 59, 59, 999);

    const allTransactions = data.map(row => mapRowToTransaction(row, headers));

    const transactions = allTransactions.filter(tx => {
      if (!startDate || !endDate) return true;
      const txDate = parseDateFromString(tx.tanggal); // tx.tanggal adalah string 'dd/MM/yyyy'
      if (!txDate) return false;
      return txDate >= startDate && txDate <= endDate;
    });

    const summary = calculateSummary(transactions);

    const result = {
      transactions: transactions,
      summary: summary,
      categories: getBukuDepoCategories(ss),
      permissions: {
        canCreate: isAuthorized(session.role, 'bukudepo_create'),
        canEdit: isAuthorized(session.role, 'bukudepo_edit'),
        canDelete: isAuthorized(session.role, 'bukudepo_delete')
      }
    };
    
    // Simpan ke cache 5 menit
    try { _cache.put(_key, JSON.stringify(result), 300); } catch (e) {}
    return result;

  } catch (e) {
    throw new Error(`Gagal mengambil data: ${e.message}`);
  }
}

/**
 * Menambahkan transaksi baru.
 */
function addNewBukuDepoTransaction(txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukudepo_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);

    let notaUrl = '';
    if (txData.fileInfo) {
      notaUrl = uploadFileToDrive(txData.fileInfo, txData);
    }

    // Tidak perlu menghitung saldo di sini, karena akan dihitung ulang nanti
    const newRow = [
      txData.id || `BD-${new Date().getTime()}`,
      new Date(txData.tanggal), txData.jenis, txData.kategori, txData.deskripsi,
      txData.jumlahUnit.toString().replace('.', ','), txData.hargaPerUnit, 
      txData.jenis === 'Pemasukan' ? (parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit)) : 0, 
      txData.jenis === 'Pengeluaran' ? (parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit)) : 0, 
      0, // Saldo diisi 0 sementara
      txData.catatan || '', notaUrl, session.fullName, session.fullName, new Date()
    ];
    
    sheet.appendRow(newRow);
    
    // **PERBAIKAN UTAMA**: Panggil fungsi untuk mengurutkan dan menghitung ulang
    sortAndRecalculateSheet(sheet);

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('bukudepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil ditambahkan dan semua saldo telah diurutkan ulang." };
  } catch (e) {
    Logger.log(`Error in addNewBukuDepoTransaction: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi: ${e.message}`);
  }
}

/**
 * FUNGSI BARU: Menambahkan beberapa transaksi sekaligus (bulk).
 * @param {Array<Object>} transactions - Array dari objek transaksi.
 */
function addBulkBukuDepoTransactions(transactions) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukudepo_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }
  if (!transactions || !Array.isArray(transactions) || transactions.length === 0) {
    throw new Error("Tidak ada data transaksi untuk ditambahkan.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    const rowsToAppend = [];
    const timestamp = new Date();

    transactions.forEach((tx, index) => {
      const totalAmount = parseFloat(tx.jumlahUnit) * parseFloat(tx.hargaPerUnit);
      const debit = tx.jenis === 'Pemasukan' ? totalAmount : 0;
      const kredit = tx.jenis === 'Pengeluaran' ? totalAmount : 0;
      
      const newRow = [
        `BD-${timestamp.getTime()}-${index}`, new Date(tx.tanggal), tx.jenis, tx.kategori,
        tx.deskripsi, tx.jumlahUnit.toString().replace('.', ','), tx.hargaPerUnit, debit, kredit,
        0, // Saldo diisi 0 sementara
        '', '', session.fullName, session.fullName, timestamp
      ];
      rowsToAppend.push(newRow);
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }
    
    // **PERBAIKAN UTAMA**: Panggil fungsi untuk mengurutkan dan menghitung ulang
    sortAndRecalculateSheet(sheet);

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('bukudepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: `${rowsToAppend.length} transaksi berhasil ditambahkan dan semua saldo telah diurutkan ulang.` };
  } catch (e) {
    Logger.log(`Error in addBulkBukuDepoTransactions: ${e.stack}`);
    throw new Error(`Gagal menyimpan transaksi massal: ${e.message}`);
  }
}


/**
 * Memperbarui transaksi yang ada.
 */
function updateBukuDepoTransaction(txData) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'bukudepo_edit')) {
        throw new Error("Anda tidak memiliki izin untuk mengubah transaksi.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);
        const { rowIndex, headers } = findRowById(txData.id, sheet);

        let notaUrl = txData.nota_url_existing || '';
        if (txData.fileInfo) {
            notaUrl = uploadFileToDrive(txData.fileInfo, txData);
        }

        const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
        const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
        const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;

        const updatedRow = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
        
        updatedRow[headers.indexOf('Tanggal')] = new Date(txData.tanggal);
        updatedRow[headers.indexOf('Jenis_Transaksi')] = txData.jenis;
        updatedRow[headers.indexOf('Kategori')] = txData.kategori;
        updatedRow[headers.indexOf('Deskripsi')] = txData.deskripsi;
        updatedRow[headers.indexOf('Jumlah_Unit')] = txData.jumlahUnit.toString().replace('.', ',');
        updatedRow[headers.indexOf('Harga_Per_Unit')] = txData.hargaPerUnit;
        updatedRow[headers.indexOf('Debit')] = debit;
        updatedRow[headers.indexOf('Kredit')] = kredit;
        updatedRow[headers.indexOf('Foto_Nota_URL')] = notaUrl;
        updatedRow[headers.indexOf('Terakhir_Diubah_Oleh')] = session.fullName;
        updatedRow[headers.indexOf('Timestamp')] = new Date();

        sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRow]);
        
        // **PERBAIKAN UTAMA**: Panggil fungsi untuk mengurutkan dan menghitung ulang
        sortAndRecalculateSheet(sheet);

        try { CacheService.getScriptCache().put('bukudepo_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil diperbarui dan semua saldo telah diurutkan ulang." };
    } catch (e) {
        Logger.log(`Error in updateBukuDepoTransaction: ${e.stack}`);
        throw new Error(`Gagal memperbarui transaksi: ${e.message}`);
    }
}

/**
 * Menghapus transaksi.
 */
function deleteBukuDepoTransaction(id) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'bukudepo_delete')) {
        throw new Error("Anda tidak memiliki izin untuk menghapus transaksi.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);
        const { rowIndex, headers } = findRowById(id, sheet);

        sheet.deleteRow(rowIndex);
        
        if (rowIndex <= sheet.getLastRow()) {
          recalculateBalancesFrom(rowIndex, sheet, headers);
        }
        try { CacheService.getScriptCache().put('bukudepo_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil dihapus." };
    } catch (e) {
        throw new Error(`Gagal menghapus transaksi: ${e.message}`);
    }
}


// --- FUNGSI HELPER ---

function findRowById(id, sheet) {
    const idIndex = 0; 
    const ids = sheet.getRange(2, idIndex + 1, sheet.getLastRow() - 1, 1).getValues();
    const rowIndexInArray = ids.findIndex(row => row[0] == id);
    
    if (rowIndexInArray === -1) {
        throw new Error(`Transaksi dengan ID "${id}" tidak ditemukan.`);
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return { rowIndex: rowIndexInArray + 2, headers: headers };
}

function recalculateBalancesFrom(startRow, sheet, headers) {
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
    SpreadsheetApp.flush();
}

function bukudepo_formatDate(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function parseDateFromString(dateString) {
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split(/[\/-]/);
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return null;
}

/**
 * Mengubah setiap kata dalam string menjadi huruf kapital di awal.
 * @param {string} str String yang akan diformat.
 * @returns {string} String dengan setiap kata diawali huruf kapital.
 */
function capitalizeEachWord(str) {
  if (typeof str !== 'string' || !str) {
    return '';
  }
  return str.replace(/\b\w/g, char => char.toUpperCase());
}


function mapRowToTransaction(row, headers) {
  const tx = {};
  headers.forEach((header, i) => {
    if (header && typeof header === 'string') {
      let key = header.toLowerCase().trim().replace(/ /g, '_');
      if (key === 'terakhir_diubah_oleh') key = 'diperbarui_oleh';
      if (key === 'catatan_tambahan') key = 'catatan';
      if (key === 'foto_nota_url') key = 'nota_url';
      if (key === 'row_id' || key === 'id_transaksi') key = 'id';

      let value = row[i];
      if (value instanceof Date) {
        tx[key] = bukudepo_formatDate(value);
      } else {
        // Terapkan Capitalize Each Word untuk kolom deskripsi
        if (key === 'deskripsi' && typeof value === 'string') {
          tx[key] = capitalizeEachWord(value);
        } else {
          tx[key] = value;
        }
      }
    }
  });
  return tx;
}

function calculateSummary(transactions) {
    const totalPemasukan = transactions.reduce((acc, tx) => acc + (Number(tx.debit) || 0), 0);
    const totalPengeluaran = transactions.reduce((acc, tx) => acc + (Number(tx.kredit) || 0), 0);
    const sisaSaldo = totalPemasukan - totalPengeluaran;
    return { totalPemasukan, totalPengeluaran, sisaSaldo };
}

function getBukuDepoCategories(ss) {
  const sheet = ss.getSheetByName(KATEGORI_SHEET_NAME);
  if (!sheet) return { pemasukan: [], pengeluaran: [] };
  
  const data = sheet.getDataRange().getValues();
  if (data.length === 0) return { pemasukan: [], pengeluaran: [] };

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
 * Mengunggah file nota ke Google Drive dan mengembalikan URL gambar langsung.
 * @param {Object} fileInfo - Objek berisi base64Data, mimeType, fileName asli.
 * @param {Object} txData - Objek data transaksi yang berisi tanggal, jenis, kategori, deskripsi.
 */
function uploadFileToDrive(fileInfo, txData) {
  const folderId = txData.jenis === 'Pemasukan' ? PEMASUKAN_NOTA_FOLDER_ID : PENGELUARAN_NOTA_FOLDER_ID;
  const folder = DriveApp.getFolderById(folderId);
  
  const decodedData = Utilities.base64Decode(fileInfo.base64Data);
  
  // Format tanggal untuk nama file
  const dateObj = new Date(txData.tanggal);
  const formattedDate = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyyMMdd");
  
  // Bersihkan deskripsi untuk nama file (hapus karakter yang tidak valid)
  // Tidak perlu mengkapitalisasi di sini karena ini untuk nama file
  const cleanedDescription = txData.deskripsi.replace(/[^a-zA-Z0-9_ -]/g, '').replace(/ /g, '_');
  const cleanedCategory = txData.kategori.replace(/[^a-zA-Z0-9_ -]/g, '').replace(/ /g, '_');

  // Buat nama file baru
  const newFileName = `${formattedDate}_${txData.jenis}_${cleanedCategory}_${cleanedDescription}.${fileInfo.fileName.split('.').pop()}`;

  const blob = Utilities.newBlob(decodedData, fileInfo.mimeType, newFileName); // Gunakan nama file baru
  
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  // PERUBAHAN: Menggunakan URL thumbnail
  return `https://drive.google.com/thumbnail?id=${file.getId()}`;
}

function sortAndRecalculateSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  
  if (lastRow <= 1) return; // Hentikan jika tidak ada data

  const dataRange = sheet.getRange(2, 1, lastRow - 1, lastColumn);
  
  // Mengurutkan data berdasarkan kolom Tanggal (kolom ke-2)
  dataRange.sort({ column: 2, ascending: true });
  
  SpreadsheetApp.flush(); // Terapkan pengurutan
  
  // Setelah diurutkan, hitung ulang semua saldo dari baris pertama data (baris ke-2).
  recalculateBalancesFrom(2, sheet, sheet.getRange(1, 1, 1, lastColumn).getValues()[0]);
}
