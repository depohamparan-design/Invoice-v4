/**
 * Mengambil data awal untuk halaman Buku Kantor.
 */
function getBukuKantorInitialData(dateRange) {
  const effectiveDateRange = dateRange || {};

  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }
    // Cache pendek berdasarkan rentang tanggal + cachebuster
    const _cache = CacheService.getScriptCache();
    const _cb = _cache.get('bukukantor_cb') || 'cb0';
    const _startKey = String(effectiveDateRange.startDate || '').replace(/[^0-9]/g,'');
    const _endKey = String(effectiveDateRange.endDate || '').replace(/[^0-9]/g,'');
    const _key = `bukukantor_init_${_startKey}_${_endKey}_${_cb}`;
    const _cached = _cache.get(_key);
    if (_cached) {
      try { return JSON.parse(_cached); } catch (e) {}
    }
    
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUKANTOR_SHEET_NAME); // Menggunakan BUKUKANTOR_SHEET_NAME
    if (!sheet) throw new Error(`Sheet "${BUKUKANTOR_SHEET_NAME}" tidak ditemukan.`);
    
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
        return {
            transactions: [],
            summary: { totalPemasukan: 0, totalPengeluaran: 0, sisaSaldo: 0 },
            categories: getBukuKantorCategories(ss), // Menggunakan getBukuKantorCategories
            permissions: { 
              canCreate: isAuthorized(session.role, 'bukukantor_create'), // Izin untuk Buku Kantor
              canEdit: isAuthorized(session.role, 'bukukantor_edit'),   // Izin untuk Buku Kantor
              canDelete: isAuthorized(session.role, 'bukukantor_delete') // Izin untuk Buku Kantor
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
      categories: getBukuKantorCategories(ss), // Menggunakan getBukuKantorCategories
      permissions: {
        canCreate: isAuthorized(session.role, 'bukukantor_create'), // Izin untuk Buku Kantor
        canEdit: isAuthorized(session.role, 'bukukantor_edit'),   // Izin untuk Buku Kantor
        canDelete: isAuthorized(session.role, 'bukukantor_delete') // Izin untuk Buku Kantor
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
 * Menambahkan transaksi baru Buku Kantor.
 */
function addNewBukuKantorTransaction(txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukukantor_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi Buku Kantor.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUKANTOR_SHEET_NAME);

    let notaUrl = '';
    if (txData.fileInfo) {
      notaUrl = uploadFileToDrive(txData.fileInfo, txData, 'BukuKantor');
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // Perhitungan saldo sementara, akan dikoreksi oleh recalculateBalancesFrom
    const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
    const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
    const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;

    const newRow = [
      txData.id || `BK-${new Date().getTime()}`,
      new Date(txData.tanggal), txData.jenis, txData.kategori, capitalizeWords(txData.deskripsi),
      txData.jumlahUnit, txData.hargaPerUnit, debit, kredit, 0, // Saldo awal diisi 0, akan dihitung ulang
      txData.catatan, notaUrl, session.fullName, session.fullName, new Date()
    ];
    
    sheet.appendRow(newRow);
    
    // --- PERBAIKAN DIMULAI DI SINI ---
    // 1. Urutkan seluruh sheet berdasarkan kolom Tanggal (kolom ke-2)
    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    dataRange.sort({column: 2, ascending: true}); // Kolom Tanggal adalah kolom B (indeks 2)

    // 2. Hitung ulang semua saldo dari baris pertama data (baris ke-2)
    recalculateBalancesFrom(2, sheet, headers);
    // --- PERBAIKAN SELESAI ---

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('bukukantor_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi Buku Kantor berhasil ditambahkan." };
  } catch (e) {
    throw new Error(`Gagal menyimpan transaksi Buku Kantor: ${e.message}`);
  }
}


/**
 * FUNGSI BARU: Menambahkan beberapa transaksi Buku Kantor sekaligus (bulk).
 * @param {Array<Object>} transactions - Array dari objek transaksi.
 */
function addBulkBukuKantorTransactions(transactions) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'bukukantor_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi Buku Kantor.");
  }
  if (!transactions || !Array.isArray(transactions) || transactions.length === 0) {
    throw new Error("Tidak ada data transaksi Buku Kantor untuk ditambahkan.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUKANTOR_SHEET_NAME);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    const rowsToAppend = [];
    const timestamp = new Date();

    transactions.forEach((tx, index) => {
      const totalAmount = parseFloat(tx.jumlahUnit) * parseFloat(tx.hargaPerUnit);
      const debit = tx.jenis === 'Pemasukan' ? totalAmount : 0;
      const kredit = tx.jenis === 'Pengeluaran' ? totalAmount : 0;
      
      const newRow = [
        `BK-${timestamp.getTime()}-${index}`,
        new Date(tx.tanggal),
        tx.jenis,
        tx.kategori,
        capitalizeWords(tx.deskripsi),
        tx.jumlahUnit,
        tx.hargaPerUnit,
        debit,
        kredit,
        0, // Saldo awal diisi 0, akan dihitung ulang
        '', 
        '', 
        session.fullName,
        session.fullName,
        timestamp
      ];
      rowsToAppend.push(newRow);
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }

    // --- PERBAIKAN DIMULAI DI SINI ---
    // 1. Urutkan seluruh sheet berdasarkan kolom Tanggal (kolom ke-2)
    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    dataRange.sort({column: 2, ascending: true}); // Kolom Tanggal adalah kolom B (indeks 2)

    // 2. Hitung ulang semua saldo dari baris pertama data (baris ke-2)
    recalculateBalancesFrom(2, sheet, headers);
    // --- PERBAIKAN SELESAI ---

    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().put('bukukantor_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: `${rowsToAppend.length} transaksi Buku Kantor berhasil ditambahkan.` };
  } catch (e) {
    throw new Error(`Gagal menyimpan transaksi massal Buku Kantor: ${e.message}`);
  }
}


/**
 * Memperbarui transaksi Buku Kantor yang ada.
 */
function updateBukuKantorTransaction(txData) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'bukukantor_edit')) {
        throw new Error("Anda tidak memiliki izin untuk mengubah transaksi Buku Kantor.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKUKANTOR_SHEET_NAME);
        const { rowIndex, headers } = findRowById(txData.id, sheet);

        let notaUrl = txData.nota_url_existing || '';
        if (txData.fileInfo) {
            notaUrl = uploadFileToDrive(txData.fileInfo, txData, 'BukuKantor');
        }

        const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
        const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
        const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;

        const updatedRow = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
        
        updatedRow[headers.indexOf('Tanggal')] = new Date(txData.tanggal);
        updatedRow[headers.indexOf('Jenis_Transaksi')] = txData.jenis;
        updatedRow[headers.indexOf('Kategori')] = txData.kategori;
        updatedRow[headers.indexOf('Deskripsi')] = capitalizeWords(txData.deskripsi);
        updatedRow[headers.indexOf('Jumlah_Unit')] = txData.jumlahUnit;
        updatedRow[headers.indexOf('Harga_Per_Unit')] = txData.hargaPerUnit;
        updatedRow[headers.indexOf('Debit')] = debit;
        updatedRow[headers.indexOf('Kredit')] = kredit;
        updatedRow[headers.indexOf('Catatan_Tambahan')] = txData.catatan;
        updatedRow[headers.indexOf('Foto_Nota_URL')] = notaUrl;
        updatedRow[headers.indexOf('Terakhir_Diubah_Oleh')] = session.fullName;
        updatedRow[headers.indexOf('Timestamp')] = new Date();

        sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRow]);
        
        // Urutkan lagi untuk memastikan jika tanggal diubah
        const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
        dataRange.sort({column: 2, ascending: true});

        // Hitung ulang semua saldo dari awal
        recalculateBalancesFrom(2, sheet, headers);
        try { CacheService.getScriptCache().put('bukukantor_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi Buku Kantor berhasil diperbarui." };
    } catch (e) {
        throw new Error(`Gagal memperbarui transaksi Buku Kantor: ${e.message}`);
    }
}

/**
 * Menghapus transaksi Buku Kantor.
 */
function deleteBukuKantorTransaction(id) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'bukukantor_delete')) {
        throw new Error("Anda tidak memiliki izin untuk menghapus transaksi Buku Kantor.");
    }

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(BUKUKANTOR_SHEET_NAME);
        const { rowIndex, headers } = findRowById(id, sheet);
        
        const rowToDelete = rowIndex; // Simpan nomor baris sebelum dihapus
        sheet.deleteRow(rowToDelete);
        
        // Jika masih ada data setelah baris header
        if (sheet.getLastRow() > 1) {
          // Hitung ulang dari baris tempat data dihapus
          recalculateBalancesFrom(rowToDelete, sheet, headers);
        }
        try { CacheService.getScriptCache().put('bukukantor_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi Buku Kantor berhasil dihapus." };
    } catch (e) {
        throw new Error(`Gagal menghapus transaksi Buku Kantor: ${e.message}`);
    }
}


// --- FUNGSI HELPER (Tidak ada perubahan signifikan di bawah ini) ---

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

    if (startRow > lastRow) return; // Jika tidak ada data untuk dihitung ulang

    // Saldo awal diambil dari baris sebelum startRow. Jika startRow adalah 2 (baris data pertama), saldo awal adalah 0.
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

function bukuKantor_formatDate(date) {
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
      if (key === 'deskripsi' && typeof value === 'string') {
        tx[key] = capitalizeWords(value);
      } else if (value instanceof Date) {
        tx[key] = bukuKantor_formatDate(value);
      } else {
        tx[key] = value;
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

function getBukuKantorCategories(ss) {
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

function uploadFileToDrive(fileInfo, txData, bookType) {
  let folderId;
  if (bookType === 'BukuKantor') {
    folderId = txData.jenis === 'Pemasukan' ? PEMASUKAN_NOTA_KANTOR_FOLDER_ID : PENGELUARAN_NOTA_KANTOR_FOLDER_ID;
  } else {
    folderId = txData.jenis === 'Pemasukan' ? PEMASUKAN_NOTA_FOLDER_ID : PENGELUARAN_NOTA_FOLDER_ID;
  }
  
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

function capitalizeWords(str) {
  if (!str) return '';
  return str.replace(/\b\w/g, char => char.toUpperCase());
}
