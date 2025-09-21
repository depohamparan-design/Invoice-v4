/**
 * FUNGSI HELPER BARU: Mengubah format string menjadi Capitalize Each Word.
 * @param {string} str String yang akan diformat.
 * @returns {string} String yang sudah diformat.
 */
function capitalizeEachWord_(str) {
  if (!str || typeof str !== 'string') return str;
  // Ubah semua menjadi huruf kecil, lalu ubah huruf pertama setiap kata menjadi besar.
  return str.toLowerCase().replace(/\b\w/g, function(char) {
    return char.toUpperCase();
  });
}

/**
 * Mengambil daftar jurnal, beserta izin untuk mengelolanya.
 */
function getJournalList() {
  try {
    const session = getActiveUserSession();
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(MASTER_JURNAL_SHEET_NAME);
    
    const permissions = {
      canCreate: isAuthorized(session.role, 'master_jurnal_create'),
      canEdit: isAuthorized(session.role, 'master_jurnal_edit'),
      canDelete: isAuthorized(session.role, 'master_jurnal_delete')
    };

    if (!sheet) {
      return {
        list: [{
          journalName: "Jurnal Depo Krakitan",
          sheetName: JURNALDEPO_SHEET_NAME,
          reportTitle: "PASIR - HAMPARAN KRAKITAN"
        }],
        permissions: permissions
      };
    }
    const range = sheet.getRange("A2:C" + sheet.getLastRow());
    const values = range.getValues();
    
    const journalList = values.map(row => {
      return {
        journalName: row[0],
        sheetName: row[1],
        reportTitle: row[2]
      };
    }).filter(j => j.journalName && j.sheetName);

    return { list: journalList, permissions: permissions };
  } catch (e) {
    throw new Error(`Gagal mengambil daftar jurnal: ${e.message}`);
  }
}

/**
 * Membuat jurnal baru secara dinamis.
 */
function createNewJournal(journalData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'master_jurnal_create')) { 
    throw new Error("Anda tidak memiliki izin untuk membuat jurnal baru.");
  }
  const { journalName, sheetName, reportTitle } = journalData;
  if (!journalName || !sheetName || !reportTitle) {
    throw new Error("Semua field wajib diisi.");
  }
  if (/[\\/?*[\]:]/.test(sheetName) || sheetName.length > 100) {
    throw new Error("Nama Sheet mengandung karakter yang tidak valid atau terlalu panjang.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    if (ss.getSheetByName(sheetName)) {
      throw new Error(`Sheet dengan nama "${sheetName}" sudah ada.`);
    }
    const masterSheet = ss.getSheetByName(MASTER_JURNAL_SHEET_NAME);
    if (!masterSheet) throw new Error(`Sheet master "${MASTER_JURNAL_SHEET_NAME}" tidak ditemukan.`);
    const journalNames = masterSheet.getRange("A2:A").getValues().flat().filter(String);
    if (journalNames.includes(journalName)) {
        throw new Error(`Nama Jurnal "${journalName}" sudah digunakan.`);
    }
    const newSheet = ss.insertSheet(sheetName);
    const templateSheet = ss.getSheetByName(JURNALDEPO_SHEET_NAME);
    if (templateSheet) {
      const templateHeaderRange = templateSheet.getRange(1, 1, 1, templateSheet.getLastColumn());
      templateHeaderRange.copyTo(newSheet.getRange(1, 1));
      newSheet.getRange(1, 1, 1, templateSheet.getLastColumn()).setFontWeight("bold");
      for (let i = 1; i <= templateSheet.getLastColumn(); i++) {
        newSheet.setColumnWidth(i, templateSheet.getColumnWidth(i));
      }
    } else {
        const headers = ["ID_Transaksi", "Tanggal", "Jenis_Transaksi", "Kategori", "Deskripsi", "Jumlah_Unit", "Harga_Per_Unit", "Debit", "Kredit", "Saldo", "Catatan_Tambahan", "Foto_Nota_URL", "Dibuat_Oleh", "Terakhir_Diubah_Oleh", "Timestamp"];
        newSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    }
    masterSheet.appendRow([journalName, sheetName, reportTitle]);
    SpreadsheetApp.flush();
    return { success: true, message: `Jurnal "${journalName}" berhasil dibuat.` };
  } catch (e) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const failedSheet = ss.getSheetByName(sheetName);
    if (failedSheet) {
        ss.deleteSheet(failedSheet);
    }
    throw new Error(`Gagal membuat jurnal: ${e.message}`);
  }
}

/**
 * Memperbarui detail jurnal di Master_Jurnal.
 */
function updateJournal(journalData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'master_jurnal_edit')) {
    throw new Error("Anda tidak memiliki izin untuk mengedit jurnal.");
  }

  const { originalSheetName, journalName, reportTitle } = journalData;
  if (!originalSheetName || !journalName || !reportTitle) {
    throw new Error("Data tidak lengkap untuk pembaruan.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const masterSheet = ss.getSheetByName(MASTER_JURNAL_SHEET_NAME);
    if (!masterSheet) throw new Error(`Sheet master "${MASTER_JURNAL_SHEET_NAME}" tidak ditemukan.`);
    
    const data = masterSheet.getDataRange().getValues();
    const sheetNameColumnIndex = 1;
    let rowIndexToUpdate = -1;

    for (let i = 1; i < data.length; i++) {
      if (data[i][sheetNameColumnIndex] === originalSheetName) {
        rowIndexToUpdate = i + 1;
        break;
      }
    }

    if (rowIndexToUpdate === -1) {
      throw new Error(`Jurnal dengan sheet "${originalSheetName}" tidak ditemukan di Master Jurnal.`);
    }

    masterSheet.getRange(rowIndexToUpdate, 1).setValue(journalName);
    masterSheet.getRange(rowIndexToUpdate, 3).setValue(reportTitle);

    SpreadsheetApp.flush();
    return { success: true, message: `Jurnal "${journalName}" berhasil diperbarui.` };

  } catch (e) {
    throw new Error(`Gagal memperbarui jurnal: ${e.message}`);
  }
}

/**
 * Menghapus jurnal dari Master_Jurnal dan sheet datanya.
 */
function deleteJournal(journalInfo) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'master_jurnal_delete')) {
    throw new Error("Anda tidak memiliki izin untuk menghapus jurnal.");
  }

  const { sheetName, journalName } = journalInfo;
  if (!sheetName) {
    throw new Error("Nama sheet diperlukan untuk menghapus jurnal.");
  }

  if (sheetName === JURNALDEPO_SHEET_NAME) {
    throw new Error("Jurnal template (Jurnal_Depo) tidak dapat dihapus.");
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    
    const sheetToDelete = ss.getSheetByName(sheetName);
    if (sheetToDelete) {
      ss.deleteSheet(sheetToDelete);
    }

    const masterSheet = ss.getSheetByName(MASTER_JURNAL_SHEET_NAME);
    if (masterSheet) {
      const data = masterSheet.getDataRange().getValues();
      const sheetNameColumnIndex = 1;
      let rowIndexToDelete = -1;

      for (let i = 1; i < data.length; i++) {
        if (data[i][sheetNameColumnIndex] === sheetName) {
          rowIndexToDelete = i + 1;
          break;
        }
      }

      if (rowIndexToDelete !== -1) {
        masterSheet.deleteRow(rowIndexToDelete);
      }
    }

    SpreadsheetApp.flush();
    return { success: true, message: `Jurnal "${journalName}" dan sheet datanya berhasil dihapus.` };

  } catch (e) {
    throw new Error(`Gagal menghapus jurnal: ${e.message}`);
  }
}


/**
 * Mengambil data awal untuk halaman Jurnal Depo.
 */
function getJurnalDepoInitialData(journalInfo, dateRange) {
  const effectiveDateRange = dateRange || {};
  const sheetName = journalInfo ? journalInfo.sheetName : JURNALDEPO_SHEET_NAME;

  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }
    // Cache pendek berdasarkan sheet + rentang tanggal + cachebuster
    const _cache = CacheService.getScriptCache();
    const _cb = _cache.get('jurnaldepo_cb') || 'cb0';
    const _startKey = String(effectiveDateRange.startDate || '').replace(/[^0-9]/g,'');
    const _endKey = String(effectiveDateRange.endDate || '').replace(/[^0-9]/g,'');
    const _key = `jurnaldepo_init_${sheetName}_${_startKey}_${_endKey}_${_cb}`;
    const _cached = _cache.get(_key);
    if (_cached) {
      try { return JSON.parse(_cached); } catch (e) {}
    }
    
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
    
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
        return {
            transactions: [],
            summary: { totalPemasukan: 0, totalPengeluaran: 0, sisaSaldo: 0 },
            categories: getJurnalDepoCategories(ss),
            permissions: { 
              canCreate: isAuthorized(session.role, 'jurnaldepo_create'),
              canEdit: isAuthorized(session.role, 'jurnaldepo_edit'),
              canDelete: isAuthorized(session.role, 'jurnaldepo_delete')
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

    const allTransactions = data.map(row => mapRowToTransactionJurnal(row, headers));

    const transactions = allTransactions.filter(tx => {
      if (!startDate || !endDate) return true;
      const txDate = parseDateFromStringJurnal(tx.tanggal);
      if (!txDate) return false;
      return txDate >= startDate && txDate <= endDate;
    });

    const summary = calculateSummaryJurnal(transactions);

    const result = {
      transactions: transactions,
      summary: summary,
      categories: getJurnalDepoCategories(ss),
      permissions: {
        canCreate: isAuthorized(session.role, 'jurnaldepo_create'),
        canEdit: isAuthorized(session.role, 'jurnaldepo_edit'),
        canDelete: isAuthorized(session.role, 'jurnaldepo_delete')
      }
    };
    // Simpan ke cache 5 menit
    try { _cache.put(_key, JSON.stringify(result), 300); } catch (e) {}
    return result;

  } catch (e) {
    throw new Error(`Gagal mengambil data dari ${sheetName}: ${e.message}`);
  }
}

/**
 * Menambahkan transaksi baru.
 */
function addNewJurnalDepoTransaction(journalInfo, txData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'jurnaldepo_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }
  const sheetName = journalInfo.sheetName;

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);

    let notaUrl = '';
    if (txData.fileInfo) {
      notaUrl = uploadFileToDriveJurnal(txData.fileInfo, txData);
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    // Saldo tidak perlu dihitung di sini karena akan dihitung ulang setelah pengurutan
    // const saldoIndex = headers.indexOf('Saldo');
    // if (saldoIndex === -1) throw new Error("Kolom 'Saldo' tidak ditemukan.");

    // const lastRow = sheet.getLastRow();
    // const lastBalance = (lastRow > 1) ? Number(sheet.getRange(lastRow, saldoIndex + 1).getValue()) || 0 : 0;
    
    const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
    const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
    const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;
    // const newBalance = lastBalance + debit - kredit; // Tidak perlu dihitung di sini

    const newRow = [
      txData.id || `JD-${new Date().getTime()}`,
      new Date(txData.tanggal), 
      txData.jenis, 
      txData.kategori, 
      capitalizeEachWord_(txData.deskripsi),
      txData.jumlahUnit.toString().replace('.', ','), 
      txData.hargaPerUnit, 
      debit, 
      kredit, 
      0, // Saldo sementara 0, akan dihitung ulang nanti
      '', 
      notaUrl, 
      session.fullName, 
      session.fullName, 
      new Date()
    ];
    
    sheet.appendRow(newRow);
    SpreadsheetApp.flush();

    // PENTING: Urutkan dan hitung ulang saldo setelah penambahan
    sortAndRecalculateAllBalances(sheet, headers);
    try { CacheService.getScriptCache().put('jurnaldepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: "Transaksi berhasil ditambahkan." };
  } catch (e) {
    throw new Error(`Gagal menyimpan transaksi: ${e.message}`);
  }
}

/**
 * Menambahkan beberapa transaksi sekaligus (bulk).
 */
function addBulkJurnalDepoTransactions(journalInfo, transactions) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'jurnaldepo_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah transaksi.");
  }
  if (!transactions || !Array.isArray(transactions) || transactions.length === 0) {
    throw new Error("Tidak ada data transaksi untuk ditambahkan.");
  }
  const sheetName = journalInfo.sheetName;

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // Saldo tidak perlu dihitung di sini karena akan dihitung ulang setelah pengurutan
    // const saldoIndex = headers.indexOf('Saldo');
    // if (saldoIndex === -1) throw new Error("Kolom 'Saldo' tidak ditemukan.");

    // const lastRow = sheet.getLastRow();
    // let currentBalance = (lastRow > 1) ? Number(sheet.getRange(lastRow, saldoIndex + 1).getValue()) || 0 : 0;

    const rowsToAppend = [];
    const timestamp = new Date();

    transactions.forEach((tx, index) => {
      const totalAmount = parseFloat(tx.jumlahUnit) * parseFloat(tx.hargaPerUnit);
      const debit = tx.jenis === 'Pemasukan' ? totalAmount : 0;
      const kredit = tx.jenis === 'Pengeluaran' ? totalAmount : 0;
      
      // currentBalance = currentBalance + debit - kredit; // Tidak perlu dihitung di sini

      const newRow = [
        `JD-${timestamp.getTime()}-${index}`,
        new Date(tx.tanggal),
        tx.jenis,
        tx.kategori,
        capitalizeEachWord_(tx.deskripsi),
        tx.jumlahUnit.toString().replace('.', ','),
        tx.hargaPerUnit,
        debit,
        kredit,
        0, // Saldo sementara 0, akan dihitung ulang nanti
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

    SpreadsheetApp.flush();

    // PENTING: Urutkan dan hitung ulang saldo setelah penambahan massal
    sortAndRecalculateAllBalances(sheet, headers);

    try { CacheService.getScriptCache().put('jurnaldepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: `${rowsToAppend.length} transaksi berhasil ditambahkan.` };
  } catch (e) {
    throw new Error(`Gagal menyimpan transaksi massal: ${e.message}`);
  }
}

/**
 * Memperbarui transaksi yang ada.
 */
function updateJurnalDepoTransaction(journalInfo, txData) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'jurnaldepo_edit')) {
        throw new Error("Anda tidak memiliki izin untuk mengubah transaksi.");
    }
    const sheetName = journalInfo.sheetName;

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
        const { rowIndex, headers } = findRowByIdJurnal(txData.id, sheet);

        let notaUrl = txData.nota_url_existing || '';
        if (txData.fileInfo) {
            notaUrl = uploadFileToDriveJurnal(txData.fileInfo, txData);
        }

        const totalAmount = parseFloat(txData.jumlahUnit) * parseFloat(txData.hargaPerUnit);
        const debit = txData.jenis === 'Pemasukan' ? totalAmount : 0;
        const kredit = txData.jenis === 'Pengeluaran' ? totalAmount : 0;

        const updatedRow = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
        
        updatedRow[headers.indexOf('Tanggal')] = new Date(txData.tanggal);
        updatedRow[headers.indexOf('Jenis_Transaksi')] = txData.jenis;
        updatedRow[headers.indexOf('Kategori')] = txData.kategori;
        updatedRow[headers.indexOf('Deskripsi')] = capitalizeEachWord_(txData.deskripsi); // PERUBAHAN: Terapkan format
        updatedRow[headers.indexOf('Jumlah_Unit')] = txData.jumlahUnit.toString().replace('.', ',');
        updatedRow[headers.indexOf('Harga_Per_Unit')] = txData.hargaPerUnit;
        updatedRow[headers.indexOf('Debit')] = debit;
        updatedRow[headers.indexOf('Kredit')] = kredit;
        updatedRow[headers.indexOf('Catatan_Tambahan')] = txData.catatan;
        updatedRow[headers.indexOf('Foto_Nota_URL')] = notaUrl;
        updatedRow[headers.indexOf('Terakhir_Diubah_Oleh')] = session.fullName;
        updatedRow[headers.indexOf('Timestamp')] = new Date();

        sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRow]);
        recalculateBalancesFromJurnal(rowIndex, sheet, headers);

        try { CacheService.getScriptCache().put('jurnaldepo_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil diperbarui." };
    } catch (e) {
        throw new Error(`Gagal memperbarui transaksi: ${e.message}`);
    }
}

/**
 * Menghapus transaksi.
 */
function deleteJurnalDepoTransaction(journalInfo, id) {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'jurnaldepo_delete')) {
        throw new Error("Anda tidak memiliki izin untuk menghapus transaksi.");
    }
    const sheetName = journalInfo.sheetName;

    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
        const { rowIndex, headers } = findRowByIdJurnal(id, sheet);

        sheet.deleteRow(rowIndex);
        
        if (rowIndex <= sheet.getLastRow()) {
          recalculateBalancesFromJurnal(rowIndex, sheet, headers);
        }
        try { CacheService.getScriptCache().put('jurnaldepo_cb', String(Date.now()), 21600); } catch (e) {}
        return { success: true, message: "Transaksi berhasil dihapus." };
    } catch (e) {
        throw new Error(`Gagal menghapus transaksi: ${e.message}`);
    }
}

// --- FUNGSI HELPER ---
function findRowByIdJurnal(id, sheet) {
    const idIndex = 0; 
    const ids = sheet.getRange(2, idIndex + 1, sheet.getLastRow() - 1, 1).getValues();
    const rowIndexInArray = ids.findIndex(row => row[0] == id);
    
    if (rowIndexInArray === -1) {
        throw new Error(`Transaksi dengan ID "${id}" tidak ditemukan.`);
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return { rowIndex: rowIndexInArray + 2, headers: headers };
}

function sortAndRecalculateAllBalances(sheet, headers) {
  const dataRange = sheet.getDataRange();
  if (dataRange.getNumRows() <= 1) { // Hanya header
    return;
  }

  const allData = dataRange.getValues();
  const headersRow = allData.shift(); // Pisahkan header

  const tanggalIndex = headersRow.indexOf('Tanggal');
  const debitIndex = headersRow.indexOf('Debit');
  const kreditIndex = headersRow.indexOf('Kredit');
  const saldoIndex = headersRow.indexOf('Saldo');

  if (tanggalIndex === -1 || debitIndex === -1 || kreditIndex === -1 || saldoIndex === -1) {
    throw new Error("Kolom 'Tanggal', 'Debit', 'Kredit', atau 'Saldo' tidak ditemukan.");
  }

  // Urutkan data berdasarkan tanggal
  allData.sort((a, b) => {
    const dateA = a[tanggalIndex] instanceof Date ? a[tanggalIndex].getTime() : new Date(a[tanggalIndex]).getTime();
    const dateB = b[tanggalIndex] instanceof Date ? b[tanggalIndex].getTime() : new Date(b[tanggalIndex]).getTime();
    return dateA - dateB;
  });

  // Hitung ulang saldo
  let currentBalance = 0;
  for (let i = 0; i < allData.length; i++) {
    const row = allData[i];
    const debit = Number(row[debitIndex]) || 0;
    const kredit = Number(row[kreditIndex]) || 0;
    currentBalance = currentBalance + debit - kredit;
    row[saldoIndex] = currentBalance;
  }

  // Tulis kembali data yang sudah diurutkan dan dihitung ulang ke sheet
  sheet.getRange(2, 1, allData.length, headersRow.length).setValues(allData);
  SpreadsheetApp.flush();
}

function recalculateBalancesFromJurnal(startRow, sheet, headers) {
    // Panggil fungsi global yang baru untuk mengurutkan dan menghitung ulang semua saldo
    sortAndRecalculateAllBalances(sheet, headers);
}

function jurnalDepo_formatDate(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function parseDateFromStringJurnal(dateString) {
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split(/[\/-]/);
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return null;
}

function mapRowToTransactionJurnal(row, headers) {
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
        tx[key] = jurnalDepo_formatDate(value);
      } else {
        tx[key] = value;
      }
    }
  });
  return tx;
}

function calculateSummaryJurnal(transactions) {
    const totalPemasukan = transactions.reduce((acc, tx) => acc + (Number(tx.debit) || 0), 0);
    const totalPengeluaran = transactions.reduce((acc, tx) => acc + (Number(tx.kredit) || 0), 0);
    const sisaSaldo = totalPemasukan - totalPengeluaran;
    return { totalPemasukan, totalPengeluaran, sisaSaldo };
}

function getJurnalDepoCategories(ss) {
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

function uploadFileToDriveJurnal(fileInfo, txData) {
  const folderId = txData.jenis === 'Pemasukan' ? PEMASUKAN_NOTA_FOLDER_ID : PENGELUARAN_NOTA_FOLDER_ID;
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


// --- FUNGSI EKSPOR ---

/**
 * Mengekspor data Jurnal Depo ke Google Spreadsheet baru.
 */
function exportJurnalToSpreadsheet(journalInfo, data, period) {
  try {
    const reportTitle = journalInfo.reportTitle || "Laporan Jurnal";
    const currencyFormat = '"Rp"#,##0;-"Rp"#,##0;"Rp" 0';

    const formatDate = (d) => {
      const day = d.getDate();
      const year = d.getFullYear();
      const monthNames = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
      const monthName = monthNames[d.getMonth()];
      return `${day} ${monthName} ${year}`;
    };

    const spreadsheet = SpreadsheetApp.create(`Laporan Jurnal - ${period}`);
    const initialSheet = spreadsheet.getActiveSheet();

    const transactionsByDate = {};
    data.forEach(tx => {
      const dateKey = tx.tanggal.replace(/\//g, '-');
      if (!transactionsByDate[dateKey]) {
        transactionsByDate[dateKey] = [];
      }
      transactionsByDate[dateKey].push(tx);
    });

    const sortedDates = Object.keys(transactionsByDate).sort((a, b) => {
      const dateA = new Date(a.split(/[\/-]/).reverse().join('-'));
      const dateB = new Date(b.split(/[\/-]/).reverse().join('-'));
      return dateA - dateB;
    });
    
    let previousDaySaldo = 0;

    for (const dateKey of sortedDates) {
      const transactions = transactionsByDate[dateKey];
      const dateParts = dateKey.split(/[\/-]/); 
      const sheetDate = new Date(dateParts[2], dateParts[1] - 1, dateParts[0]);
      const sheetName = formatDate(sheetDate); 
      const sheet = spreadsheet.insertSheet(sheetName);
      const nextDayDate = new Date(sheetDate);
      nextDayDate.setDate(sheetDate.getDate() + 1);
      const sheetDateStr = sheetName;
      const nextDayDateStr = formatDate(nextDayDate);
      const dynamicDateRange = `${sheetDateStr} - ${nextDayDateStr}`;
      try {
        sheet.setGridLinesVisible(false);
      } catch (gridError) {
        console.warn(`Peringatan: Gagal menyembunyikan gridlines untuk sheet "${sheetName}". Error: ${gridError.message}`);
      }
      sheet.setColumnWidth(1, 40); sheet.setColumnWidth(2, 250); sheet.setColumnWidth(3, 80); sheet.setColumnWidth(4, 80); sheet.setColumnWidth(5, 120); sheet.setColumnWidth(6, 120); sheet.setColumnWidth(7, 120); sheet.setColumnWidth(8, 140);
      sheet.getRange("A2:H2").merge().setValue("JOURNAL HARIAN").setHorizontalAlignment("center").setFontWeight("bold").setFontSize(14);
      sheet.getRange("A4:D4").merge().setValue(dynamicDateRange).setBackground("#FFD966").setFontWeight("bold").setHorizontalAlignment("center");
      sheet.getRange("F4:H4").merge().setValue(reportTitle.toUpperCase()).setBackground("#FFFF00").setFontWeight("bold").setHorizontalAlignment("center");

      const headerStyles = { background: "#9BC2E6", fontWeight: "bold", horizontalAlignment: "center", verticalAlignment: "middle" };
      const headerRange = sheet.getRange("A5:H6");
      headerRange.setValues([ ["No", "Item", "Detail", null, null, "Debit", "Kredit", "Saldo"], [null, null, "Jumlah", "Satuan", "Harga", null, null, null] ]);
      headerRange.setBackground(headerStyles.background).setFontWeight(headerStyles.fontWeight).setHorizontalAlignment(headerStyles.horizontalAlignment).setVerticalAlignment(headerStyles.verticalAlignment);
      sheet.getRange("A5:A6").merge(); sheet.getRange("B5:B6").merge(); sheet.getRange("C5:E5").merge(); sheet.getRange("F5:F6").merge(); sheet.getRange("G5:G6").merge(); sheet.getRange("H5:H6").merge();
      sheet.getRange("A5:H6").setBorder(true, true, true, true, true, true);

      let currentRow = 7;
      let grandTotalDebit = 0;
      let grandTotalKredit = 0;
      
      if (previousDaySaldo !== 0) {
        const saldoAwalRange = sheet.getRange(currentRow, 1, 1, 8);
        saldoAwalRange.setValues([ ['', 'Sisa Saldo Kemarin', '', '', '', '', '', previousDaySaldo] ]);
        saldoAwalRange.setFontStyle('italic').setFontWeight('bold');
        saldoAwalRange.setBorder(true, true, true, true, true, true);
        saldoAwalRange.getCell(1, 8).setNumberFormat(currencyFormat);
        currentRow++;
      }
      
      const transactionStartRow = currentRow;
      transactions.forEach((tx, index) => {
        const rowData = [ index + 1, tx.deskripsi, tx.jumlah_unit || '', '', tx.harga_per_unit || '', tx.debit || '', tx.kredit || '', tx.saldo ];
        sheet.getRange(currentRow, 1, 1, 8).setValues([rowData]);
        sheet.getRange(currentRow, 5, 1, 4).setNumberFormat(currencyFormat);
        grandTotalDebit += Number(tx.debit) || 0;
        grandTotalKredit += Number(tx.kredit) || 0;
        currentRow++;
      });
      const numTransactionRows = currentRow - transactionStartRow;
      if (numTransactionRows > 0) {
        sheet.getRange(transactionStartRow, 1, numTransactionRows, 8).setBorder(true, true, true, true, true, true);
      }
      sheet.getRange(currentRow, 1, 1, 8).setBorder(true, true, true, true, true, true);
      currentRow++; 
      const totalRow = currentRow;
      sheet.getRange(`A${totalRow}:E${totalRow}`).merge().setValue("GRAND TOTAL").setHorizontalAlignment("center").setFontWeight("bold");
      sheet.getRange(`F${totalRow}`).setValue(grandTotalDebit);
      sheet.getRange(`G${totalRow}`).setValue(grandTotalKredit);
      const lastSaldo = transactions.length > 0 ? transactions[transactions.length - 1].saldo : previousDaySaldo;
      sheet.getRange(`H${totalRow}`).setValue(lastSaldo);
      sheet.getRange(`A${totalRow}:H${totalRow}`).setBackground("#9BC2E6").setFontWeight("bold").setNumberFormat(currencyFormat).setBorder(true, true, true, true, true, true);
      const noteRow = totalRow + 2;
      sheet.getRange(`A${noteRow}`).setValue("Note :").setFontWeight("bold");
      const noteText = `1. Terhitung dari ${sheetDateStr} Pukul 08.00 WIB sampai dengan ${nextDayDateStr} Pukul 08.00 WIB (24h)`;
      sheet.getRange(`B${noteRow}:H${noteRow}`).merge().setValue(noteText).setFontStyle("italic");
      previousDaySaldo = lastSaldo;
    }
    spreadsheet.deleteSheet(initialSheet);
    if (spreadsheet.getSheets().length > 0) {
      spreadsheet.setActiveSheet(spreadsheet.getSheets()[0]);
    }

    const folder = DriveApp.getFolderById(JURNAL_FOLDER_ID); 
    const file = DriveApp.getFileById(spreadsheet.getId());
    file.moveTo(folder);

    return { success: true, name: spreadsheet.getName(), url: spreadsheet.getUrl() };
  } catch (e) {
    console.error(`Export failed: ${e.toString()}\n${e.stack}`);
    return { success: false, message: `Gagal mengekspor: ${e.message}` };
  }
}

/**
 * Mengekspor data Jurnal Depo ke file PDF.
 */
function exportJurnalToPdf(journalInfo, data, period) {
  try {
    const reportTitle = journalInfo.reportTitle || "Laporan Jurnal";
    const template = HtmlService.createTemplateFromFile('JurnalDepo_Template.html');
    
    const formatRp = (num) => {
      if (num === 0) return 'Rp 0';
      if (!num) return '';
      return num.toLocaleString('id-ID', { style: 'currency', currency: 'IDR', minimumFractionDigits: 0, maximumFractionDigits: 0 }).replace(/\s/g, '').replace('Rp', 'Rp ');
    };
    const formatRpNegative = (num) => {
        if (num === 0) return 'Rp 0';
        if (!num) return '';
        let formatted = Math.abs(num).toLocaleString('id-ID', { style: 'currency', currency: 'IDR', minimumFractionDigits: 0, maximumFractionDigits: 0 }).replace(/\s/g, '').replace('Rp', 'Rp ');
        return num < 0 ? `-${formatted}` : formatted;
    };
    
    const formatDate = (d) => {
      const day = d.getDate();
      const year = d.getFullYear();
      const monthNames = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
      const monthName = monthNames[d.getMonth()];
      return `${day} ${monthName} ${year}`;
    };

    const transactionsByDate = {};
    data.forEach(tx => {
      const dateKey = tx.tanggal.replace(/\//g, '-');
      if (!transactionsByDate[dateKey]) {
        transactionsByDate[dateKey] = [];
      }
      transactionsByDate[dateKey].push(tx);
    });

    const sortedDates = Object.keys(transactionsByDate).sort((a, b) => {
      const dateA = new Date(a.split(/[\/-]/).reverse().join('-'));
      const dateB = new Date(b.split(/[\/-]/).reverse().join('-'));
      return dateA - dateB;
    });

    let previousDaySaldo = 0;
    const dailyReports = [];

    for (const dateKey of sortedDates) {
      const transactions = transactionsByDate[dateKey];
      const dateParts = dateKey.split(/[\/-]/);
      const sheetDate = new Date(dateParts[2], dateParts[1] - 1, dateParts[0]);
      const nextDayDate = new Date(sheetDate);
      nextDayDate.setDate(sheetDate.getDate() + 1);
      const sheetDateStr = formatDate(sheetDate);
      const nextDayDateStr = formatDate(nextDayDate);
      let grandTotalDebit = 0;
      let grandTotalKredit = 0;
      transactions.forEach(tx => {
        grandTotalDebit += Number(tx.debit) || 0;
        grandTotalKredit += Number(tx.kredit) || 0;
      });
      const lastSaldo = transactions.length > 0 ? transactions[transactions.length - 1].saldo : previousDaySaldo;

      dailyReports.push({
        dynamicDateRange: `${sheetDateStr} - ${nextDayDateStr}`,
        sheetDateStr: sheetDateStr,
        nextDayDateStr: nextDayDateStr,
        reportTitle: reportTitle.toUpperCase(),
        previousDaySaldo: previousDaySaldo,
        previousDaySaldoFormatted: formatRpNegative(previousDaySaldo),
        transactions: transactions.map(tx => ({
            ...tx,
            harga_per_unit_formatted: formatRp(tx.harga_per_unit),
            debit_formatted: formatRp(tx.debit),
            kredit_formatted: formatRp(tx.kredit),
            saldo_formatted: formatRpNegative(tx.saldo)
        })),
        grandTotalDebitFormatted: formatRp(grandTotalDebit),
        grandTotalKreditFormatted: formatRp(grandTotalKredit),
        lastSaldoFormatted: formatRpNegative(lastSaldo)
      });
      previousDaySaldo = lastSaldo;
    }

    template.dailyReports = dailyReports;
    const htmlContent = template.evaluate().getContent();
    const blob = Utilities.newBlob(htmlContent, MimeType.HTML).getAs(MimeType.PDF);
    const fileName = `Laporan Jurnal - ${period}.pdf`;
    const folder = DriveApp.getFolderById(JURNAL_FOLDER_ID); 
    const file = folder.createFile(blob.setName(fileName));

    return { success: true, name: file.getName(), url: file.getUrl() };
  } catch (e) {
    console.error(`Export to PDF failed: ${e.toString()}\n${e.stack}`);
    return { success: false, message: `Gagal mengekspor PDF: ${e.message}` };
  }
}

/**
 * FUNGSI EKSPOR SEMUA JURNAL YANG DIPERBARUI
 */
function exportAllJournalsToSpreadsheet(period, dateRange) {
  try {
    const allJournalsResponse = getJournalList();
    const allJournals = allJournalsResponse.list;

    if (!allJournals || allJournals.length === 0) {
      throw new Error("Tidak ada jurnal yang ditemukan di Master Jurnal.");
    }

    // 1. Kumpulkan semua transaksi dari semua jurnal, dikelompokkan berdasarkan tanggal dan judul laporan
    const allTransactionsByDate = {};
    allJournals.forEach(journalInfo => {
      const dataResult = getJurnalDepoInitialData(journalInfo, dateRange);
      const transactions = dataResult.transactions;
      if (transactions && transactions.length > 0) {
        transactions.forEach(tx => {
          const dateKey = tx.tanggal; // format DD/MM/YYYY
          if (!allTransactionsByDate[dateKey]) {
            allTransactionsByDate[dateKey] = {};
          }
          if (!allTransactionsByDate[dateKey][journalInfo.reportTitle]) {
            allTransactionsByDate[dateKey][journalInfo.reportTitle] = [];
          }
          allTransactionsByDate[dateKey][journalInfo.reportTitle].push(tx);
        });
      }
    });

    const spreadsheet = SpreadsheetApp.create(`Laporan Semua Jurnal - ${period}`);
    const defaultSheet = spreadsheet.getSheetByName('Sheet1');
    
    if (Object.keys(allTransactionsByDate).length === 0) {
        defaultSheet.setName("Laporan Kosong");
        defaultSheet.getRange("A1").setValue("Tidak ada data transaksi yang ditemukan untuk semua jurnal pada periode yang dipilih.");
        return { success: true, name: spreadsheet.getName(), url: spreadsheet.getUrl() };
    }

    const currencyFormat = '"Rp"#,##0;-"Rp"#,##0;"Rp" 0';
    const formatDate = (d) => {
      const day = d.getDate();
      const year = d.getFullYear();
      const monthNames = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
      const monthName = monthNames[d.getMonth()];
      return `${day} ${monthName} ${year}`;
    };

    const sortedDates = Object.keys(allTransactionsByDate).sort((a, b) => {
      const dateA = parseDateFromStringJurnal(a);
      const dateB = parseDateFromStringJurnal(b);
      return dateA - dateB;
    });

    // 2. Buat sheet untuk setiap tanggal
    sortedDates.forEach(dateKey => {
      const dateParts = dateKey.split(/[\/-]/);
      const sheetDate = new Date(parseInt(dateParts[2]), parseInt(dateParts[1]) - 1, parseInt(dateParts[0]));
      const sheetName = formatDate(sheetDate);
      const journalSheet = spreadsheet.insertSheet(sheetName);
      
      journalSheet.setColumnWidth(1, 40); journalSheet.setColumnWidth(2, 250); journalSheet.setColumnWidth(3, 80); journalSheet.setColumnWidth(4, 80); journalSheet.setColumnWidth(5, 120); journalSheet.setColumnWidth(6, 120); journalSheet.setColumnWidth(7, 120); journalSheet.setColumnWidth(8, 140);
      try { journalSheet.setGridLinesVisible(false); } catch (e) {}

      let currentRow = 1;

      journalSheet.getRange(currentRow, 1, 1, 8).merge().setValue("JOURNAL HARIAN")
        .setHorizontalAlignment("center").setFontWeight("bold").setFontSize(14);
      currentRow += 2;

      const nextDayDate = new Date(sheetDate);
      nextDayDate.setDate(sheetDate.getDate() + 1);
      const dynamicDateRange = `${formatDate(sheetDate)} - ${formatDate(nextDayDate)}`;
      journalSheet.getRange(currentRow, 1, 1, 4).merge().setValue(dynamicDateRange)
        .setBackground("#FFD966").setFontWeight("bold").setHorizontalAlignment("center");
      currentRow++;

      const journalsForThisDate = allTransactionsByDate[dateKey];
      
      // 3. Buat tabel untuk setiap jurnal pada tanggal ini
      for (const reportTitle in journalsForThisDate) {
        const transactions = journalsForThisDate[reportTitle];

        journalSheet.getRange(currentRow, 6, 1, 3).merge().setValue(reportTitle.toUpperCase())
          .setBackground("#FFFF00").setFontWeight("bold").setHorizontalAlignment("center");
        currentRow++;

        const headerStyles = { background: "#9BC2E6", fontWeight: "bold", horizontalAlignment: "center", verticalAlignment: "middle" };
        const headerRange = journalSheet.getRange(currentRow, 1, 2, 8);
        headerRange.setValues([ ["No", "Item", "Detail", null, null, "Debit", "Kredit", "Saldo"], [null, null, "Jumlah", "Satuan", "Harga", null, null, null] ]);
        headerRange.setBackground(headerStyles.background).setFontWeight(headerStyles.fontWeight).setHorizontalAlignment(headerStyles.horizontalAlignment).setVerticalAlignment(headerStyles.verticalAlignment);
        journalSheet.getRange(currentRow, 1, 2, 1).merge(); journalSheet.getRange(currentRow, 2, 2, 1).merge(); journalSheet.getRange(currentRow, 3, 1, 3).merge(); journalSheet.getRange(currentRow, 6, 2, 1).merge(); journalSheet.getRange(currentRow, 7, 2, 1).merge(); journalSheet.getRange(currentRow, 8, 2, 1).merge();
        headerRange.setBorder(true, true, true, true, true, true);
        currentRow += 2;

        const transactionStartRow = currentRow;
        transactions.forEach((tx, index) => {
            const rowData = [index + 1, tx.deskripsi, tx.jumlah_unit || '', '', tx.harga_per_unit || '', tx.debit || '', tx.kredit || '', tx.saldo];
            journalSheet.getRange(currentRow, 1, 1, 8).setValues([rowData]);
            journalSheet.getRange(currentRow, 5, 1, 4).setNumberFormat(currencyFormat);
            currentRow++;
        });
        const numTransactionRows = currentRow - transactionStartRow;
        if (numTransactionRows > 0) {
            journalSheet.getRange(transactionStartRow, 1, numTransactionRows, 8).setBorder(true, true, true, true, true, true);
        }
        journalSheet.getRange(currentRow, 1, 1, 8).setBorder(true, true, true, true, true, true);
        currentRow++;

        const grandTotalDebit = transactions.reduce((acc, tx) => acc + (Number(tx.debit) || 0), 0);
        const grandTotalKredit = transactions.reduce((acc, tx) => acc + (Number(tx.kredit) || 0), 0);
        const lastSaldo = transactions.length > 0 ? transactions[transactions.length - 1].saldo : 0;
        
        journalSheet.getRange(currentRow, 1, 1, 5).merge().setValue("GRAND TOTAL").setHorizontalAlignment("center").setFontWeight("bold");
        journalSheet.getRange(currentRow, 6).setValue(grandTotalDebit);
        journalSheet.getRange(currentRow, 7).setValue(grandTotalKredit);
        journalSheet.getRange(currentRow, 8).setValue(lastSaldo);
        journalSheet.getRange(currentRow, 1, 1, 8).setBackground("#9BC2E6").setFontWeight("bold").setNumberFormat(currencyFormat).setBorder(true, true, true, true, true, true);
        currentRow += 2;
      }
      
      const noteRow = currentRow;
      journalSheet.getRange(noteRow, 1).setValue("Note :").setFontWeight("bold");
      journalSheet.getRange(noteRow, 2, 1, 7).merge().setValue(`1. Terhitung dari ${formatDate(sheetDate)} Pukul 08.00 WIB sampai dengan ${formatDate(nextDayDate)} Pukul 08.00 WIB (24h)`).setFontStyle("italic");
    });

    spreadsheet.deleteSheet(defaultSheet);

    const folder = DriveApp.getFolderById(JURNAL_FOLDER_ID);
    const file = DriveApp.getFileById(spreadsheet.getId());
    file.moveTo(folder);

    return { success: true, name: spreadsheet.getName(), url: spreadsheet.getUrl() };
  } catch (e) {
    console.error(`Export All Journals failed: ${e.toString()}\n${e.stack}`);
    return { success: false, message: `Gagal mengekspor semua jurnal: ${e.message}` };
  }
}


function getBukuDepoTransactionsForJurnal(dateRange) {
  const effectiveDateRange = dateRange || {};
  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }
    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheet = ss.getSheetByName(BUKUDEPO_SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${BUKUDEPO_SHEET_NAME}" tidak ditemukan.`);
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() <= 1) {
        return [];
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
    const allTransactions = data.map(row => mapRowToTransactionJurnal(row, headers));
    const transactions = allTransactions.filter(tx => {
      if (!startDate || !endDate) return true;
      const txDate = parseDateFromStringJurnal(tx.tanggal);
      if (!txDate) return false;
      return txDate >= startDate && txDate <= endDate;
    });
    return transactions;
  } catch (e) {
    console.error("Error in getBukuDepoTransactionsForJurnal: " + e.toString());
    throw new Error(`Gagal mengambil data dari Buku Depo: ${e.message}`);
  }
}
