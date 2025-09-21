/**
 * Mengambil semua data dari sheet Driver ADP.
 * @returns {Array<Array<string>>} Array 2D berisi data driver.
 */
function getAdpDriverData() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data driver ADP (membutuhkan "driver_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  return getDriverDataBySheet(SHEET_ADP, 2);
}

/**
 * Mengambil semua data dari sheet Driver Bongkar.
 * @returns {Array<Array<string>>} Array 2D berisi data driver.
 */
function getBongkarDriverData() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data driver Bongkar (membutuhkan "driver_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  return getDriverDataBySheet(SHEET_BONGKAR, 7);
}

/**
 * Fungsi generik untuk mengambil data dari sheet yang ditentukan.
 * @param {string} sheetName Nama sheet yang akan dibaca.
 * @param {number} numColumns Jumlah kolom yang akan diambil.
 * @returns {Array<Array<string>>} Array 2D berisi data.
 */
function getDriverDataBySheet(sheetName, numColumns) {
  try {
    // Cache per sheet untuk mempercepat load
    const cache = CacheService.getScriptCache();
    const cacheKey = `driver_sheet_${sheetName}`;
    const cached = cache.get(cacheKey);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];

    const data = sheet.getRange(2, 1, lastRow - 1, numColumns).getValues();

    const mapped = data.map(row => row.map((cell, colIndex) => {
      if (sheetName === SHEET_BONGKAR && colIndex === 6 && typeof cell === 'number') {
        return cell.toFixed(1).replace('.', ',');
      }
      return String(cell);
    }));
    cache.put(cacheKey, JSON.stringify(mapped), 600); // 10 menit
    return mapped;
  } catch (error) {
    throw new Error(`Terjadi kesalahan saat mengambil data dari sheet: ${sheetName}`);
  }
}

/**
 * Mengambil data driver dan izin pengguna.
 * @param {string} type Tipe driver ('adp' atau 'bongkar').
 * @returns {object} Objek berisi data driver dan izin.
 */
function getDriverDataWithPermissions(type) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    throw new Error("Sesi tidak valid. Silakan login ulang.");
  }

  let data = [];
  if (type === 'adp') {
    // Panggil fungsi yang sudah ada, yang sudah memiliki pengecekan izin 'driver_read'
    data = getAdpDriverData(); 
  } else if (type === 'bongkar') {
    // Panggil fungsi yang sudah ada, yang sudah memiliki pengecekan izin 'driver_read'
    data = getBongkarDriverData();
  } else {
    throw new Error("Tipe driver tidak valid.");
  }

  const permissions = {
    canAdd: isAuthorized(session.role, 'driver_add'),
    canEdit: isAuthorized(session.role, 'driver_edit'),
    canDelete: isAuthorized(session.role, 'driver_delete')
  };

  return { data: data, permissions: permissions };
}


/**
 * Menyimpan data driver ADP (menambah baru atau memperbarui yang sudah ada).
 * @param {object} data Objek berisi data driver {rowIndex, namaDriver, noPolisi}.
 * @returns {object} Objek konfirmasi.
 */
function saveAdpDriverData(data) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  const requiredPermission = data.rowIndex !== "" ? 'driver_edit' : 'driver_add';
  if (!isAuthorized(session.role, requiredPermission)) {
    throw new Error(`Akses ditolak. Anda tidak memiliki izin untuk ${data.rowIndex !== "" ? 'mengedit' : 'menambah'} data driver ADP (membutuhkan "${requiredPermission}").`);
  }
  // --- AKHIR BLOK KEAMANAN ---

  if (!data.namaDriver || !data.noPolisi) {
    throw new Error('Nama driver dan nomor polisi wajib diisi.');
  }
  
  // --- UPDATED: Convert to uppercase before saving ---
  const rowData = [
    data.namaDriver.toUpperCase(), 
    data.noPolisi.toUpperCase()
  ];
  const result = saveDriverDataBySheet(SHEET_ADP, data.rowIndex, rowData);
  // Invalidate sheet cache
  try { CacheService.getScriptCache().remove(`driver_sheet_${SHEET_ADP}`); } catch (e) {}
  return result;
}

/**
 * Menyimpan data driver Bongkar.
 * @param {object} data Objek berisi data driver bongkar.
 * @returns {object} Objek konfirmasi.
 */
function saveBongkarDriverData(data) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  const requiredPermission = data.rowIndex !== "" ? 'driver_edit' : 'driver_add';
  if (!isAuthorized(session.role, requiredPermission)) {
    throw new Error(`Akses ditolak. Anda tidak memiliki izin untuk ${data.rowIndex !== "" ? 'mengedit' : 'menambah'} data driver Bongkar (membutuhkan "${requiredPermission}").`);
  }
  // --- AKHIR BLOK KEAMANAN ---
  if (!data.namaDriver || !data.noPolisi || !data.jenisTruck) {
    throw new Error('Nama, No. Polisi, dan Jenis Truk wajib diisi.');
  }
  
  // Perbaikan di sini: Pastikan nilai numerik diubah ke Number
  // sebelum disimpan ke Google Sheets.
  const rowData = [
    data.namaDriver.toUpperCase(), 
    data.noPolisi.toUpperCase(), 
    data.jenisTruck.toUpperCase(), 
    parseFloat(data.p), // Konversi ke Number
    parseFloat(data.l), // Konversi ke Number
    parseFloat(data.t), // Konversi ke Number
    parseFloat(data.volume) // Konversi ke Number
  ];
  const result = saveDriverDataBySheet(SHEET_BONGKAR, data.rowIndex, rowData);
  try { CacheService.getScriptCache().remove(`driver_sheet_${SHEET_BONGKAR}`); } catch (e) {}
  return result;
}

/**
 * Fungsi generik untuk menyimpan data ke sheet yang ditentukan.
 * @param {string} sheetName Nama sheet tujuan.
 * @param {string|number} rowIndex Indeks baris untuk diedit (kosong jika menambah baru).
 * @param {Array<any>} rowData Array data yang akan ditulis.
 * @returns {object} Objek konfirmasi.
 */
function saveDriverDataBySheet(sheetName, rowIndex, rowData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
    }

    if (rowIndex !== "") {
      const rowToUpdate = parseInt(rowIndex, 10) + 2;
      sheet.getRange(rowToUpdate, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }
    // Invalidate cache untuk sheet terkait
    try { CacheService.getScriptCache().remove(`driver_sheet_${sheetName}`); } catch (e) {}
    return { success: true, message: 'Data berhasil disimpan.' };
  } catch (error) {
    throw new Error(`Gagal menyimpan data ke sheet: ${sheetName}.`);
  }
}

/**
 * Menghapus data driver ADP.
 * @param {number} rowIndex Indeks baris yang akan dihapus (0-based).
 * @returns {object} Objek konfirmasi.
 */
function deleteAdpDriverData(rowIndex) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus data driver ADP (membutuhkan "driver_delete").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  return deleteDriverDataBySheet(SHEET_ADP, rowIndex);
}

/**
 * Menghapus data driver Bongkar.
 * @param {number} rowIndex Indeks baris yang akan dihapus (0-based).
 * @returns {object} Objek konfirmasi.
 */
function deleteBongkarDriverData(rowIndex) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus data driver Bongkar (membutuhkan "driver_delete").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  return deleteDriverDataBySheet(SHEET_BONGKAR, rowIndex);
}

/**
 * Fungsi generik untuk menghapus baris dari sheet.
 * @param {string} sheetName Nama sheet.
 * @param {number} rowIndex Indeks baris (0-based).
 * @returns {object} Objek konfirmasi.
 */
function deleteDriverDataBySheet(sheetName, rowIndex) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
    }
    
    const rowToDelete = parseInt(rowIndex, 10) + 2;
    sheet.deleteRow(rowToDelete);
    // Invalidate cache untuk sheet terkait
    try { CacheService.getScriptCache().remove(`driver_sheet_${sheetName}`); } catch (e) {}
    return { success: true, message: 'Data berhasil dihapus.' };
  } catch (error) {
    throw new Error(`Gagal menghapus data dari sheet: ${sheetName}.`);
  }
}

/**
 * Driver per Proyek (Dinamis)
 * Satu sumber data: Driver_<ProjectKey>
 */

// Daftar proyek untuk Driver: gunakan daftar dari Penjualan agar konsisten
function driver_listProjects() {
  try {
    if (typeof sales_listProjects === 'function') {
      return sales_listProjects();
    }
    // Fallback minimal jika fungsi tidak tersedia
    return ['PT_ADP_YOGYAKARTA'];
  } catch (e) {
    return ['PT_ADP_YOGYAKARTA'];
  }
}

// Ambil data driver berdasarkan proyek
function driver_getByProject(project) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data driver (membutuhkan "driver_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const key = (typeof normalizeProject_ === 'function') ? normalizeProject_(project || 'PT_ADP_YOGYAKARTA') : String(project || 'PT_ADP_YOGYAKARTA').replace(/\s+/g,'_');
  const cache = CacheService.getScriptCache();
  const cacheKey = `driver_project_${key}`;
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const sheet = ss.getSheetByName('Driver_' + key);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const rows = values.map((row, idx) => ({ rowIndex: idx, nama: row[0] || '', noPol: row[1] || '' }));
  cache.put(cacheKey, JSON.stringify(rows), 600); // 10 menit
  return rows;
}

// Simpan (tambah/ubah) driver untuk proyek tertentu
function driver_saveByProject(project, data) {
  const session = getActiveUserSession();
  const isEdit = !(data.rowIndex === '' || data.rowIndex === null || typeof data.rowIndex === 'undefined');
  const requiredPermission = isEdit ? 'driver_edit' : 'driver_add';
  if (!isAuthorized(session.role, requiredPermission)) {
    throw new Error(`Akses ditolak. Anda tidak memiliki izin untuk ${isEdit ? 'mengedit' : 'menambah'} data driver (membutuhkan "${requiredPermission}").`);
  }
  const nama = String(data.namaDriver || '').trim();
  const noPol = String(data.noPolisi || '').trim();
  if (!nama || !noPol) throw new Error('Nama driver dan nomor polisi wajib diisi.');

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const key = (typeof normalizeProject_ === 'function') ? normalizeProject_(project || 'PT_ADP_YOGYAKARTA') : String(project || 'PT_ADP_YOGYAKARTA').replace(/\s+/g,'_');
  const sheetName = 'Driver_' + key;
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1,1).setValue('Nama');
    sheet.getRange(1,2).setValue('NoPol');
  }
  const rowData = [nama.toUpperCase(), noPol.toUpperCase()];
  if (isEdit) {
    const rowToUpdate = parseInt(data.rowIndex, 10) + 2;
    sheet.getRange(rowToUpdate, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
  try { CacheService.getScriptCache().remove(`driver_project_${key}`); } catch (e) {}
  return { success: true };
}

// Hapus driver untuk proyek tertentu
function driver_deleteByProject(project, rowIndex) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus data driver (membutuhkan "driver_delete").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const key = (typeof normalizeProject_ === 'function') ? normalizeProject_(project || 'PT_ADP_YOGYAKARTA') : String(project || 'PT_ADP_YOGYAKARTA').replace(/\s+/g,'_');
  const sheet = ss.getSheetByName('Driver_' + key);
  if (!sheet) return { success: true };
  const idx = parseInt(rowIndex, 10);
  if (!isFinite(idx) || idx < 0) throw new Error('Row index tidak valid.');
  const rowToDelete = idx + 2;
  if (rowToDelete <= sheet.getLastRow()) sheet.deleteRow(rowToDelete);
  try { CacheService.getScriptCache().remove(`driver_project_${key}`); } catch (e) {}
  return { success: true };
}

/**
 * Memeriksa duplikasi data driver sebelum menyimpan.
 * @param {string} namaDriver Nama driver.
 * @param {string} noPolisi Nomor polisi.
 * @param {string} driverType Tipe driver ('adp' atau 'bongkar').
 * @param {string|number} rowIndex Indeks baris yang sedang diedit.
 * @returns {boolean} True jika duplikat ditemukan.
 */
function checkDuplicateDriver(namaDriver, noPolisi, driverType, rowIndex) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) { // Membutuhkan izin baca untuk memeriksa duplikasi
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk memeriksa duplikasi data driver (membutuhkan "driver_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---

  const sheetName = (driverType === 'adp') ? SHEET_ADP : SHEET_BONGKAR;
  const data = getDriverDataBySheet(sheetName, 2);

  const searchNama = namaDriver.trim().toLowerCase();
  const searchNoPol = noPolisi.trim().toLowerCase();

  return data.some((row, index) => {
    if (rowIndex !== "" && index === parseInt(rowIndex, 10)) {
      return false;
    }
    const existingNama = (row[0] || '').toString().trim().toLowerCase();
    const existingNoPol = (row[1] || '').toString().trim().toLowerCase();
    
    return existingNama === searchNama && existingNoPol === searchNoPol;
  });
}
