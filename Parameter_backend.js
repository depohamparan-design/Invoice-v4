/**
 * ===================================================================
 * FUNGSI-FUNGSI BACKEND UNTUK HALAMAN PENGATURAN PARAMETER
 * Lokasi: Tambahkan/Perbarui kode ini di file 'Kode.gs' Anda.
 * ===================================================================
 */

// Objek untuk memetakan nama tampilan tab ke nama sheet yang sebenarnya.
const PARAMETER_SHEETS = {
  'HargaJual': 'Harga_Jual',
  'HargaDO': 'Harga_DO',
  'HargaBeli': 'Harga_Beli',
  'MelPenjualan': 'Mel_Penjualan',
  'MelPembelian': 'Mel_Pembelian',
  'TujuanPengiriman': 'Tujuan_Pengiriman',
  'KategoriBuku': 'Kategori_Buku'
};

/**
 * Mengambil semua data dari sheet parameter yang ditentukan beserta izin pengguna.
 * @param {string} sheetIdentifier - Kunci dari objek PARAMETER_SHEETS (misalnya, 'HargaJual').
 * @returns {Object} Objek yang berisi data dan izin (permissions).
 */
function getParameterData(sheetIdentifier, projectName) {
  try {
    const session = getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      throw new Error("Sesi tidak valid. Silakan login ulang.");
    }

    // Tentukan nama sheet dinamis bila perlu (HargaJual/TujuanPengiriman per proyek)
    let sheetName = PARAMETER_SHEETS[sheetIdentifier];
    if (sheetIdentifier === 'HargaJual' || sheetIdentifier === 'TujuanPengiriman') {
      const key = normalizeProjectForParam_(projectName);
      if (key) {
        sheetName = (sheetIdentifier === 'HargaJual') ? ('Harga_Jual_' + key) : ('Tujuan_' + key);
      }
    }
    if (!sheetName) throw new Error("Identifier sheet tidak valid: " + sheetIdentifier);
    
    // === PERUBAHAN ===
    // Membuka spreadsheet yang benar berdasarkan identifier tab.
    let ss;
    if (sheetIdentifier === 'KategoriBuku') {
      ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    } else {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    }
    // === AKHIR PERUBAHAN ===
    
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      throw new Error(`Sheet dengan nama '${sheetName}' tidak ditemukan di spreadsheet yang sesuai.`);
    }

    const dataRange = sheet.getDataRange();
    const values = dataRange.getValues();
    
    let dataList = [];
    if (values.length >= 2) {
      const headers = values[0].map(h => h.toString().trim());
      dataList = values.slice(1).map((row, index) => {
        let obj = { rowIndex: index + 2 };
        headers.forEach((header, i) => {
          const key = header.replace(/\s+/g, '');
          obj[key] = row[i];
        });
        return obj;
      });

      // Normalisasi field agar cocok dengan frontend Parameter.html
      if (sheetIdentifier === 'HargaJual') {
        const projectLabel = resolveProjectLabel_(projectName);
        const marginMap = getMarginMapForProject_(projectLabel);
        dataList.forEach(it => {
          if (it.Aitem == null && it.JenisPasir != null) it.Aitem = it.JenisPasir;
          const jenisKey = normalizeJenisForMargin_(it.Aitem || it.JenisPasir || '');
          if (jenisKey && Object.prototype.hasOwnProperty.call(marginMap, jenisKey)) {
            it.Margin = marginMap[jenisKey];
          } else {
            it.Margin = '';
          }
        });
      } else if (sheetIdentifier === 'TujuanPengiriman') {
        dataList.forEach(it => {
          if (it.TUJUANPENGIRIMAN == null && it.Tujuan != null) it.TUJUANPENGIRIMAN = it.Tujuan;
        });
      }
    }

    // Mengambil data izin berdasarkan peran pengguna
    const permissions = {
        canCreate: isAuthorized(session.role, 'parameter_create'),
        canEdit: isAuthorized(session.role, 'parameter_edit'),
        canDelete: isAuthorized(session.role, 'parameter_delete')
    };
    return { data: dataList, permissions: permissions };

  } catch (e) {
    console.error(`Error di getParameterData untuk ${sheetIdentifier}: ${e.message}`);
    // Melempar error kembali agar bisa ditangkap oleh .withFailureHandler di client-side
    throw new Error(`Gagal mengambil data: ${e.message}`);
  }
}

/**
 * Menambah data baru ke sheet parameter.
 * @param {string} sheetIdentifier - Kunci dari objek PARAMETER_SHEETS.
 * @param {Object} dataObject - Objek data yang akan ditambahkan.
 * @returns {Object} Objek yang berisi status sukses dan data yang baru ditambahkan.
 */
function addParameterData(sheetIdentifier, dataObject, projectName) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'parameter_create')) {
    throw new Error("Anda tidak memiliki izin untuk menambah data.");
  }

  try {
    let sheetName = PARAMETER_SHEETS[sheetIdentifier];
    if (sheetIdentifier === 'HargaJual' || sheetIdentifier === 'TujuanPengiriman') {
      const key = normalizeProjectForParam_(projectName);
      if (key) sheetName = (sheetIdentifier === 'HargaJual') ? ('Harga_Jual_' + key) : ('Tujuan_' + key);
    }
    if (!sheetName) throw new Error("Identifier sheet tidak valid.");
    let marginValue = null;
    let originalJenis = '';
    if (sheetIdentifier === 'HargaJual') {
      marginValue = parseMarginValue_(dataObject && dataObject.Margin);
      originalJenis = (dataObject && dataObject._originalAitem) ? String(dataObject._originalAitem).trim() : '';
      if (dataObject) { delete dataObject.Margin; delete dataObject._originalAitem; }
    }

    // === PERUBAHAN ===
    let ss;
    if (sheetIdentifier === 'KategoriBuku') {
      ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    } else {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    }
    // === AKHIR PERUBAHAN ===

    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      // Buat sheet jika belum ada untuk proyek tersebut
      sheet = ss.insertSheet(sheetName);
      if (sheetIdentifier === 'HargaJual') {
        sheet.getRange(1,1).setValue('Aitem');
        sheet.getRange(1,2).setValue('Harga');
      } else if (sheetIdentifier === 'TujuanPengiriman') {
        // Samakan header dengan yang diharapkan frontend (tanpa spasi & uppercase)
        sheet.getRange(1,1).setValue('TUJUANPENGIRIMAN');
      }
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    // Penyesuaian key untuk kompatibilitas sheet dinamis Penjualan
    const dataToWrite = Object.assign({}, dataObject);
    const headerKeys = headers.map(h => String(h).replace(/\s+/g, ''));
    if (sheetIdentifier === 'HargaJual') {
      const idxJenis = headerKeys.indexOf('JenisPasir');
      if (idxJenis !== -1 && dataToWrite.Aitem && !dataToWrite.JenisPasir) {
        dataToWrite.JenisPasir = dataToWrite.Aitem;
      }
    } else if (sheetIdentifier === 'TujuanPengiriman') {
      const idxTujuan = headerKeys.indexOf('Tujuan');
      if (idxTujuan !== -1 && dataToWrite.TUJUANPENGIRIMAN && !dataToWrite.Tujuan) {
        dataToWrite.Tujuan = dataToWrite.TUJUANPENGIRIMAN;
      }
    }
    const newRow = headers.map(header => {
      const key = header.replace(/\s+/g, '');
      return dataToWrite[key] || "";
    });
    sheet.appendRow(newRow);

    if (sheetIdentifier === 'HargaJual') {
      const projectLabel = resolveProjectLabel_(projectName);
      const jenisLabel = dataObject && (dataObject.Aitem || dataObject.JenisPasir) ? String(dataObject.Aitem || dataObject.JenisPasir).trim() : '';
      if (jenisLabel) {
        upsertProjectMargin_(projectLabel, jenisLabel, marginValue, originalJenis || jenisLabel);
      }
      if (dataObject) dataObject.Margin = marginValue != null ? marginValue : '';
    }


    // Hapus cache harga agar perubahan segera terbaca di Pembelian
    try {
      if (sheetIdentifier === 'HargaBeli' || sheetIdentifier === 'HargaDO' || sheetIdentifier === 'HargaJual') {
        if (typeof clearCache === 'function') clearCache();
        const cache = CacheService.getScriptCache();
        cache.remove('hargaBeliData');
        cache.remove('hargaBeliData:v2');
        cache.remove('hargaDOData');
        cache.remove('hargaDOData:v2');
      }
    } catch (e) {}
    
    const newRowIndex = sheet.getLastRow();
    dataObject.rowIndex = newRowIndex;
    return { success: true, newData: dataObject };
  } catch (e) {
    console.error(`Error di addParameterData: ${e.message}`);
    throw new Error(`Gagal menambahkan data: ${e.message}`);
  }
}

/**
 * Memperbarui data yang ada di sheet parameter pada baris tertentu.
 * @param {string} sheetIdentifier - Kunci dari objek PARAMETER_SHEETS.
 * @param {number} rowIndex - Nomor baris yang akan diperbarui.
 * @param {Object} dataObject - Objek data baru.
 * @returns {Object} Objek yang berisi status sukses.
 */
function updateParameterData(sheetIdentifier, rowIndex, dataObject, projectName) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'parameter_edit')) {
    throw new Error("Anda tidak memiliki izin untuk mengubah data.");
  }

  try {
    let sheetName = PARAMETER_SHEETS[sheetIdentifier];
    if (sheetIdentifier === 'HargaJual' || sheetIdentifier === 'TujuanPengiriman') {
      const key = normalizeProjectForParam_(projectName);
      if (key) sheetName = (sheetIdentifier === 'HargaJual') ? ('Harga_Jual_' + key) : ('Tujuan_' + key);
    }
    if (!sheetName) throw new Error("Identifier sheet tidak valid.");
    let marginValue = null;
    let originalJenis = '';
    if (sheetIdentifier === 'HargaJual') {
      marginValue = parseMarginValue_(dataObject && dataObject.Margin);
      originalJenis = (dataObject && dataObject._originalAitem) ? String(dataObject._originalAitem).trim() : '';
      if (dataObject) { delete dataObject.Margin; delete dataObject._originalAitem; }
    }

    
    // === PERUBAHAN ===
    let ss;
    if (sheetIdentifier === 'KategoriBuku') {
      ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    } else {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    }
    // === AKHIR PERUBAHAN ===
    
    const sheet = ss.getSheetByName(sheetName);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const headerKeys = headers.map(h => String(h).replace(/\s+/g, ''));
    const dataToWrite = Object.assign({}, dataObject);
    if (sheetIdentifier === 'HargaJual') {
      const idxJenis = headerKeys.indexOf('JenisPasir');
      if (idxJenis !== -1 && dataToWrite.Aitem && !dataToWrite.JenisPasir) {
        dataToWrite.JenisPasir = dataToWrite.Aitem;
      }
    } else if (sheetIdentifier === 'TujuanPengiriman') {
      const idxTujuan = headerKeys.indexOf('Tujuan');
      if (idxTujuan !== -1 && dataToWrite.TUJUANPENGIRIMAN && !dataToWrite.Tujuan) {
        dataToWrite.Tujuan = dataToWrite.TUJUANPENGIRIMAN;
      }
    }
    const newRowValues = headers.map(header => {
      const key = header.replace(/\s+/g, '');
      return dataToWrite[key] !== undefined ? dataToWrite[key] : "";
    });
    sheet.getRange(rowIndex, 1, 1, newRowValues.length).setValues([newRowValues]);

    if (sheetIdentifier === 'HargaJual') {
      const projectLabel = resolveProjectLabel_(projectName);
      const jenisLabel = dataObject && (dataObject.Aitem || dataObject.JenisPasir) ? String(dataObject.Aitem || dataObject.JenisPasir).trim() : '';
      if (jenisLabel) {
        upsertProjectMargin_(projectLabel, jenisLabel, marginValue, originalJenis || jenisLabel);
      }
      if (dataObject) dataObject.Margin = marginValue != null ? marginValue : '';
    }


    // Hapus cache harga agar perubahan segera terbaca di Pembelian
    try {
      if (sheetIdentifier === 'HargaBeli' || sheetIdentifier === 'HargaDO' || sheetIdentifier === 'HargaJual') {
        if (typeof clearCache === 'function') clearCache();
        const cache = CacheService.getScriptCache();
        cache.remove('hargaBeliData');
        cache.remove('hargaBeliData:v2');
        cache.remove('hargaDOData');
        cache.remove('hargaDOData:v2');
        if (sheetIdentifier === 'HargaJual') { const key = normalizeProjectForParam_(projectName); cache.remove('hargaJualData_' + key); }
      }
    } catch (e) {}
    return { success: true, updatedData: dataObject };
  } catch (e) {
    console.error(`Error di updateParameterData: ${e.message}`);
    throw new Error(`Gagal memperbarui data: ${e.message}`);
  }
}

/**
 * Menghapus baris dari sheet parameter.
 * @param {string} sheetIdentifier - Kunci dari objek PARAMETER_SHEETS.
 * @param {number} rowIndex - Nomor baris yang akan dihapus.
 * @returns {Object} Objek yang berisi status sukses.
 */
function deleteParameterData(sheetIdentifier, rowIndex, projectName) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'parameter_delete')) {
    throw new Error("Anda tidak memiliki izin untuk menghapus data.");
  }
  
  try {
    let sheetName = PARAMETER_SHEETS[sheetIdentifier];
    if (sheetIdentifier === 'HargaJual' || sheetIdentifier === 'TujuanPengiriman') {
      const key = normalizeProjectForParam_(projectName);
      if (key) sheetName = (sheetIdentifier === 'HargaJual') ? ('Harga_Jual_' + key) : ('Tujuan_' + key);
    }
    if (!sheetName) throw new Error("Identifier sheet tidak valid.");

    // === PERUBAHAN ===
    let ss;
    if (sheetIdentifier === 'KategoriBuku') {
      ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    } else {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    }
    // === AKHIR PERUBAHAN ===

    const sheet = ss.getSheetByName(sheetName);
    const rowNum = parseInt(rowIndex, 10);
    let deletedJenis = '';
    if (sheetIdentifier === 'HargaJual' && !isNaN(rowNum) && rowNum >= 2) {
      deletedJenis = sheet.getRange(rowNum, 1).getValue();
    }
    sheet.deleteRow(rowNum);
    if (sheetIdentifier === 'HargaJual' && deletedJenis) {
      const projectLabel = resolveProjectLabel_(projectName);
      removeProjectMargin_(projectLabel, deletedJenis);
    }

    // Hapus cache harga agar perubahan segera terbaca di Pembelian
    try {
      if (sheetIdentifier === 'HargaBeli' || sheetIdentifier === 'HargaDO' || sheetIdentifier === 'HargaJual') {
        if (typeof clearCache === 'function') clearCache();
        const cache = CacheService.getScriptCache();
        cache.remove('hargaBeliData');
        cache.remove('hargaBeliData:v2');
        cache.remove('hargaDOData');
        cache.remove('hargaDOData:v2');
        if (sheetIdentifier === 'HargaJual') { const key = normalizeProjectForParam_(projectName); cache.remove('hargaJualData_' + key); }
      }
    } catch (e) {}

    return { success: true, deletedRow: rowIndex };
  } catch (e) {
    console.error(`Error di deleteParameterData: ${e.message}`);
    throw new Error(`Gagal menghapus data: ${e.message}`);
  }
}

function resolveProjectLabel_(projectName) {
  const label = (projectName && String(projectName).trim()) || 'PT_ADP_YOGYAKARTA';
  return label || 'PT_ADP_YOGYAKARTA';
}

function parseMarginValue_(raw) {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'string') {
    const cleaned = raw.trim();
    if (!cleaned) return null;
    const digits = cleaned.replace(/[^0-9-]/g, '');
    if (!digits) return null;
    const num = Number(digits);
    if (!isFinite(num) || isNaN(num)) return null;
    return Math.round(Math.abs(num));
  }
  const num = Number(raw);
  if (!isFinite(num) || isNaN(num)) return null;
  return Math.round(Math.abs(num));
}

function normalizeJenisForMargin_(jenis) {
  if (!jenis) return '';
  if (typeof _lrNormalizeSandType === 'function') {
    try { return String(_lrNormalizeSandType(jenis) || '').trim().toLowerCase(); } catch (e) {}
  }
  return String(jenis || '').trim().toLowerCase();
}

function getMarginMapForProject_(projectName) {
  const map = {};
  const label = resolveProjectLabel_(projectName);
  const projKey = label.toLowerCase();
  const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return map;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return map;
    const data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    data.forEach(row => {
      const proj = String(row[0] || '').trim();
      const jenis = String(row[1] || '').trim();
      if (!proj || !jenis) return;
      if (proj.toLowerCase() !== projKey) return;
      const marginVal = parseMarginValue_(row[2]);
      const key = normalizeJenisForMargin_(jenis);
      if (key) map[key] = marginVal != null ? marginVal : 0;
    });
  } catch (e) {}
  return map;
}

function ensureMarginSheet_(ss) {
  const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, 3).setValues([[ 'Project', 'Jenis', 'Margin' ]]);
  } else if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, 3).setValues([[ 'Project', 'Jenis', 'Margin' ]]);
  } else {
    const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 3)).getValues()[0];
    if (String(headers[0] || '').trim().toLowerCase() !== 'project') sheet.getRange(1,1).setValue('Project');
    if (String(headers[1] || '').trim().toLowerCase() !== 'jenis') sheet.getRange(1,2).setValue('Jenis');
    if (String(headers[2] || '').trim().toLowerCase() !== 'margin') sheet.getRange(1,3).setValue('Margin');
  }
  return sheet;
}

function ensureMarginHistorySheet_() {
  const sheetName = (typeof SHEET_MARGIN_HISTORY !== 'undefined') ? SHEET_MARGIN_HISTORY : 'Margin_Proyek_History';
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, 4).setValues([[ 'Project', 'Jenis', 'Tanggal Efektif', 'Margin' ]]);
  } else if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, 4).setValues([[ 'Project', 'Jenis', 'Tanggal Efektif', 'Margin' ]]);
  } else {
    const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 4)).getValues()[0];
    if (String(headers[0] || '').trim().toLowerCase() !== 'project') sheet.getRange(1,1).setValue('Project');
    if (String(headers[1] || '').trim().toLowerCase() !== 'jenis') sheet.getRange(1,2).setValue('Jenis');
    const tanggalHeader = (headers[2] || '').toString().trim().toLowerCase();
    if (tanggalHeader !== 'tanggal efektif' && tanggalHeader !== 'tanggal' && tanggalHeader !== 'mulai') {
      sheet.getRange(1,3).setValue('Tanggal Efektif');
    }
    if (String(headers[3] || '').trim().toLowerCase() !== 'margin') sheet.getRange(1,4).setValue('Margin');
  }
  return sheet;
}
function upsertProjectMargin_(projectName, jenis, marginValue, previousJenis) {
  const projectLabel = resolveProjectLabel_(projectName);
  const jenisLabel = (jenis && String(jenis).trim()) || '';
  if (!projectLabel || !jenisLabel) {
    clearMarginCache_();
    return;
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ensureMarginSheet_(ss);
  const lastRow = sheet.getLastRow();
  const data = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 3).getValues() : [];
  const projKey = projectLabel.toLowerCase();
  const targetKey = normalizeJenisForMargin_(jenisLabel);
  const prevKey = previousJenis ? normalizeJenisForMargin_(previousJenis) : targetKey;
  const result = [];
  let updated = false;
  data.forEach(row => {
    const rowProject = String(row[0] || '').trim();
    const rowJenis = String(row[1] || '').trim();
    if (!rowProject || !rowJenis) return;
    const rowProjKey = rowProject.toLowerCase();
    const rowJenisKey = normalizeJenisForMargin_(rowJenis);
    if (rowProjKey === projKey && (rowJenisKey === prevKey || rowJenisKey === targetKey)) {
      if (rowJenisKey === targetKey && marginValue !== null && !updated) {
        result.push([projectLabel, jenisLabel, marginValue]);
        updated = true;
      } else if (rowJenisKey === prevKey && targetKey !== prevKey) {
        // skip old entry on rename
      } else if (marginValue !== null && !updated) {
        result.push([projectLabel, jenisLabel, marginValue]);
        updated = true;
      }
    } else {
      result.push([rowProject, rowJenis, row[2]]);
    }
  });
  if (marginValue !== null && !updated) {
    result.push([projectLabel, jenisLabel, marginValue]);
  }
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 3).clearContent();
  if (result.length) sheet.getRange(2, 1, result.length, 3).setValues(result);
  clearMarginCache_();
}

function removeProjectMargin_(projectName, jenis) {
  if (!jenis) return;
  upsertProjectMargin_(projectName, jenis, null, jenis);
}

function clearMarginCache_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('lr_margin_cfg_v2');
    cache.remove('lr_margin_cfg');
  } catch (e) {}
}

// Helper: normalisasi nama proyek agar cocok dengan pola sheet Penjualan
function normalizeProjectForParam_(projectName) {
  if (!projectName) return '';
  const norm = String(projectName).trim().replace(/\s+/g, '_').replace(/[^A-Za-z0-9_]/g, '');
  return norm;
}


function formatDateISO_(date) {
  if (!(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function parameter_getMarginHistory(projectName) {
  const session = getActiveUserSession();
  if (!session || !isAuthorized(session.role, 'parameter_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data margin history (membutuhkan "parameter_read").');
  }
  const permissions = {
    canCreate: isAuthorized(session.role, 'parameter_create'),
    canEdit: isAuthorized(session.role, 'parameter_edit'),
    canDelete: isAuthorized(session.role, 'parameter_delete')
  };
  const sheet = ensureMarginHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { success: true, rows: [], permissions: permissions };
  }
  const lastCol = Math.max(sheet.getLastColumn(), 4);
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const filter = projectName ? String(projectName).trim().toLowerCase() : '';
  const rows = [];
  values.forEach((row, idx) => {
    const project = String(row[0] || '').trim();
    if (!project) return;
    if (filter && project.toLowerCase() !== filter) return;
    const jenis = String(row[1] || '').trim();
    const effectiveDate = margin_coerceDateValue(row[2]);
    const marginValue = margin_coerceNumber(row[3]);
    rows.push({
      rowIndex: idx + 2,
      project: project,
      jenis: jenis,
      tanggalEfektif: effectiveDate ? formatDateISO_(effectiveDate) : '',
      margin: marginValue !== null ? Math.round(marginValue) : 0
    });
  });
  return { success: true, rows: rows, permissions: permissions };
}

function parameter_addMarginHistory(entry) {
  const session = getActiveUserSession();
  if (!session || !isAuthorized(session.role, 'parameter_create')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menambah history margin (membutuhkan "parameter_create").');
  }
  const projectLabel = resolveProjectLabel_(entry && entry.project);
  const jenisLabel = entry && entry.jenis ? String(entry.jenis).trim() : '';
  if (!projectLabel || !jenisLabel) {
    return { success: false, message: 'Project dan jenis wajib diisi.' };
  }
  const effectiveDate = margin_coerceDateValue(entry && (entry.tanggalEfektif || entry.tanggal));
  if (!effectiveDate) {
    return { success: false, message: 'Tanggal efektif tidak valid.' };
  }
  const marginValueRaw = margin_coerceNumber(entry && (entry.margin != null ? entry.margin : entry.marginPerUnit));
  if (marginValueRaw === null) {
    return { success: false, message: 'Margin tidak valid.' };
  }
  const marginValue = Math.round(marginValueRaw);
  const sheet = ensureMarginHistorySheet_();
  sheet.appendRow([projectLabel, jenisLabel, effectiveDate, marginValue]);
  try { if (typeof margin_clearCache === 'function') margin_clearCache(); } catch (err) {}
  const rowIndex = sheet.getLastRow();
  return { success: true, rowIndex: rowIndex, entry: { project: projectLabel, jenis: jenisLabel, tanggalEfektif: formatDateISO_(effectiveDate), margin: marginValue } };
}

function parameter_updateMarginHistory(rowIndex, entry) {
  const session = getActiveUserSession();
  if (!session || !isAuthorized(session.role, 'parameter_edit')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mengedit history margin (membutuhkan "parameter_edit").');
  }
  const idx = parseInt(rowIndex, 10);
  if (!idx || idx < 2) {
    return { success: false, message: 'Row index tidak valid.' };
  }
  const sheet = ensureMarginHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (idx > lastRow) {
    return { success: false, message: 'Row index di luar jangkauan.' };
  }
  const projectLabel = resolveProjectLabel_(entry && entry.project);
  const jenisLabel = entry && entry.jenis ? String(entry.jenis).trim() : '';
  if (!projectLabel || !jenisLabel) {
    return { success: false, message: 'Project dan jenis wajib diisi.' };
  }
  const effectiveDate = margin_coerceDateValue(entry && (entry.tanggalEfektif || entry.tanggal));
  if (!effectiveDate) {
    return { success: false, message: 'Tanggal efektif tidak valid.' };
  }
  const marginValueRaw = margin_coerceNumber(entry && (entry.margin != null ? entry.margin : entry.marginPerUnit));
  if (marginValueRaw === null) {
    return { success: false, message: 'Margin tidak valid.' };
  }
  const marginValue = Math.round(marginValueRaw);
  sheet.getRange(idx, 1, 1, 4).setValues([[ projectLabel, jenisLabel, effectiveDate, marginValue ]]);
  try { if (typeof margin_clearCache === 'function') margin_clearCache(); } catch (err) {}
  return { success: true, entry: { project: projectLabel, jenis: jenisLabel, tanggalEfektif: formatDateISO_(effectiveDate), margin: marginValue } };
}

function parameter_deleteMarginHistory(rowIndex) {
  const session = getActiveUserSession();
  if (!session || !isAuthorized(session.role, 'parameter_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus history margin (membutuhkan "parameter_delete").');
  }
  const idx = parseInt(rowIndex, 10);
  if (!idx || idx < 2) {
    return { success: false, message: 'Row index tidak valid.' };
  }
  const sheet = ensureMarginHistorySheet_();
  const lastRow = sheet.getLastRow();
  if (idx > lastRow) {
    return { success: false, message: 'Row index di luar jangkauan.' };
  }
  sheet.deleteRow(idx);
  try { if (typeof margin_clearCache === 'function') margin_clearCache(); } catch (err) {}
  return { success: true };
}
