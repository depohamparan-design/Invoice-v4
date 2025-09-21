/**
 * Fungsi pembantu untuk mendapatkan objek Sheet.
 * @private
 */
function userManagement_getSheetByName_(name) {
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) {
      throw new Error(`Sheet dengan nama "${name}" tidak dapat ditemukan.`);
    }
    return sheet;
  } catch (e) {
    throw new Error(`Gagal mengakses Spreadsheet. Detail: ${e.message}`);
  }
}

/**
 * [READ] Mengambil semua data pengguna dalam format array of objects.
 */
function userManagement_getUsers() {
  try {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'userManagement_read')) {
      return { error: 'Akses ditolak. Anda tidak memiliki izin untuk melihat data pengguna.' };
    }

    // Cache daftar users untuk menurunkan latensi listing
    const cache = CacheService.getScriptCache();
    const cached = cache.get('users_list');
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }

    const sheet = userManagement_getSheetByName_(SHEET_USERS);
    const values = sheet.getDataRange().getValues();

    if (values.length <= 1) return [];

    // [PERBAIKAN] Pastikan header di-trim untuk menghindari masalah spasi
    const headers = values.shift().map(h => h.toString().trim());
    const userObjects = values.map(row => {
      const user = {};
      headers.forEach((header, index) => {
        const cell = row[index];
        if (cell instanceof Date) {
          user[header] = Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
        } else {
          user[header] = cell === null || cell === undefined ? "" : cell.toString();
        }
      });
      return user;
    });
    cache.put('users_list', JSON.stringify(userObjects), 300);
    return userObjects;
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}

/**
 * [BARU] Mengubah status aktif/non-aktif pengguna.
 * @param {string} userId ID pengguna yang akan diubah statusnya.
 * @param {boolean} newStatus Status baru (true untuk aktif, false untuk non-aktif).
 * @returns {object} Objek status keberhasilan atau kegagalan.
 */
function userManagement_toggleUserStatus(userId, newStatus) {
  try {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'userManagement_update')) {
       return { error: 'Akses ditolak. Anda tidak punya izin untuk mengubah status pengguna.' };
    }

    const sheet = userManagement_getSheetByName_(SHEET_USERS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const userIdColIndex = headers.indexOf('UserID');
    const isActiveColIndex = headers.indexOf('IsActive');

    if (userIdColIndex === -1 || isActiveColIndex === -1) {
      throw new Error("Kolom 'UserID' atau 'IsActive' tidak ditemukan.");
    }

    const rowIndexToUpdate = data.findIndex((row, index) => index > 0 && row[userIdColIndex] === userId);

    if (rowIndexToUpdate > 0) {
      // [PERBAIKAN] Menggunakan rowIndexToUpdate yang benar
      sheet.getRange(rowIndexToUpdate + 1, isActiveColIndex + 1).setValue(newStatus);
      try { CacheService.getScriptCache().remove('users_list'); } catch (e) {}
      return { status: 'success', message: 'Status pengguna berhasil diubah.' };
    } else {
      throw new Error(`Pengguna dengan UserID "${userId}" tidak ditemukan.`);
    }
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}

/**
 * Fungsi pembantu untuk mendapatkan UserID berikutnya (U001, U002, dst.).
 * @private
 * @returns {string} UserID berikutnya.
 */
function userManagement_getNextUserId_() {
  const sheet = userManagement_getSheetByName_(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  const userIdColIndex = data[0].indexOf('UserID');
  
  let maxNum = 0;
  if (userIdColIndex !== -1) {
    for (let i = 1; i < data.length; i++) {
      const userId = data[i][userIdColIndex];
      const match = userId.match(/^U(\d+)$/);
      if (match) {
        const num = parseInt(match[1], 10);
        if (!isNaN(num) && num > maxNum) {
          maxNum = num;
        }
      }
    }
  }
  const nextNum = maxNum + 1;
  return 'U' + String(nextNum).padStart(3, '0');
}

/**
 * [CREATE/UPDATE] Menyimpan data pengguna.
 */
function userManagement_saveUser(userObject) {
  try {
    const session = getActiveUserSession();
    // [PERBAIKAN] Tambahkan pengecekan untuk userObject yang tidak valid
    if (!userObject) {
      throw new Error("Data pengguna yang dikirim tidak valid (objek kosong atau undefined).");
    }

    const sheet = userManagement_getSheetByName_(SHEET_USERS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    if (userObject.userId) { // Mode UPDATE
      if (!isAuthorized(session.role, 'userManagement_update')) {
        return { error: 'Akses ditolak untuk memperbarui pengguna.' };
      }
      const userIdColIndex = headers.indexOf('UserID');
      const rowIndex = data.findIndex(row => row[userIdColIndex] === userObject.userId);

      if (rowIndex > 0) {
        const valuesToUpdate = headers.map(header => {
            switch(header) {
                case 'FullName': return userObject.fullName;
                case 'Username': return userObject.username;
                case 'Role': return userObject.role;
                // [DIPERBARUI] Menambahkan perubahan status aktif dari form
                case 'IsActive': return userObject.isActive;
                case 'Password': 
                    // PERHATIAN: MENYIMPAN PASSWORD DALAM TEKS BIASA. INI SANGAT TIDAK AMAN UNTUK PRODUKSI.
                    // Gunakan hashing (seperti userManagement_hashPassword_(userObject.password)) untuk keamanan.
                    return (userObject.password) ? userObject.password : data[rowIndex][headers.indexOf('Password')];
                default:
                    return data[rowIndex][headers.indexOf(header)];
            }
        });
        sheet.getRange(rowIndex + 1, 1, 1, valuesToUpdate.length).setValues([valuesToUpdate]);
        try { CacheService.getScriptCache().remove('users_list'); } catch (e) {}
        return { status: 'success', message: 'Data pengguna berhasil diperbarui.' };
      } else {
        throw new Error(`Pengguna dengan UserID "${userObject.userId}" tidak ditemukan.`);
      }

    } else { // Mode CREATE
       if (!isAuthorized(session.role, 'userManagement_create')) {
        return { error: 'Akses ditolak untuk membuat pengguna baru.' };
      }
      if (!userObject.password) throw new Error("Password wajib diisi untuk pengguna baru.");
      
      const newUserId = userManagement_getNextUserId_(); // Menggunakan fungsi baru untuk UserID
      const newRow = headers.map(header => {
        switch (header) {
          case 'Username':  return userObject.username;
          case 'Password':  
            // PERHATIAN: MENYIMPAN PASSWORD DALAM TEKS BIASA. INI SANGAT TIDAK AMAN UNTUK PRODUKSI.
            // Gunakan hashing (seperti userManagement_hashPassword_(userObject.password)) untuk keamanan.
            return userObject.password; // Menyimpan password dalam teks biasa
          case 'Role':      return userObject.role;
          case 'UserID':    return newUserId;
          case 'FullName':  return userObject.fullName;
          // [DIPERBARUI] Mengambil status aktif dari form
          case 'IsActive':  return userObject.isActive;
          case 'LastLogin': return null;
          case 'PhotoURL':  return `https://placehold.co/100x100/e9ecef/6c757d?text=${userObject.fullName.charAt(0).toUpperCase()}`;
          default:          return null;
        }
      });
      sheet.appendRow(newRow);
      try { CacheService.getScriptCache().remove('users_list'); } catch (e) {}
      return { status: 'success', message: 'Pengguna baru berhasil ditambahkan.' };
    }
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}

/**
 * [DELETE] Menghapus pengguna.
 */
function userManagement_deleteUser(userId) {
  try {
    const session = getActiveUserSession();
    if (!isAuthorized(session.role, 'userManagement_delete')) {
      return { error: 'Akses ditolak untuk menghapus pengguna.' };
    }
    const sheet = userManagement_getSheetByName_(SHEET_USERS);
    const data = sheet.getDataRange().getValues();
    const userIdColIndex = data[0].indexOf('UserID');

    const rowIndexToDelete = data.findIndex((row, index) => index > 0 && row[userIdColIndex] === userId);

    if (rowIndexToDelete > 0) {
      sheet.deleteRow(rowIndexToDelete + 1);
      try { CacheService.getScriptCache().remove('users_list'); } catch (e) {}
      return { status: 'success', message: 'Pengguna telah berhasil dihapus.' };
    } else {
      throw new Error(`Pengguna dengan UserID "${userId}" tidak ditemukan.`);
    }
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}

function userManagement_hashPassword_(password) {
  if (!password) return '';
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  return digest.map(byte => ('0' + (byte & 0xFF).toString(16)).slice(-2)).join('');
}

/**
 * [BARU] Mengambil semua data izin peran untuk ditampilkan di frontend.
 * Fungsi ini dipanggil oleh Pengaturan.html untuk mengisi tab "Izin Peran".
 */
function getPermissionDataForFrontend() {
  try {
    const session = getActiveUserSession();
    // Memastikan pengguna memiliki izin untuk melihat konfigurasi izin
    if (!isAuthorized(session.role, 'permissions_read')) { // Izin baru: permissions_read
      return { error: 'Akses ditolak. Anda tidak memiliki izin untuk melihat konfigurasi izin.' };
    }

    // Menggunakan SPREADSHEET_ID_LOGIN dan PERMISSIONS_SHEET_NAME dari Konstanta.txt
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN);
    const sheet = ss.getSheetByName(PERMISSIONS_SHEET_NAME);
    if (!sheet) {
      throw new Error(`Error: Sheet '${PERMISSIONS_SHEET_NAME}' tidak ditemukan.`);
    }

    const cache = CacheService.getScriptCache();
    const cached = cache.get('permissions_matrix');
    if (cached) { try { return JSON.parse(cached); } catch (e) {} }

    const data = sheet.getDataRange().getValues();
    try { cache.put('permissions_matrix', JSON.stringify(data), 600); } catch (e) {}
    return data; // Mengembalikan semua data termasuk header
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}

/**
 * [BARU] Menyimpan perubahan izin peran.
 * Fungsi ini dipanggil oleh Pengaturan.html saat tombol "Simpan Izin" diklik.
 * @param {Array<Object>} permissionsArray Array objek izin yang akan disimpan.
 */
function savePermissions(permissionsArray) {
  try {
    const session = getActiveUserSession();
    // Memastikan pengguna memiliki izin untuk mengubah konfigurasi izin
    if (!isAuthorized(session.role, 'permissions_update')) { // Izin baru: permissions_update
      return { error: 'Akses ditolak. Anda tidak memiliki izin untuk menyimpan konfigurasi izin.' };
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN);
    const sheet = ss.getSheetByName(PERMISSIONS_SHEET_NAME);
    if (!sheet) {
      throw new Error(`Error: Sheet '${PERMISSIONS_SHEET_NAME}' tidak ditemukan.`);
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => (h || '').toString().trim()); // Pastikan header di-trim

    const featureColIndex = headers.indexOf('Feature');
    const roleAdminColIndex = headers.indexOf('Role_admin');
    const roleUserColIndex = headers.indexOf('Role_user');
    const roleStaffColIndex = headers.indexOf('Role_staff');
    const roleGuestColIndex = headers.indexOf('Role_guest');

    if ([featureColIndex, roleAdminColIndex, roleUserColIndex, roleGuestColIndex].includes(-1)) {
      throw new Error("Kolom izin (Feature, Role_admin, dll.) tidak ditemukan di sheet.");
    }

    // Buat map untuk akses cepat ke baris berdasarkan nama fitur
    const featureRowMap = new Map();
    for (let i = 1; i < data.length; i++) { // Mulai dari baris kedua (setelah header)
      featureRowMap.set(data[i][featureColIndex], i); // Map: FeatureName -> RowIndex (0-based)
    }

    permissionsArray.forEach(perm => {
      const rowIndex = featureRowMap.get(perm.feature);
      if (rowIndex !== undefined) {
        // Update nilai di array data lokal
        data[rowIndex][roleAdminColIndex] = perm.admin;
        data[rowIndex][roleUserColIndex] = perm.user;
        if (roleStaffColIndex !== -1) data[rowIndex][roleStaffColIndex] = perm.staff;
        data[rowIndex][roleGuestColIndex] = perm.guest;
      } else {
        // Jika fitur baru, ini akan diabaikan. Anda mungkin perlu logika untuk menambah baris baru
        // jika Anda ingin mengizinkan penambahan fitur izin langsung dari UI.
      }
    });

    // Tulis kembali seluruh rentang data ke sheet
    sheet.getRange(1, 1, data.length, data[0].length).setValues(data);

    // Hapus cache izin agar perubahan langsung diterapkan
    // CACHE_KEY didefinisikan di Konstanta.txt
    const cache = CacheService.getScriptCache();
    cache.remove(CACHE_KEY);
    cache.remove('permissions_matrix');

    return { status: 'success', message: 'Izin berhasil diperbarui!' };
  } catch (e) {
    return { error: e.message };
  } finally {
  }
}
