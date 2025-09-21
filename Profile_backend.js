// =================================================================
// BAGIAN 3: Profile.gs
// Berisi fungsi untuk mengelola profil pengguna.
// =================================================================

// ID folder Google Drive tempat foto profil akan disimpan
// PENTING: Ganti dengan ID folder Google Drive Anda yang sebenarnya
// Pastikan folder ini diatur untuk "Siapa saja dengan tautan dapat melihat" (Anyone with the link can view)
const PROFILE_PHOTO_FOLDER_ID = '1iHw-bEu9F8UsYcq-NN9cM3lupYbZm-vN'; 

/**
 * Mengambil data profil pengguna yang sedang login, termasuk URL foto profil.
 * @return {Object|null} Objek profil user atau null jika tidak ada sesi aktif.
 */
function getUserProfileWithPhoto() {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    Logger.log('getUserProfileWithPhoto: Sesi tidak valid atau user tidak login.');
    return null;
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN);
  const sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    Logger.log('getUserProfileWithPhoto: Sheet Users tidak ditemukan.');
    return null;
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const userIdIndex = headers.indexOf('UserID');

  for (let i = 1; i < data.length; i++) {
    if (data[i][userIdIndex] == session.userId) {
      const usernameIndex = headers.indexOf('Username');
      const passwordIndex = headers.indexOf('Password');
      const fullNameIndex = headers.indexOf('FullName');
      const roleIndex = headers.indexOf('Role');
      const photoURLIndex = headers.indexOf('PhotoURL'); 

      const photoURL = photoURLIndex !== -1 ? data[i][photoURLIndex] : '';
      Logger.log(`getUserProfileWithPhoto: Memuat profil untuk UserID: ${session.userId}, PhotoURL: ${photoURL}`);

      return {
        userId: data[i][userIdIndex],
        username: data[i][usernameIndex],
        password: data[i][passwordIndex],
        fullName: data[i][fullNameIndex],
        role: data[i][roleIndex],
        photoURL: photoURL 
      };
    }
  }
  Logger.log(`getUserProfileWithPhoto: UserID ${session.userId} tidak ditemukan di sheet.`);
  return null;
}

/**
 * Memperbarui data profil pengguna yang sedang login.
 * @param {Object} newProfile Objek dengan properti {username, password, fullName, photoData, photoName}.
 * @return {Object} Hasil operasi {success, message, photoURL}.
 */
function updateUserProfile(newProfile) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    Logger.log('updateUserProfile: User tidak login.');
    return { success: false, message: 'User tidak login.' };
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN);
  const sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    Logger.log('updateUserProfile: Sheet Users tidak ditemukan.');
    return { success: false, message: 'Sheet Users tidak ditemukan.' };
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const userIdIndex = headers.indexOf('UserID');
  const usernameIndex = headers.indexOf('Username');
  const passwordIndex = headers.indexOf('Password');
  const fullNameIndex = headers.indexOf('FullName');
  const photoURLIndex = headers.indexOf('PhotoURL');

  let currentPhotoURL = '';
  let rowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    if (data[i][userIdIndex] == session.userId) {
      rowIndex = i + 1; // Baris di spreadsheet (1-based index)
      if (photoURLIndex !== -1) {
          currentPhotoURL = data[i][photoURLIndex];
      }
      break;
    }
  }

  if (rowIndex === -1) {
    Logger.log(`updateUserProfile: UserID ${session.userId} tidak ditemukan di sheet.`);
    return { success: false, message: 'User tidak ditemukan di sheet.' };
  }

  if (!newProfile.username || newProfile.username.trim() === '') {
    return { success: false, message: 'Username tidak boleh kosong.' };
  }
  
  const fullNameUppercase = newProfile.fullName.trim().toUpperCase();

  sheet.getRange(rowIndex, usernameIndex + 1).setValue(newProfile.username.trim());
  sheet.getRange(rowIndex, passwordIndex + 1).setValue(newProfile.password);
  sheet.getRange(rowIndex, fullNameIndex + 1).setValue(fullNameUppercase); 

  let updatedPhotoURL = currentPhotoURL;

  if (newProfile.photoData && newProfile.photoName) {
    try {
      // PERBAIKAN: Kirim mimeType dari klien jika tersedia
      const uploadResult = uploadProfilePhoto(newProfile.photoData, newProfile.photoName, newProfile.photoType); 
      if (uploadResult.success) {
        updatedPhotoURL = uploadResult.url;
        // Pastikan kolom PhotoURL ada sebelum mencoba menulis
        if (photoURLIndex !== -1) {
            sheet.getRange(rowIndex, photoURLIndex + 1).setValue(updatedPhotoURL);
            Logger.log('Foto profil berhasil diunggah dan URL disimpan: ' + updatedPhotoURL);
        } else {
            Logger.log('Kolom PhotoURL tidak ditemukan di sheet, URL foto tidak disimpan.');
        }
      } else {
        Logger.log('Gagal mengunggah foto profil: ' + uploadResult.message);
        return { success: false, message: 'Gagal mengunggah foto profil: ' + uploadResult.message };
      }
    } catch (e) {
      Logger.log('Error mengunggah foto profil: ' + e.message);
      return { success: false, message: 'Gagal mengunggah foto profil: ' + e.message };
    }
  }

  const updatedUserSession = {
    isLoggedIn: true,
    userId: session.userId,
    username: newProfile.username.trim(),
    role: session.role,
    fullName: fullNameUppercase, 
    photoURL: updatedPhotoURL
  };
  createSession(updatedUserSession); // Perbarui sesi pengguna

  return { success: true, message: 'Profil berhasil diperbarui.', photoURL: updatedPhotoURL };
}



/**
 * Mengunggah foto profil ke Google Drive dan mengembalikan URL publik yang dapat ditampilkan.
 * @param {string} data Base64 encoded file data (e.g., from client-side FileReader).
 * @param {string} fileName Nama file (e.g., 'profile_user123.png').
 * @param {string} mimeTypeFromClient MimeType file dari klien (e.g., 'image/png').
 * @return {Object} Hasil operasi {success, message, url}.
 */
function uploadProfilePhoto(data, fileName, mimeTypeFromClient) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    return { success: false, message: 'User tidak login.' };
  }

  try {
    const base64Data = data.split(',')[1]; 
    // PERBAIKAN: Gunakan mimeType dari klien jika tersedia, fallback ke deteksi
    let mimeType = mimeTypeFromClient;
    if (!mimeType) {
        const fileExtension = fileName.split('.').pop().toLowerCase();
        if (fileExtension === 'png') mimeType = MimeType.PNG;
        else if (fileExtension === 'jpg' || fileExtension === 'jpeg') mimeType = MimeType.JPEG;
        else {
            Logger.log('uploadProfilePhoto: MimeType tidak didukung atau tidak terdeteksi dari ekstensi: ' + fileExtension);
            return { success: false, message: 'Format file tidak didukung.' };
        }
    }
    
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);

    const folder = DriveApp.getFolderById(PROFILE_PHOTO_FOLDER_ID);
    if (!folder) {
        Logger.log('uploadProfilePhoto: Folder Google Drive tidak ditemukan dengan ID: ' + PROFILE_PHOTO_FOLDER_ID);
        return { success: false, message: 'Folder penyimpanan foto profil tidak ditemukan.' };
    }

    // Hapus foto profil sebelumnya untuk pengguna ini jika ada (berdasarkan konvensi penamaan)
    const possibleExtensions = ['png', 'jpg', 'jpeg'];
    possibleExtensions.forEach(ext => {
        const files = folder.getFilesByName(`profile_${session.userId}.${ext}`);
        while (files.hasNext()) {
            const file = files.next();
            file.setTrashed(true);
            Logger.log(`Menghapus foto profil lama (${ext}): ${file.getName()}`);
        }
    });

    // Atur nama file baru agar unik per UserID dengan ekstensi yang benar
    const newFileName = `profile_${session.userId}.${mimeType.toString().split('/')[1]}`;
    blob.setName(newFileName);

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);

    const thumbnailUrl = `https://drive.google.com/thumbnail?id=${file.getId()}`;

    Logger.log('File diunggah: ' + file.getName() + ', ID: ' + file.getId() + ', URL thumbnail: ' + thumbnailUrl);

    return { success: true, message: 'Foto profil berhasil diunggah.', url: thumbnailUrl };
  } catch (e) {
    Logger.log('Error mengunggah file ke Google Drive: ' + e.message);
    return { success: false, message: e.message };
  }
}
