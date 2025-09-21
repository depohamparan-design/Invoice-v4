// ===============================================
// Bagian 1: Routing Utama (doGet & Konten Dinamis)
// ===============================================

function doGet(e) {
  var session = getActiveUserSession();
  var page = e.parameter ? e.parameter.page : undefined;

  if (page === 'logout') {
    clearSession();
    return HtmlService.createTemplateFromFile('Login').evaluate()
      .setTitle('Login Aplikasi')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (!session || !session.isLoggedIn) {
    return HtmlService.createTemplateFromFile('Login').evaluate()
      .setTitle('Login Aplikasi')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (!page) {
    page = getDefaultPageForRole(session.role);
  }

  // DIAKTIFKAN KEMBALI: Pengecekan izin halaman
  if (!canAccessPage(session.role, page)) {
    var unauthorizedTemplate = HtmlService.createTemplateFromFile('Unauthorized');
    unauthorizedTemplate.user = session;
    unauthorizedTemplate.currentPage = page;
    return unauthorizedTemplate.evaluate()
      .setTitle('Akses Ditolak')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var template = HtmlService.createTemplateFromFile('Index');
  template.user = session;
  template.currentPage = page;
  return template.evaluate()
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getHtmlContent(pageName) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    throw new Error('Sesi tidak aktif. Mohon login kembali.');
  }

  // Kembalikan nama halaman apa adanya (tanpa normalisasi)
  const normalizePage = (p) => {
    const raw = (p || '').toString().trim();
    return raw;
  };
  pageName = normalizePage(pageName);

  // Log permintaan halaman + pengecekan izin
  try { Logger.log('[getHtmlContent] request: role=%s page=%s', String(session.role), String(pageName)); } catch(e){}
  // DIAKTIFKAN KEMBALI: Pengecekan izin halaman
  if (!canAccessPage(session.role, pageName)) {
    try { Logger.log('[getHtmlContent] access denied: role=%s page=%s', String(session.role), String(pageName)); } catch(e){}
    const unauthorizedTemplate = HtmlService.createTemplateFromFile('Unauthorized');
    unauthorizedTemplate.user = session;
    unauthorizedTemplate.currentPage = pageName;
    return unauthorizedTemplate.evaluate().getContent();
  }

  try {
    // Cache HTML per pengguna + versi sesi agar tidak terjadi kebocoran/stale antar login
    const useCache = (pageName !== 'Restan' && pageName !== 'Penagihan'); // Nonaktifkan cache untuk halaman tertentu
    const cache = CacheService.getUserCache();
    const sessionVersion = (session.sessionVersion || session.loginAt || 'v1').toString();
    const userKey = (session.username || session.userId || 'anonymous').toString();
    const cacheKey = `HTML_PAGE_${userKey}_${sessionVersion}_${pageName}`;
    if (useCache) {
      const cached = cache.get(cacheKey);
      if (cached) { return cached; }
    }

    const template = HtmlService.createTemplateFromFile(pageName);
    try { Logger.log('[getHtmlContent] serving template: page=%s role=%s', String(pageName), String(session.role)); } catch(e){}
    template.user = session;
    const html = template.evaluate().getContent();
    // Simpan ke cache user selama 300 detik (5 menit) kecuali untuk Restan
    if (useCache) cache.put(cacheKey, html, 300);
    return html;
  } catch (err) {
    // Log detail error
    try {
      Logger.log('[getHtmlContent] ERROR: page=%s role=%s err=%s', String(pageName), String(session.role), (err && err.toString()));
      if (err && err.stack) Logger.log('[getHtmlContent] STACK: %s', String(err.stack));
    } catch(e){}
    // Kirim halaman NotFound dengan pesan debug disuntikkan (untuk troubleshooting)
    const notFoundTemplate = HtmlService.createTemplateFromFile('NotFound');
    try {
      notFoundTemplate.user = session;
      notFoundTemplate.currentPage = pageName;
      notFoundTemplate.debugMessage = (function(){
        let msg = '';
        try {
          msg = JSON.stringify({ page: pageName, role: (session && session.role) || '(unknown)', error: (err && String(err)) || '(no message)' });
        } catch(e){ msg = String(err || 'unknown'); }
        return msg;
      })();
    } catch(e){}
    return notFoundTemplate.evaluate().getContent();
  }
}

function getDefaultPageForRole(role) {
  if (typeof role !== 'string' || role.trim() === '') {
    return 'Unauthorized';
  }
  const lowerCaseRole = role.toLowerCase().trim();
  if (['admin', 'user', 'guest', 'staff'].includes(lowerCaseRole)) {
    return 'Dashboard';
  }
  return 'Unauthorized';
}

function include(filename) {
  var session = getActiveUserSession();
  var template = HtmlService.createTemplateFromFile(filename);
  if (session && session.isLoggedIn) {
    template.user = session;
  }
  return template.evaluate().getContent();
}

function myURL() {
  return ScriptApp.getService().getUrl();
}

// ===============================================
// Bagian 2: Manajemen Izin & Peran
// ===============================================

function canAccessPage(role, page) {
   // Halaman universal yang bisa diakses semua peran yang sudah login
  const universalPages = ['Dashboard', 'profile_js', 'Unauthorized', 'NotFound'];
   if (universalPages.includes(page)) {
     return true;
   }
   // Untuk halaman lain, periksa izin _read
   // Perhatikan: Untuk halaman "Pengaturan", ini akan menjadi 'pengaturan_read'
   const requiredFeature = page.toLowerCase() + '_read';
   const allowed = isAuthorized(role, requiredFeature);
   try { Logger.log('[canAccessPage] role=%s page=%s feature=%s allowed=%s', String(role), String(page), String(requiredFeature), String(allowed)); } catch(e){}
   return allowed;
}

function isAuthorized(role, feature) {
  const roleToCheck = (role || '').toString().toLowerCase().trim();
  const featureToCheck = (feature || '').toString().toLowerCase().trim();

  if (!roleToCheck || !featureToCheck) {
    return false;
  }
  
  const cache = CacheService.getScriptCache();
  let rolePermissionsStr = cache.get(CACHE_KEY);
  
  if (rolePermissionsStr === null) {
    try {
      const permissionsObject = getPermissionsFromSheet();
      rolePermissionsStr = JSON.stringify(permissionsObject);
      cache.put(CACHE_KEY, rolePermissionsStr, CACHE_DURATION_SECONDS);
    } catch (e) {
      return false;
    }
  }
  
  let permissions = {};
  try { permissions = JSON.parse(rolePermissionsStr) || {}; } catch (e) { permissions = {}; }

  // Jika role belum ada atau feature belum ada di cache, refresh sekali dari sheet
  const needRefresh = !permissions[roleToCheck] || typeof permissions[roleToCheck][featureToCheck] === 'undefined';
  if (needRefresh) {
    try {
      const fresh = getPermissionsFromSheet();
      permissions = fresh || {};
      cache.put(CACHE_KEY, JSON.stringify(permissions), CACHE_DURATION_SECONDS);
    } catch (e) {
      // jika gagal refresh, tetap lanjut dengan cache lama
    }
  }

  if (!permissions[roleToCheck]) return false;
  const permissionValue = permissions[roleToCheck][featureToCheck];
  return permissionValue === true;
}

function getPermissionsFromSheet() {
  if (typeof SPREADSHEET_ID_LOGIN === 'undefined' || !SPREADSHEET_ID_LOGIN) {
    throw new Error("Kesalahan konfigurasi: SPREADSHEET_ID_LOGIN tidak ditemukan.");
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN); 
  const sheet = ss.getSheetByName(PERMISSIONS_SHEET_NAME);
  if (!sheet) {
    throw new Error(`Error: Sheet '${PERMISSIONS_SHEET_NAME}' tidak ditemukan.`);
  }
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return {};
  
  const headers = data.shift().map(h => (h || '').toString().trim());
  const permissions = {};
  const roleHeaders = headers.slice(2);

  roleHeaders.forEach(header => {
    if (header.toLowerCase().startsWith('role_')) {
      const role = header.substring(5).toLowerCase(); // 'Role_'.length = 5
      permissions[role] = {};
    }
  });
  
  data.forEach(row => {
    const featureName = (row[0] || '').toString().toLowerCase().trim();
    if (featureName) {
      roleHeaders.forEach((header, index) => {
        if (header.toLowerCase().startsWith('role_')) {
          const role = header.substring(5).toLowerCase();
          const isAllowed = row[index + 2];
          if (typeof isAllowed !== 'undefined') {
            permissions[role][featureName] = (String(isAllowed).toLowerCase() === 'true');
          } else {
            permissions[role][featureName] = false;
          }
        }
      });
    }
  });
  return permissions;
}


// ===============================================
// Bagian 3: Fungsi Sesi & Login
// ===============================================

function processLogin(credentials) {
  try {
    if (!credentials || !credentials.username || !credentials.password) {
      return { success: false, message: 'Username dan Password harus diisi.' };
    }
    
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID_LOGIN);
    const sheet = ss.getSheetByName(SHEET_USERS);
    if (!sheet) return { success: false, message: 'Kesalahan konfigurasi sistem.' };

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => h.toString().trim());
    
    const usernameIndex = headers.indexOf('Username');
    const passwordIndex = headers.indexOf('Password');
    const roleIndex = headers.indexOf('Role');
    const userIdIndex = headers.indexOf('UserID');
    const fullNameIndex = headers.indexOf('FullName');
    const isActiveIndex = headers.indexOf('IsActive');
    const photoURLIndex = headers.indexOf('PhotoURL'); 
    const lastLoginIndex = headers.indexOf('LastLogin');

    if ([usernameIndex, passwordIndex, roleIndex, userIdIndex, fullNameIndex, isActiveIndex].includes(-1)) {
      return { success: false, message: 'Konfigurasi sheet "Users" tidak valid.' };
    }

    const inputUsernameLower = credentials.username.trim().toLowerCase();

    const userRecord = data.slice(1).find(row => 
      row[usernameIndex].toString().trim().toLowerCase() === inputUsernameLower
    );

    if (userRecord) {
      const originalRowIndex = data.indexOf(userRecord);
      if (String(userRecord[isActiveIndex]).toLowerCase() === 'true' && userRecord[passwordIndex].toString() === credentials.password) {
        
        const now = new Date();
        const userSession = {
          isLoggedIn: true,
          userId: userRecord[userIdIndex],
          username: userRecord[usernameIndex].toString().trim(),
          role: userRecord[roleIndex].toString().trim().toLowerCase(),
          fullName: userRecord[fullNameIndex],
          photoURL: (photoURLIndex !== -1 && userRecord[photoURLIndex]) ? userRecord[photoURLIndex] : 'https://placehold.co/120x120/E0E0E0/FFFFFF?text=No+Photo',
          // Tambahan untuk isolasi cache per sesi dan debug
          loginAt: now.getTime(),
          sessionVersion: Utilities.getUuid()
        };
        
        createSession(userSession);

        if (lastLoginIndex !== -1) {
          sheet.getRange(originalRowIndex + 1, lastLoginIndex + 1).setValue(new Date());
        }

        // --- PERUBAHAN DIMULAI DI SINI ---
        const page = getDefaultPageForRole(userSession.role);
        const redirectUrl = myURL() + '?page=' + page; // Buat URL lengkap di sini
        
        // Kembalikan URL lengkap dalam respons
        return { success: true, user: userSession, redirectUrl: redirectUrl };
        // --- PERUBAHAN SELESAI DI SINI ---
      }
    }
    
    return { success: false, message: 'Username atau Password salah, atau akun tidak aktif.' };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan sistem saat mencoba login.' };
  }
}

function createSession(userSession) {
  PropertiesService.getUserProperties().setProperty('userSession', JSON.stringify(userSession));
}

function getActiveUserSession() {
  try {
    const sessionString = PropertiesService.getUserProperties().getProperty('userSession');
    return sessionString ? JSON.parse(sessionString) : null;
  } catch (e) {
    PropertiesService.getUserProperties().deleteProperty('userSession');
    return null;
  }
}

function clearSession() {
  PropertiesService.getUserProperties().deleteProperty('userSession');
}

/**
 * Cek ringan status sesi untuk client-side heartbeat.
 * Mengembalikan informasi minimal agar UI dapat memutuskan redirect.
 */
function pingSession() {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn) {
    return { ok: false, redirectUrl: myURL() + '?page=logout' };
  }
  return {
    ok: true,
    user: { username: session.username, role: session.role, fullName: session.fullName },
    sessionVersion: session.sessionVersion || session.loginAt || '',
    appUrl: myURL()
  };
}

// ===============================================
// Bagian 4: Fungsi Utilitas & Debugging
// ===============================================

function manuallyClearCache() {
  const cache = CacheService.getScriptCache();
  cache.remove(CACHE_KEY);
  try {
    SpreadsheetApp.getUi().alert('Cache izin telah berhasil dihapus.');
  } catch(e) { /* Abaikan jika tidak ada UI */ }
}

function debugPermissions() {
  const session = getActiveUserSession();
  if (session && session.isLoggedIn) {
  } else {
    return;
  }

  const permissionsFromSheet = getPermissionsFromSheet();

  const hasPermission = isAuthorized(session.role, 'driver_read');
}
