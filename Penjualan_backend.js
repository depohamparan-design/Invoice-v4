/**
 * =================================================================
 * Penjualan_backend.gs - Logika Backend untuk Manajemen Penjualan
 * =================================================================
 */

// --- Helper Functions (Shared) ---
function sales_formatDate(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function sales_formatTime(time) {
  if (!time || !(time instanceof Date) || isNaN(time.valueOf())) return '';
  return Utilities.formatDate(time, Session.getScriptTimeZone(), "HH:mm");
}

function sales_formatRupiahServer(number) {
  if (number == null || isNaN(number)) return 'Rp 0';
  return new Intl.NumberFormat('id-ID', {
    style: 'currency',
    currency: 'IDR',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0
  }).format(number);
}

// Helper: pembulatan ke 1 angka desimal (0.1) dengan aturan .5 dibulatkan ke atas
function sales_round1(value) {
  const n = parseFloat(value);
  if (isNaN(n)) return 0;
  return Math.round(n * 10) / 10;
}

const SALES_SHEET_MIN_COLUMNS = 21;
const SALES_INVOICE_INDEX = 18;
const SALES_MARGIN_PER_UNIT_INDEX = 19;
const SALES_MARGIN_TOTAL_INDEX = 20;

function sales_ensureSalesSheetSchema_(sheet) {
  if (!sheet) return;
  try {
    const headerRange = sheet.getRange(1, 1, 1, Math.max(SALES_SHEET_MIN_COLUMNS, sheet.getLastColumn()));
    const headers = headerRange.getValues()[0] || [];
    const invoiceHeader = (headers[SALES_INVOICE_INDEX] || '').toString().trim();
    const perUnitHeader = (headers[SALES_MARGIN_PER_UNIT_INDEX] || '').toString().trim();
    const totalHeader = (headers[SALES_MARGIN_TOTAL_INDEX] || '').toString().trim();
    const normalizedInvoiceHeader = invoiceHeader.toLowerCase().replace(/\s+/g, '');
    if (!normalizedInvoiceHeader || (normalizedInvoiceHeader !== 'nomorinvoice' && normalizedInvoiceHeader !== 'noinvoice' && normalizedInvoiceHeader !== 'invoice')) {
      sheet.getRange(1, SALES_INVOICE_INDEX + 1).setValue('NomorInvoice');
    }
    if (perUnitHeader !== 'MarginPerUnitRp') {
      sheet.getRange(1, SALES_MARGIN_PER_UNIT_INDEX + 1).setValue('MarginPerUnitRp');
    }
    if (totalHeader !== 'MarginTotalRp') {
      sheet.getRange(1, SALES_MARGIN_TOTAL_INDEX + 1).setValue('MarginTotalRp');
    }
  } catch (err) {
    console.error('sales_ensureSalesSheetSchema_ error: ' + err);
  }
}

function sales_computeMarginSnapshot_(resolver, project, jenisPasir, tanggal, volume) {
  const effectiveResolver = (resolver && typeof resolver.computeSnapshot === 'function' && typeof resolver.lookupPerUnit === 'function')
    ? resolver
    : margin_createResolver();
  const snapshot = effectiveResolver.computeSnapshot(project || '', jenisPasir || '', tanggal, volume);
  const perUnit = snapshot && typeof snapshot.perUnit === 'number' && isFinite(snapshot.perUnit) ? snapshot.perUnit : 0;
  const total = snapshot && typeof snapshot.total === 'number' && isFinite(snapshot.total) ? snapshot.total : 0;
  return { perUnit: perUnit, total: total, resolver: effectiveResolver };
}

// --- Restan integration helpers for Sales (Penjualan) ---
function sales_getRestanBonusByJenisPasir(project, jenisPasir) {
  try {
    const list = sales_getHargaJualDataByProject(project || 'PT_ADP_YOGYAKARTA') || [];
    const jpLower = String(jenisPasir || '').toLowerCase();
    const rec = list.find(r => r && String(r.jenisPasir || '').toLowerCase() === jpLower);
    if (rec && typeof rec.restan === 'number' && isFinite(rec.restan) && rec.restan >= 0) return rec.restan;
  } catch (e) {}
  return 0;
}

function sales_logRestanMovement(opts) {
  try {
    if (typeof purchase_logRestanMovement === 'function') {
      // Reuse existing logger from Pembelian backend if available
      purchase_logRestanMovement(opts);
      return;
    }
  } catch (e) {}
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetName = 'Restan_Adjustments';
    let sh = ss.getSheetByName(sheetName);
    if (!sh) {
      sh = ss.insertSheet(sheetName);
      sh.appendRow(['Timestamp','Tanggal','Ref_NoNota','Sumber','Arah','Jenis_Pasir','Supplier','Volume','Catatan','User']);
    }
    const timestamp = new Date();
    const tanggal = opts.tanggal instanceof Date ? opts.tanggal : (opts.tanggal ? new Date(opts.tanggal) : new Date());
    const userName = (typeof getActiveUserSession === 'function' && getActiveUserSession() && getActiveUserSession().fullName) ? getActiveUserSession().fullName : '';
    const vol = (opts && typeof opts.volume !== 'undefined') ? parseFloat(opts.volume) : 0;
    const row = [
      timestamp,
      tanggal,
      opts.noNota || '',
      opts.sumber || 'Penjualan',
      opts.arah || 'OUT',
      opts.jenisPasir || '',
      opts.supplier || '',
      (isFinite(vol) && !isNaN(vol)) ? vol : 0,
      opts.catatan || '',
      userName
    ];
    sh.appendRow(row);
  } catch (e) {
    // silent
  }
}

// Call this after saving a sales row; bonus not shown on invoice (only logged as OUT)
function sales_applyBonusRestanAndLog(noNota, tanggal, project, jenisPasir) {
  const bonus = sales_getRestanBonusByJenisPasir(project, jenisPasir);
  if (!bonus || bonus <= 0) return { success: true, bonus: 0 };
  try {
    sales_logRestanMovement({
      tanggal: tanggal,
      noNota: noNota,
      sumber: 'Penjualan',
      arah: 'OUT',
      jenisPasir: jenisPasir,
      supplier: '',
      volume: bonus,
      catatan: 'Bonus restan pada penjualan'
    });
    return { success: true, bonus: bonus };
  } catch (e) {
    return { success: false, message: e.toString(), bonus: bonus };
  }
}

// Call this when deleting a sales row to revert previously consumed restan
function sales_revertBonusRestan(noNota, tanggal, project, jenisPasir) {
  const bonus = sales_getRestanBonusByJenisPasir(project, jenisPasir);
  if (!bonus || bonus <= 0) return { success: true };
  try {
    sales_logRestanMovement({
      tanggal: tanggal,
      noNota: noNota,
      sumber: 'Penjualan (Hapus)',
      arah: 'IN',
      jenisPasir: jenisPasir,
      supplier: '',
      volume: bonus,
      catatan: 'Revert bonus restan karena penghapusan penjualan'
    });
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- Public hooks to be called from frontend after save/delete ---
/**
 * Dipanggil setelah penjualan berhasil disimpan (add/update) untuk mencatat konsumsi restan (OUT).
 * Mengacu ke Harga Jual (Restan) sesuai proyek dan jenis pasir.
 */
function sales_onAfterSave(noNota) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Daftar_Penjualan');
    if (!sh) return { success: false, message: 'Sheet Daftar_Penjualan tidak ditemukan' };
    const data = sh.getDataRange().getValues();
    const row = data.find(r => String(r[0]) === String(noNota));
    if (!row) return { success: false, message: 'No Nota tidak ditemukan' };
    const tanggal = row[2];
    const jenisPasir = row[1];
    const project = row[17] || 'PT_ADP_YOGYAKARTA';
    return sales_applyBonusRestanAndLog(noNota, tanggal, project, jenisPasir);
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Dipanggil sebelum menghapus penjualan untuk mengembalikan restan yang sudah dikonsumsi (IN).
 */
function sales_onBeforeDelete(noNota) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Daftar_Penjualan');
    if (!sh) return { success: false, message: 'Sheet Daftar_Penjualan tidak ditemukan' };
    const data = sh.getDataRange().getValues();
    const row = data.find(r => String(r[0]) === String(noNota));
    if (!row) return { success: false, message: 'No Nota tidak ditemukan' };
    const tanggal = row[2];
    const jenisPasir = row[1];
    const project = row[17] || 'PT_ADP_YOGYAKARTA';
    return sales_revertBonusRestan(noNota, tanggal, project, jenisPasir);
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- Data Fetching Functions ---

/**
 * Mengambil semua data yang diperlukan untuk inisialisasi halaman Penjualan.
 * Menggunakan CacheService untuk data statis agar lebih cepat.
 * @returns {Object} Objek berisi data penjualan, harga, driver, tujuan, dll.
 */
function sales_getInitialData(project) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data penjualan (membutuhkan "penjualan_read").');
  }

  try {
    project = project || 'PT_ADP_YOGYAKARTA';
    const projectKey = normalizeProject_(project);
    const cache = CacheService.getScriptCache();
    let hargaJualData = cache.get('hargaJualData_' + projectKey);
    const tujuanCacheKey = 'tujuanData_' + projectKey;
    let tujuanData = cache.get(tujuanCacheKey);
    const melKey = 'melHarga_' + projectKey;
    let melHarga = cache.get(melKey);
    let nextNoNota = cache.get('nextNoNota');

    if (!hargaJualData) {
      hargaJualData = sales_getHargaJualDataByProject(project);
      cache.put('hargaJualData_' + projectKey, JSON.stringify(hargaJualData), 10800); // Cache ~3 jam
    } else {
      hargaJualData = JSON.parse(hargaJualData);
    }

    const driverData = sales_getDriverDataByProject(project);

    if (!tujuanData) {
      tujuanData = sales_getTujuanDataByProject(project);
      cache.put(tujuanCacheKey, JSON.stringify(tujuanData), 10800);
    } else {
      tujuanData = JSON.parse(tujuanData);
    }

    if (!melHarga) {
      melHarga = sales_getMelDataByProject(project);
      cache.put(melKey, JSON.stringify(melHarga), 10800);
    } else {
      melHarga = JSON.parse(melHarga);
    }

    // nextNoNota mungkin sering berubah, jadi tidak di-cache terlalu lama atau dihitung ulang
    nextNoNota = sales_getNextNoNota();
    // Tidak perlu cache nextNoNota karena akan dihitung setiap kali.

    // Tentukan apakah perlu server-side paging berdasarkan jumlah baris untuk proyek ini
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Daftar_Penjualan');
    let serverPaging = false;
    let totalRows = 0;
    let initialPage = [];
    const DEFAULT_PAGE_SIZE = 25;
    if (sh) {
      const lastRow = sh.getLastRow();
      if (lastRow > 1) {
        // Hitung jumlah baris untuk proyek terpilih tanpa menarik semua kolom
        const projCol = 18; // kolom Project (1-based)
        const projVals = sh.getRange(2, projCol, lastRow - 1, 1).getValues().flat();
        // Compare by normalized project key so spaces/underscores both match
        totalRows = projVals.filter(v => normalizeProject_(String(v || '')) === normalizeProject_(String(project || ''))).length;
        // Threshold untuk mengaktifkan server paging
        const THRESHOLD = 1500;
        serverPaging = totalRows > THRESHOLD;
        if (serverPaging) {
          // Ambil halaman pertama saja sebagai data awal
          const pageResp = sales_getSalesPage({ page: 1, pageSize: DEFAULT_PAGE_SIZE, project: project });
          if (pageResp && pageResp.success) {
            initialPage = pageResp.rows || [];
            totalRows = pageResp.totalRows || totalRows;
          }
        }
      }
    }

    // Data penjualan untuk initial: full data jika kecil, atau halaman pertama jika besar
    const salesData = serverPaging ? initialPage : sales_getAllSalesData();

    const loggedInUser = getActiveUserSession();

    // Dapatkan izin untuk halaman penjualan
    const permissions = {
      penjualan_read: isAuthorized(session.role, 'penjualan_read'),
      penjualan_add: isAuthorized(session.role, 'penjualan_add'),
      penjualan_edit: isAuthorized(session.role, 'penjualan_edit'),
      penjualan_delete: isAuthorized(session.role, 'penjualan_delete'),
      penjualan_pdf_create: isAuthorized(session.role, 'penjualan_pdf_create')
    };

    return {
      success: true,
      salesData: salesData,
      hargaJualData: hargaJualData,
      driverData: driverData,
      tujuanData: tujuanData,
      melHarga: melHarga,
      nextNoNota: nextNoNota,
      mandor: loggedInUser ? loggedInUser.fullName : '',
      permissions: permissions, // Sertakan permissions
      isAdmin: (session.role && String(session.role).toLowerCase() === 'admin'),
      projects: sales_listProjects(), // daftar proyek yang tersedia
      serverPaging: serverPaging,
      totalRows: totalRows,
      pageSize: DEFAULT_PAGE_SIZE
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}


function sales_getAllSalesData() {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat semua data penjualan (membutuhkan "penjualan_read").');
  }
  const _cache = CacheService.getScriptCache();
  const _key = 'penjualan_allSales';
  const _cached = _cache.get(_key);
  if (_cached) {
    try { return JSON.parse(_cached); } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Penjualan');
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  
  // Ambil semua data sekaligus
  const lastCol = Math.max(SALES_SHEET_MIN_COLUMNS, sheet.getLastColumn());
  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  // Proses data di memori
  const _mapped = data.map(row => ({
    noNota: row[0],
    jenisPasir: row[1],
    tanggal: sales_formatDate(row[2]),
    namaDriver: row[3],
    noPol: row[4],
    jamMuat: sales_formatTime(row[5]),
    tujuan: row[6],
    volume: parseFloat(row[7]) || 0,
    harga: parseFloat(row[8]) || 0,
    total: parseFloat(row[9]) || 0,
    melops: parseFloat(row[10]) || 0,
    melman: parseFloat(row[11]) || 0,
    melckr: parseFloat(row[12]) || 0,
    kantor: parseFloat(row[13]) || 0,
    mandor: row[14],
    statusPdf: row[15],
    linkPdf: row[16],
    invoiceNumber: row[SALES_INVOICE_INDEX] || '',
    marginPerUnit: parseFloat(row[SALES_MARGIN_PER_UNIT_INDEX]) || 0,
    marginTotal: parseFloat(row[SALES_MARGIN_TOTAL_INDEX]) || 0,
    project: row[17] || ''
  }));
  // Hindari error "argument terlalu besar" pada CacheService.put (limit ~100KB per entry)
  try {
    const json = JSON.stringify(_mapped);
    if (json.length < 90000) {
      _cache.put(_key, json, 180);
    }
  } catch (e) { /* abaikan caching jika gagal */ }
  return _mapped;
}

/**
 * Server-side pagination untuk data penjualan.
 * opts: { page, pageSize, search, sortField, sortOrder, project }
 */
function sales_getSalesPage(opts) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data penjualan (membutuhkan "penjualan_read").');
  }
  opts = opts || {};
  const page = Math.max(1, parseInt(opts.page, 10) || 1);
  const pageSize = Math.max(1, Math.min(200, parseInt(opts.pageSize, 10) || 25));
  const search = String(opts.search || '').toLowerCase();
  const sortField = String(opts.sortField || '').trim();
  const sortOrder = (String(opts.sortOrder || 'asc').toLowerCase() === 'desc') ? 'desc' : 'asc';
  const project = String(opts.project || '');

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Penjualan');
  if (!sheet) return { success: true, rows: [], totalRows: 0, page: page, pageSize: pageSize };
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: true, rows: [], totalRows: 0, page: page, pageSize: pageSize };

  const lastCol = Math.max(SALES_SHEET_MIN_COLUMNS, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  // Filter by project (compare normalized keys; UI may send name with spaces)
  let rows = values.filter(r => {
    if (!project) return true;
    const cell = String(r[17] || '');
    return normalizeProject_(cell) === normalizeProject_(project);
  });

  // Search filter across main fields
  if (search) {
    rows = rows.filter(r => {
      const concat = [r[0], r[1], r[3], r[4], r[6]].join(' ').toLowerCase();
      return concat.indexOf(search) !== -1;
    });
  }

  // Sorting
  if (sortField) {
    const cmp = (a, b) => {
      let va, vb;
      switch (sortField) {
        case 'noNota': va = a[0]; vb = b[0]; break;
        case 'jenisPasir': va = a[1]; vb = b[1]; break;
        case 'tanggal': va = a[2] instanceof Date ? a[2] : new Date(a[2]); vb = b[2] instanceof Date ? b[2] : new Date(b[2]); break;
        case 'namaDriver': va = a[3]; vb = b[3]; break;
        case 'tujuan': va = a[6]; vb = b[6]; break;
        case 'volume': va = parseFloat(a[7]) || 0; vb = parseFloat(b[7]) || 0; break;
        case 'total': va = parseFloat(a[9]) || 0; vb = parseFloat(b[9]) || 0; break;
        default: va = a[0]; vb = b[0];
      }
      if (va == null && vb == null) return 0;
      if (va == null) return sortOrder === 'asc' ? -1 : 1;
      if (vb == null) return sortOrder === 'asc' ? 1 : -1;
      if (va instanceof Date && vb instanceof Date) {
        return sortOrder === 'asc' ? (va - vb) : (vb - va);
      }
      if (typeof va === 'number' && typeof vb === 'number') {
        return sortOrder === 'asc' ? (va - vb) : (vb - va);
      }
      const sa = String(va).toLowerCase();
      const sb = String(vb).toLowerCase();
      return sortOrder === 'asc' ? sa.localeCompare(sb) : sb.localeCompare(sa);
    };
    rows.sort(cmp);
  }

  const totalRows = rows.length;
  const start = (page - 1) * pageSize;
  const end = Math.min(totalRows, start + pageSize);
  const pageRows = (start < end) ? rows.slice(start, end) : [];

  // Map to client shape
  const mapped = pageRows.map(row => ({
    noNota: row[0],
    jenisPasir: row[1],
    tanggal: sales_formatDate(row[2]),
    namaDriver: row[3],
    noPol: row[4],
    jamMuat: sales_formatTime(row[5]),
    tujuan: row[6],
    volume: parseFloat(row[7]) || 0,
    harga: parseFloat(row[8]) || 0,
    total: parseFloat(row[9]) || 0,
    melops: parseFloat(row[10]) || 0,
    melman: parseFloat(row[11]) || 0,
    melckr: parseFloat(row[12]) || 0,
    kantor: parseFloat(row[13]) || 0,
    mandor: row[14],
    statusPdf: row[15],
    linkPdf: row[16],
    invoiceNumber: row[SALES_INVOICE_INDEX] || '',
    marginPerUnit: parseFloat(row[SALES_MARGIN_PER_UNIT_INDEX]) || 0,
    marginTotal: parseFloat(row[SALES_MARGIN_TOTAL_INDEX]) || 0,
    project: row[17] || ''
  }));

  return { success: true, rows: mapped, totalRows: totalRows, page: page, pageSize: pageSize };
}

// Dapatkan harga jual berdasar proyek (tanpa fallback ke ADP)
function sales_getHargaJualDataByProject(project) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data harga jual (membutuhkan "penjualan_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const projectKey = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
  // Gunakan 'Harga_Jual_<ProjectKey>' tanpa fallback ke ADP
  let sheet = ss.getSheetByName('Harga_Jual_' + projectKey);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const norm = (s) => String(s).toLowerCase().replace(/\s+|_/g, '');
  const idxJenis = headers.findIndex(h => ['jenispasir','jenis','pasir','aitem'].includes(norm(h)));
  const idxHarga = headers.findIndex(h => ['harga','hargajual'].includes(norm(h)));
  const idxRestan = headers.findIndex(h => ['restan','potongan','bonus','bonusrestan'].includes(norm(h)));
  return sheet.getRange(2, 1, lastRow - 1, lastCol).getValues().map(row => {
    const jenisPasir = idxJenis >= 0 ? row[idxJenis] : row[0];
    const hargaRaw = idxHarga >= 0 ? row[idxHarga] : row[1];
    const harga = (typeof hargaRaw === 'number') ? hargaRaw : (parseFloat(String(hargaRaw).replace(/[^0-9,.-]/g,'').replace(/\./g,'').replace(',', '.')) || 0);
    const restanRaw = idxRestan >= 0 ? row[idxRestan] : '';
    const restan = (typeof restanRaw === 'number') ? restanRaw : parseFloat(String(restanRaw).replace(',', '.'));
    const obj = { jenisPasir: jenisPasir, harga: harga };
    if (typeof restan === 'number' && isFinite(restan) && !isNaN(restan)) obj.restan = restan;
    return obj;
  });
}

// Dapatkan data driver berdasar proyek (tanpa fallback ke ADP)
function sales_getDriverDataByProject(project) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data driver (membutuhkan "driver_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const projectKey = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
  // Cache per proyek untuk data driver
  const _cache = CacheService.getScriptCache();
  const _key = 'driverData_' + projectKey;
  const _cached = _cache.get(_key);
  if (_cached) {
    try { return JSON.parse(_cached); } catch (e) {}
  }
  // Gunakan 'Driver_<ProjectKey>' tanpa fallback ke ADP
  let sheet = ss.getSheetByName('Driver_' + projectKey);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues().map(row => ({
    nama: row[0],
    noPol: row[1]
  }));
  _cache.put(_key, JSON.stringify(rows), 600);
  return rows;
}

// Dapatkan tujuan pengiriman berdasar proyek (fallback ke global Tujuan_Pengiriman bila sheet proyek belum ada)
function sales_getTujuanDataByProject(project) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data tujuan pengiriman (membutuhkan "penjualan_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const projectKey = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
  // Gunakan Tujuan_<ProjectKey>, fallback Tujuan_Pengiriman (global)
  let sheet = ss.getSheetByName('Tujuan_' + projectKey);
  if (!sheet) sheet = ss.getSheetByName('Tujuan_Pengiriman');
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  return sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().filter(Boolean);
}

// Tambah tujuan baru untuk proyek tertentu
function sales_addTujuan(project, tujuanBaru) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_add')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menambah tujuan (membutuhkan "penjualan_add").');
  }
  tujuanBaru = String(tujuanBaru || '').trim();
  if (!tujuanBaru) return { success: false, message: 'Tujuan tidak boleh kosong.' };

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const projectKey = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
  let sheet = ss.getSheetByName('Tujuan_' + projectKey);
  if (!sheet) {
    // Buat sheet baru dengan header standar jika belum ada
    sheet = ss.insertSheet('Tujuan_' + projectKey);
    sheet.getRange(1,1).setValue('Tujuan');
  }
  sheet.appendRow([tujuanBaru]);

  // Hapus cache tujuan untuk proyek ini
  const cache = CacheService.getScriptCache();
  cache.remove('tujuanData_' + projectKey);
  return { success: true, message: 'Tujuan berhasil ditambahkan.', tujuan: tujuanBaru };
}

// Tambah sejumlah tujuan sekaligus
function sales_addTujuanBatch(project, tujuanList) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_add')) {
    return { success: false, message: 'Akses ditolak. Anda tidak memiliki izin.' };
  }
  try {
    const items = Array.isArray(tujuanList) ? tujuanList.map(x => String(x || '').trim()).filter(Boolean) : [];
    if (items.length === 0) return { success: false, message: 'Tidak ada tujuan yang valid.' };
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const key = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
    let sheet = ss.getSheetByName('Tujuan_' + key);
    if (!sheet) {
      sheet = ss.insertSheet('Tujuan_' + key);
      sheet.getRange(1,1).setValue('Tujuan');
    }
    const rows = items.map(t => [t]);
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 1).setValues(rows);
    CacheService.getScriptCache().remove('tujuanData_' + key);
    return { success: true, count: rows.length };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Tambah sejumlah item harga untuk proyek (admin only)
function sales_addHargaItems(project, items) {
  const session = getActiveUserSession();
  const isAdmin = (session.role && String(session.role).toLowerCase() === 'admin');
  if (!isAdmin) return { success: false, message: 'Akses admin diperlukan untuk menambah harga.' };
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const key = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');
    const sheetName = 'Harga_Jual_' + key;
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1,1).setValue('JenisPasir');
      sheet.getRange(1,2).setValue('Harga');
      sheet.getRange(1,3).setValue('Restan');
    } else {
      // Pastikan kolom 'Restan' tersedia pada header
      const lastCol = sheet.getLastColumn();
      if (lastCol < 3) {
        sheet.getRange(1,3).setValue('Restan');
      } else {
        const headers = sheet.getRange(1,1,1, lastCol).getValues()[0].map(h => String(h).trim().toLowerCase());
        if (headers.indexOf('restan') === -1 && headers.indexOf('bonus') === -1 && headers.indexOf('bonusrestan') === -1) {
          sheet.getRange(1,3).setValue('Restan');
        }
      }
    }
    const clean = (Array.isArray(items) ? items : []).map(it => {
      const jenis = (it && it.jenisPasir) ? String(it.jenisPasir).trim() : '';
      const harga = (it && it.harga) ? Number(it.harga) : 0;
      const restan = (it && typeof it.restan !== 'undefined') ? Number(it.restan) : '';
      return jenis ? [jenis, harga, restan] : null;
    }).filter(Boolean);
    if (clean.length === 0) return { success: false, message: 'Item harga tidak valid.' };
    sheet.getRange(sheet.getLastRow() + 1, 1, clean.length, 3).setValues(clean);
    CacheService.getScriptCache().remove('hargaJualData_' + key);
    return { success: true, count: clean.length };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Ganti nama proyek (admin only)
function sales_renameProject(oldName, newName) {
  const session = getActiveUserSession();
  const isAdmin = (session.role && String(session.role).toLowerCase() === 'admin');
  if (!isAdmin) return { success: false, message: 'Akses admin diperlukan.' };
  const oldKey = normalizeProject_(oldName);
  const newKey = normalizeProject_(newName);
  if (!newKey) return { success: false, message: 'Nama proyek baru tidak valid.' };
  const oldNameStr = String(oldName || '').trim();
  const newNameStr = String(newName || '').trim();
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const tryRename = (from, to) => {
      const sh = ss.getSheetByName(from);
      if (sh) {
        if (ss.getSheetByName(to)) throw new Error('Sheet sudah ada: ' + to);
        sh.setName(to);
      }
    };
    // Harga
    tryRename('Harga_Jual_' + oldKey, 'Harga_Jual_' + newKey);
    // Driver
    tryRename('Driver_' + oldKey, 'Driver_' + newKey);
    // Tujuan
    tryRename('Tujuan_' + oldKey, 'Tujuan_' + newKey);

    // Update nilai proyek pada Daftar_Penjualan (kolom 18) yang cocok dengan oldName
    const salesSheet = ss.getSheetByName('Daftar_Penjualan');
    if (salesSheet && salesSheet.getLastRow() > 1 && salesSheet.getLastColumn() >= 18) {
      const rng = salesSheet.getRange(2, 18, salesSheet.getLastRow() - 1, 1);
      const vals = rng.getValues();
      let changed = false;
      for (let i=0;i<vals.length;i++) {
        if (String(vals[i][0]).trim() === oldNameStr) {
          vals[i][0] = newNameStr;
          changed = true;
        }
      }
      if (changed) rng.setValues(vals);
    }

    sales_renameMarginProject(ss, oldNameStr, newNameStr);

    const cache = CacheService.getScriptCache();
    cache.remove('hargaJualData_' + oldKey);
    cache.remove('hargaJualData_' + newKey);
    cache.remove('tujuanData_' + oldKey);
    cache.remove('tujuanData_' + newKey);

    return { success: true, projects: sales_listProjects(), project: newNameStr };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function sales_getMelData() {
  // Tetap periksa otorisasi pengguna
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data MEL penjualan (membutuhkan "penjualan_read").');
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Mel_Penjualan');
  
  // Nilai default jika sheet tidak ada atau kosong
  const defaults = {
    melops: { quester: 0, tronton: 0 },
    melman: { quester: 0, tronton: 0 },
    melckr: { quester: 0, tronton: 0 },
    kantor: { quester: 0, tronton: 0 }
  };

  if (!sheet) {
    return defaults;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return defaults;
  }

  // Mengambil header untuk menemukan indeks kolom 'Quester' dan 'Tronton'
  const headers = data[0].map(h => String(h).toLowerCase());
  const aitemIndex = headers.indexOf('aitem');
  const questerIndex = headers.indexOf('quester');
  const trontonIndex = headers.indexOf('tronton');

  // Validasi jika kolom yang dibutuhkan tidak ada
  if (aitemIndex === -1 || questerIndex === -1 || trontonIndex === -1) {
      throw new Error("Struktur sheet 'Mel_Penjualan' tidak sesuai. Pastikan kolom 'Aitem', 'Quester', dan 'Tronton' ada.");
  }

  // Proses data baris demi baris
  const result = data.slice(1).reduce((acc, row) => {
    // Mengubah 'Mel.OPS' menjadi 'melops' sebagai kunci
    const key = String(row[aitemIndex]).toLowerCase().replace(/\s/g, '').replace('.', '');
    
    // Pastikan kunci ada di object 'acc' sebelum diisi
    if (acc.hasOwnProperty(key)) {
      acc[key] = {
        quester: parseFloat(row[questerIndex]) || 0,
        tronton: parseFloat(row[trontonIndex]) || 0
      };
    }
    return acc;
  }, { ...defaults }); // Inisialisasi dengan struktur default

  return result;
}

/**
 * Membaca konfigurasi MEL khusus per proyek, fallback ke global Mel_Penjualan bila sheet proyek tidak ada.
 */
function sales_getMelDataByProject(project) {
  // Otorisasi
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data MEL penjualan (membutuhkan "penjualan_read").');
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const key = normalizeProject_(project || 'PT_ADP_YOGYAKARTA');

  // Coba sheet khusus proyek; jika tidak ada, gunakan global
  let sheet = ss.getSheetByName('Mel_Penjualan_' + key);
  if (!sheet) sheet = ss.getSheetByName('Mel_Penjualan');

  const defaults = {
    melops: { quester: 0, tronton: 0 },
    melman: { quester: 0, tronton: 0 },
    melckr: { quester: 0, tronton: 0 },
    kantor: { quester: 0, tronton: 0 }
  };
  if (!sheet) return defaults;

  const data = sheet.getDataRange().getValues();
  if (!data || data.length <= 1) return defaults;

  const headers = data[0].map(h => String(h).toLowerCase());
  const aitemIndex   = headers.indexOf('aitem');
  const questerIndex = headers.indexOf('quester');
  const trontonIndex = headers.indexOf('tronton');
  if (aitemIndex === -1 || questerIndex === -1 || trontonIndex === -1) {
    throw new Error("Struktur sheet MEL tidak sesuai. Kolom 'Aitem', 'Quester', 'Tronton' wajib ada.");
  }

  const result = { ...defaults };
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const keyName = String(row[aitemIndex]).toLowerCase().replace(/\s/g,'').replace('.', '');
    if (result.hasOwnProperty(keyName)) {
      result[keyName] = {
        quester: parseFloat(row[questerIndex]) || 0,
        tronton: parseFloat(row[trontonIndex]) || 0
      };
    }
  }
  return result;
}

// Mengembalikan daftar proyek yang tersedia berdasarkan sheet harga
function sales_listProjects() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheets = ss.getSheets().map(s => s.getSheetName());
    const projects = new Set();
    // 'Harga_Jual_*' -> nama proyek setelah prefix
    sheets.forEach(name => {
      const m = name.match(/^Harga_Jual_(.+)$/);
      if (m && m[1]) projects.add(m[1]);
    });
    // Pastikan 'Umum' jika ada harga umum
    if (sheets.indexOf('Harga_Jual_Umum') !== -1) projects.add('Umum');
    // Jika kosong, minimal kembalikan PT_ADP_YOGYAKARTA sebagai pilihan default
    if (projects.size === 0) {
      projects.add('PT_ADP_YOGYAKARTA');
    }
    return Array.from(projects);
  } catch (e) {
    return ['PT_ADP_YOGYAKARTA'];
  }
}

// Normalisasi nama proyek ke key aman (huruf/angka/underscore)
function normalizeProject_(project) {
  const p = String(project || '').trim();
  if (!p) return 'PT_ADP_YOGYAKARTA';
  const norm = p.replace(/\s+/g, '_').replace(/[^A-Za-z0-9_]/g, '');
  return norm;
}

// Tambah proyek baru: buat sheet harga/driver/tujuan untuk proyek tersebut jika belum ada

function sales_addProject(projectName, options) {
  const session = getActiveUserSession();
  const isAdmin = (session.role && String(session.role).toLowerCase() === 'admin');
  if (!isAdmin) {
    return { success: false, message: 'Akses admin diperlukan untuk menambah proyek.' };
  }
  const name = String(projectName || '').trim();
  if (!name) return { success: false, message: 'Nama proyek tidak boleh kosong.' };
  const key = normalizeProject_(name);
  const marginItemsInput = options && options.marginItems;

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    // Harga
    const hargaSheetName = 'Harga_Jual_' + key;
    let hargaSheet = ss.getSheetByName(hargaSheetName);
    if (!hargaSheet) {
      hargaSheet = ss.insertSheet(hargaSheetName);
      hargaSheet.getRange(1,1).setValue('JenisPasir');
      hargaSheet.getRange(1,2).setValue('Harga');
      hargaSheet.getRange(1,3).setValue('Restan');
    } else {
      const lastCol = hargaSheet.getLastColumn();
      if (lastCol < 3) hargaSheet.getRange(1,3).setValue('Restan');
    }

    // Driver
    const driverSheetName = 'Driver_' + key;
    let driverSheet = ss.getSheetByName(driverSheetName);
    if (!driverSheet) {
      driverSheet = ss.insertSheet(driverSheetName);
      driverSheet.getRange(1,1).setValue('Nama');
      driverSheet.getRange(1,2).setValue('NoPol');
    }

    // Tujuan
    const tujuanSheetName = 'Tujuan_' + key;
    let tujuanSheet = ss.getSheetByName(tujuanSheetName);
    if (!tujuanSheet) {
      tujuanSheet = ss.insertSheet(tujuanSheetName);
      tujuanSheet.getRange(1,1).setValue('Tujuan');
    }


    // MEL per proyek
    const melSheetName = 'Mel_Penjualan_' + key;
    let melSheet = ss.getSheetByName(melSheetName);
    if (!melSheet) {
      melSheet = ss.insertSheet(melSheetName);
      melSheet.getRange(1,1,1,3).setValues([['Aitem','Quester','Tronton']]);
    }
    // Isi awal dari options.melConfig (jika ada) atau copy dari global
    (function initMel(){
      const mel = options && options.melConfig;
      const rows = [];
      const push = function(label, obj){ rows.push([label, Number(obj && obj.quester) || 0, Number(obj && obj.tronton) || 0]); };
      if (mel) {
        push('Mel.OPS', mel.melops);
        push('Mel.Man', mel.melman);
        push('Mel.CKR', mel.melckr);
        push('Kantor',  mel.kantor);
        if (rows.length) melSheet.getRange(2,1,rows.length,3).setValues(rows);
      } else {
        const global = ss.getSheetByName('Mel_Penjualan');
        if (global && global.getLastRow() > 1) {
          const vals = global.getRange(2,1,global.getLastRow()-1,3).getValues();
          melSheet.getRange(2,1,vals.length,3).setValues(vals);
        } else {
          melSheet.getRange(2,1,4,3).setValues([
            ['Mel.OPS',0,0],
            ['Mel.Man',0,0],
            ['Mel.CKR',0,0],
            ['Kantor', 0,0]
          ]);
        }
      }
    })();

    sales_replaceMarginItems(ss, name, marginItemsInput);

    // Clear cache terkait proyek ini
    const cache = CacheService.getScriptCache();
    cache.remove('hargaJualData_' + key);
    cache.remove('tujuanData_' + key);
    cache.remove('melHarga_' + key);

    // Kembalikan daftar proyek terbaru juga
    const projects = sales_listProjects();
    return { success: true, project: name, key: key, projects: projects };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}



function sales_normalizeMarginItems(input) {
  if (!input) return [];
  const source = Array.isArray(input) ? input : [input];
  const result = [];
  source.forEach(item => {
    if (!item) return;
    const jenisRaw = item.jenisPasir || item.jenis || item.nama || item.name || '';
    const jenis = String(jenisRaw || '').trim();
    if (!jenis) return;
    let margin = item.margin;
    if (margin === null || margin === undefined) margin = item.value;
    if (margin === null || margin === undefined) return;
    if (typeof margin === 'string') {
      const cleaned = margin.replace(/[^0-9,.-]/g, '').replace(',', '.');
      if (!cleaned) return;
      margin = parseFloat(cleaned);
    } else {
      margin = Number(margin);
    }
    if (!isFinite(margin) || isNaN(margin)) return;
    result.push({ jenisPasir: jenis, margin: Math.round(margin) });
  });
  return result;
}

function sales_replaceMarginItems(ss, projectName, items) {
  if (!ss) return;
  const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, 3).setValues([[ 'Project', 'Jenis', 'Margin' ]]);
  }
  const lastCol = sheet.getLastColumn();
  if (lastCol < 3) {
    sheet.getRange(1, 1, 1, 3).setValues([[ 'Project', 'Jenis', 'Margin' ]]);
  } else {
    const header = sheet.getRange(1, 1, 1, Math.max(lastCol, 3)).getValues()[0];
    if (String(header[0] || '').trim().toLowerCase() !== 'project') sheet.getRange(1,1).setValue('Project');
    if (String(header[1] || '').trim().toLowerCase() !== 'jenis') sheet.getRange(1,2).setValue('Jenis');
    if (String(header[2] || '').trim().toLowerCase() !== 'margin') sheet.getRange(1,3).setValue('Margin');
  }

  const targetName = String(projectName || '').trim();
  if (!targetName) return;
  const targetKey = targetName.toLowerCase();

  const normalizedItems = sales_normalizeMarginItems(items);
  const lastRow = sheet.getLastRow();
  let keepRows = [];
  if (lastRow > 1) {
    const count = lastRow - 1;
    const rng = sheet.getRange(2, 1, count, 3);
    const data = rng.getValues();
    keepRows = data.filter(row => {
      const label = String(row[0] || '').trim();
      return label && label.toLowerCase() !== targetKey;
    });
    rng.clearContent();
  }

  const newRows = normalizedItems.map(item => [targetName, item.jenisPasir, item.margin]);
  const finalRows = keepRows.concat(newRows);
  if (finalRows.length) {
    sheet.getRange(2, 1, finalRows.length, 3).setValues(finalRows);
  }
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('lr_margin_cfg_v2');
    cache.remove('lr_margin_cfg');
  } catch (err) {}
}

function sales_renameMarginProject(ss, oldName, newName) {
  if (!ss) return;
  const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const oldKey = String(oldName || '').trim().toLowerCase();
  const newLabel = String(newName || '').trim();
  if (!oldKey || !newLabel) return;
  const rng = sheet.getRange(2, 1, lastRow - 1, 3);
  const data = rng.getValues();
  let updated = false;
  for (let i = 0; i < data.length; i++) {
    const label = String(data[i][0] || '').trim().toLowerCase();
    if (label === oldKey) {
      data[i][0] = newLabel;
      updated = true;
    }
  }
  if (updated) {
    rng.setValues(data);
    try {
      const cache = CacheService.getScriptCache();
      cache.remove('lr_margin_cfg_v2');
      cache.remove('lr_margin_cfg');
    } catch (err) {}
  }
}


function sales_getNextNoNota() {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mendapatkan nomor nota penjualan berikutnya (membutuhkan "penjualan_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Penjualan');
  if (!sheet) return 1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  const lastNoNota = sheet.getRange(lastRow, 1).getValue();
  return !isNaN(parseInt(lastNoNota)) ? parseInt(lastNoNota) + 1 : 1;
}


// --- CRUD Operations ---

function sales_addNewData(formData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_add')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menambah data penjualan (membutuhkan "penjualan_add").');
  }
  try {
    const volNum = parseFloat(formData && formData.volume) || 0;
    if (volNum <= 0) {
      return { success: false, message: 'Volume harus lebih dari 0.' };
    }
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Penjualan');
    if (!sheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');
    sales_ensureSalesSheetSchema_(sheet);
    const resolver = margin_createResolver();
    const nextNoNota = sales_getNextNoNota();
    const tanggalMuat = new Date(formData.tanggal + 'T' + formData.jamMuat);
    const volumeRounded = sales_round1(formData.volume);
    const invoiceNumber = formData && formData.nomorInvoice != null ? String(formData.nomorInvoice).trim() : '';
    const newRow = [
      nextNoNota,
      formData.jenisPasir,
      tanggalMuat,
      formData.namaDriver,
      formData.noPol,
      tanggalMuat,
      formData.tujuan,
      volumeRounded,
      formData.harga,
      formData.total,
      formData.melops,
      formData.melman,
      formData.melckr,
      formData.kantor,
      formData.mandor,
      '',
      '',
      formData.project || '',
      invoiceNumber
    ];
    const marginSnapshot = sales_computeMarginSnapshot_(resolver, formData.project || '', formData.jenisPasir, tanggalMuat, volumeRounded);
    newRow.push(marginSnapshot.perUnit);
    newRow.push(marginSnapshot.total);
    sheet.appendRow(newRow);
    // Log konsumsi restan (bonus) OUT berdasarkan konfigurasi Harga Jual
    try {
      sales_applyBonusRestanAndLog(
        nextNoNota,
        newRow[2], // tanggal (Date)
        formData.project || 'PT_ADP_YOGYAKARTA',
        formData.jenisPasir
      );
    } catch (e) {}
    try { const _c = CacheService.getScriptCache(); _c.remove('penjualan_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600);} catch (e) {}
    return { success: true, message: 'Data penjualan berhasil ditambahkan.', noNota: newRow[0] };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function sales_updateData(noNota, formData) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_edit')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mengedit data penjualan (membutuhkan "penjualan_edit").');
  }
  try {
    const volNum = parseFloat(formData && formData.volume) || 0;
    if (volNum <= 0) {
      return { success: false, message: 'Volume harus lebih dari 0.' };
    }
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Penjualan');
    if (!sheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');
    sales_ensureSalesSheetSchema_(sheet);
    const resolver = margin_createResolver();
    const noNotaColumn = sheet.getRange('A:A').getValues();
    let rowIndex = -1;
    for (let i = 0; i < noNotaColumn.length; i++) {
      if (noNotaColumn[i][0] == noNota) { rowIndex = i; break; }
    }
    if (rowIndex === -1) {
      return { success: false, message: 'Data dengan No. Nota ' + noNota + ' tidak ditemukan.' };
    }
    const rowToUpdate = rowIndex + 1;
    const lastCol = sheet.getLastColumn();
    const existingData = sheet.getRange(rowToUpdate, 1, 1, Math.max(SALES_SHEET_MIN_COLUMNS, lastCol)).getValues()[0];
    const existingStatusPdf = existingData[15] || '';
    const existingLinkPdf = existingData[16] || '';
    const existingProject = existingData[17] || '';
    const existingInvoice = existingData[SALES_INVOICE_INDEX] || '';
    const existingJenisPasir = existingData[1] || '';
    const existingTanggal = existingData[2] || null;
    const tanggalMuat = new Date(formData.tanggal + 'T' + formData.jamMuat);
    const volumeRounded = sales_round1(formData.volume);
    const projectValue = formData.project || existingProject || '';
    const invoiceValue = formData && formData.nomorInvoice != null ? String(formData.nomorInvoice).trim() : existingInvoice;
    const rowData = [
      noNota,
      formData.jenisPasir,
      tanggalMuat,
      formData.namaDriver,
      formData.noPol,
      tanggalMuat,
      formData.tujuan,
      volumeRounded,
      formData.harga,
      formData.total,
      formData.melops,
      formData.melman,
      formData.melckr,
      formData.kantor,
      formData.mandor,
      existingStatusPdf,
      existingLinkPdf,
      projectValue,
      invoiceValue
    ];
    const marginSnapshot = sales_computeMarginSnapshot_(resolver, projectValue, formData.jenisPasir, tanggalMuat, volumeRounded);
    const tailSource = existingData.length > SALES_MARGIN_TOTAL_INDEX + 1 ? existingData.slice(SALES_MARGIN_TOTAL_INDEX + 1) : [];
    const tail = tailSource.map(v => (v === undefined ? '' : v));
    const rowToWrite = rowData.concat([marginSnapshot.perUnit, marginSnapshot.total], tail);
    sheet.getRange(rowToUpdate, 1, 1, rowToWrite.length).setValues([rowToWrite]);
    // Jika terjadi perubahan yang mempengaruhi bonus restan, lakukan revert dan apply ulang
    try {
      const newJenis = formData.jenisPasir;
      const newProj = projectValue || 'PT_ADP_YOGYAKARTA';
      const newTanggal = rowData[2];
      const changedJenis = String(existingJenisPasir || '').toLowerCase() !== String(newJenis || '').toLowerCase();
      const changedProj = String(existingProject || '').toLowerCase() !== String(newProj || '').toLowerCase();
      if (changedJenis || changedProj) {
        // Kembalikan (IN) bonus restan sebelumnya
        sales_revertBonusRestan(noNota, existingTanggal, existingProject || 'PT_ADP_YOGYAKARTA', existingJenisPasir);
        // Terapkan (OUT) bonus restan baru
        sales_applyBonusRestanAndLog(noNota, newTanggal, newProj, newJenis);
      }
    } catch (e) {}
    try { const _c = CacheService.getScriptCache(); _c.remove('penjualan_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600);} catch (e) {}
    return { success: true, message: 'Data berhasil diperbarui.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function sales_deleteData(noNota) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus data penjualan (membutuhkan "penjualan_delete").');
  }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Penjualan');
    if (!sheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');

    // Mengambil semua No. Nota untuk mencari baris
    const noNotaColumn = sheet.getRange("A:A").getValues();
    let rowIndex = -1;
    for (let i = 0; i < noNotaColumn.length; i++) {
      if (noNotaColumn[i][0] == noNota) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex === -1) {
      return { success: false, message: `Data dengan No. Nota ${noNota} tidak ditemukan.` };
    }
    
    // Ambil data lama sebelum hapus untuk revert restan
    const existingRow = sheet.getRange(rowIndex + 1, 1, 1, Math.max(SALES_SHEET_MIN_COLUMNS, sheet.getLastColumn())).getValues()[0];
    const exTanggal = existingRow[2];
    const exJenis = existingRow[1];
    const exProject = existingRow[17] || 'PT_ADP_YOGYAKARTA';
    // Revert konsumsi restan (IN) sebelum menghapus baris
    try { sales_revertBonusRestan(noNota, exTanggal, exProject, exJenis); } catch (e) {}
    sheet.deleteRow(rowIndex + 1);
    // Invalidate cache daftar penjualan
    try { const _c = CacheService.getScriptCache(); _c.remove('penjualan_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: 'Data berhasil dihapus.', deletedNoNota: noNota };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- PDF Generation ---

function sales_backfillMarginSnapshot(maxRows) {
  const session = getActiveUserSession();
  if (!session || !isAuthorized(session.role, 'penjualan_edit')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk memperbarui snapshot margin penjualan (membutuhkan "penjualan_edit").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Penjualan');
  if (!sheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');
  sales_ensureSalesSheetSchema_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { success: true, updated: 0, totalRows: 0 };
  }
  const lastCol = Math.max(SALES_SHEET_MIN_COLUMNS, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const resolver = margin_createResolver();
  const limitNum = parseInt(maxRows, 10);
  const cap = (limitNum && limitNum > 0) ? limitNum : values.length;
  let updated = 0;
  for (let i = 0; i < values.length && updated < cap; i++) {
    const row = values[i];
    const perUnitExisting = margin_coerceNumber(row[SALES_MARGIN_PER_UNIT_INDEX]);
    const totalExisting = margin_coerceNumber(row[SALES_MARGIN_TOTAL_INDEX]);
    if (perUnitExisting !== null && totalExisting !== null) continue;
    const project = row[17] || '';
    const jenis = row[1] || '';
    const tanggal = row[2];
    const volume = margin_coerceNumber(row[7]) || 0;
    const snapshot = sales_computeMarginSnapshot_(resolver, project, jenis, tanggal, volume);
    sheet.getRange(i + 2, SALES_MARGIN_PER_UNIT_INDEX + 1, 1, 2).setValues([[ snapshot.perUnit, snapshot.total ]]);
    updated++;
  }
  try { if (typeof margin_clearCache === 'function') margin_clearCache(); } catch (err) {}
  return { success: true, updated: updated, totalRows: values.length };
}
function sales_getInvoiceHtml(noNota) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk membuat HTML invoice penjualan (membutuhkan "penjualan_read").');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Penjualan');
  const data = sheet.getDataRange().getValues();
  const salesDataRow = data.find(row => row[0] == noNota);
  if (!salesDataRow) {
    return { success: false, message: 'Data tidak ditemukan.' };
  }

  const salesDataForPdf = {
      noNota: salesDataRow[0],
      jenisPasir: salesDataRow[1],
      tanggal: sales_formatDate(salesDataRow[2]), 
      namaDriver: salesDataRow[3],
      noPol: salesDataRow[4],
      jamMuat: sales_formatTime(salesDataRow[5]), 
      tujuan: salesDataRow[6],
      volume: (parseFloat(salesDataRow[7]) || 0).toFixed(1).replace('.',','),
      harga: sales_formatRupiahServer(salesDataRow[8]),
      total: sales_formatRupiahServer(salesDataRow[9]),
      mandor: salesDataRow[14],
      // Display project with spaces; sheet/stored value may use underscores
      project: String(salesDataRow[17] || 'PT_ADP_YOGYAKARTA').replace(/_/g,' '),
      isADP: (function(){ var p = (salesDataRow[17] || 'PT_ADP_YOGYAKARTA').toString(); return /adp/i.test(p) || /pt\s*adp/i.test(p); })()
  };
  const htmlTemplate = HtmlService.createTemplateFromFile('PenjualanInvoiceTemplate');
  htmlTemplate.data = salesDataForPdf;
  const invoiceHtml = htmlTemplate.evaluate().getContent();
  return { success: true, html: invoiceHtml };
}

function sales_savePdfInvoice(noNota) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'penjualan_pdf_create')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menyimpan PDF invoice penjualan (membutuhkan "penjualan_pdf_create").');
  }
  try {
    const htmlResult = sales_getInvoiceHtml(noNota);
    if (!htmlResult.success) return htmlResult;

    const folder = DriveApp.getFolderById(PENJUALAN_INVOICE_FOLDER_ID);
    const pdfName = `Invoice_Penjualan_NoNota_${noNota}.pdf`;
    
    const blob = Utilities.newBlob(htmlResult.html, MimeType.HTML, pdfName).getAs(MimeType.PDF);
    
    const pdfFile = folder.createFile(blob.setName(pdfName));
    const pdfUrl = pdfFile.getUrl();

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Penjualan');
    if (!sheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');

    // Mengambil semua No. Nota untuk mencari baris
    const noNotaColumn = sheet.getRange("A:A").getValues();
    let rowIndex = -1;
    for (let i = 0; i < noNotaColumn.length; i++) {
      if (noNotaColumn[i][0] == noNota) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex !== -1) {
      // Mengambil seluruh baris untuk menghindari overwrite data lain
      const rowData = sheet.getRange(rowIndex + 1, 1, 1, sheet.getLastColumn()).getValues()[0];
      rowData[15] = 'PDF Dibuat'; // Kolom Status PDF (indeks 15)
      rowData[16] = pdfUrl;     // Kolom Link PDF (indeks 16)
      sheet.getRange(rowIndex + 1, 1, 1, rowData.length).setValues([rowData]);
    }
    // Invalidate cache daftar penjualan agar status PDF terbarui
    try { const _c = CacheService.getScriptCache(); _c.remove('penjualan_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600); } catch (e) {}

    // --- PERUBAHAN UTAMA DIMULAI DI SINI ---
    // Hitung nomor nota berikutnya setelah semua proses selesai.
    const nextNoNota = sales_getNextNoNota(); 
    
    // Kembalikan nomor nota berikutnya dalam respons.
    return { 
      success: true, 
      message: 'PDF berhasil dibuat dan link disimpan.', 
      pdfUrl: pdfUrl,
      nextNoNota: nextNoNota // Tambahkan properti ini
    };
    // --- PERUBAHAN UTAMA SELESAI ---

  } catch (e) {
    return { success: false, message: 'Gagal membuat PDF: ' + e.toString() };
  }
}

// --- Helper Functions (Tambahan jika diperlukan) ---
function parseDateFromString(dateString) { // dd/MM/yyyy
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split('/');
  if (parts.length === 3) {
    // new Date(year, monthIndex, day)
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return null;
}

function calculateMelCokerSummary(salesData) {
  let melCokerLess15 = 0;
  let melCokerGreater15 = 0;

  if (salesData && salesData.length > 0) {
    salesData.forEach(row => {
      const volume = parseFloat(row.volume) || 0; // Pastikan volume adalah angka
      const melckrValue = parseFloat(row.melckr || '0'); // Pastikan melckr adalah angka

      if (volume <= 15) {
        melCokerLess15 += melckrValue;
      } else {
        melCokerGreater15 += melckrValue;
      }
    });
  }
  return {
    melCokerLess15: melCokerLess15,
    melCokerGreater15: melCokerGreater15
  };
}

function getUniqueMandorNames() {
  let allSales = sales_getAllSalesData();

  if (!allSales || allSales.length === 0) {
    return [];
  }

  const mandorNames = new Set();
  allSales.forEach(row => {
    const mandor = String(row.mandor || '').trim();
    if (mandor) {
      mandorNames.add(mandor);
    }
  });
  return Array.from(mandorNames).sort();
}

/**
 * Mengembalikan daftar nama mandor unik untuk sebuah proyek tertentu.
 * Jika project kosong/null, perilaku sama seperti getUniqueMandorNames().
 */
function getUniqueMandorNamesByProject(project) {
  let allSales = sales_getAllSalesData();
  if (!allSales || allSales.length === 0) return [];

  const proj = String(project || '').trim();
  if (proj) {
    allSales = allSales.filter(row => {
      const rp = String(row.project || '').trim();
      return normalizeProject_(rp) === normalizeProject_(proj);
    });
  }
  const mandorNames = new Set();
  allSales.forEach(row => {
    const mandor = String(row.mandor || '').trim();
    if (mandor) mandorNames.add(mandor);
  });
  return Array.from(mandorNames).sort();
}

function getFilteredSalesData(startDateString, endDateString, mandorName, project) {
  let allSales = sales_getAllSalesData();

  if (!allSales || allSales.length === 0) {
    return {
      salesData: [],
      summaryMelCoker: { melCokerLess15: sales_formatRupiahServer(0), melCokerGreater15: sales_formatRupiahServer(0) }
    };
  }
  const partsStart = startDateString.split('-');
  const startDate = new Date(parseInt(partsStart[2]), parseInt(partsStart[1]) - 1, parseInt(partsStart[0]));
  
  const partsEnd = endDateString.split('-');
  const endDate = new Date(parseInt(partsEnd[2]), parseInt(partsEnd[1]) - 1, parseInt(partsEnd[0]));
  
  endDate.setHours(23, 59, 59, 999);
    
  const filteredData = allSales.filter(row => {
    // PERBAIKAN 3: Pastikan parsing row.tanggal juga sesuai dengan format "dd/MM/yyyy" yang disimpan di sheet
    // dan bandingkan dengan operator inklusif (>= dan <=)
    if (!row.tanggal) {
        console.warn("Row missing 'tanggal' property:", row);
        return false; // Lewati baris tanpa tanggal
    }
    const rowParts = String(row.tanggal).split('/'); // Asumsi format di sheet adalah dd/MM/yyyy
    const rowDate = new Date(parseInt(rowParts[2]), parseInt(rowParts[1]) - 1, parseInt(rowParts[0])); 
    
    const rowMandor = String(row.mandor || '').trim();

    // Pastikan perbandingan tanggal inklusif
    const dateMatch = rowDate.getTime() >= startDate.getTime() && rowDate.getTime() <= endDate.getTime();
    const mandorMatch = !mandorName || mandorName === "" || rowMandor === mandorName;

    // Filter proyek (opsional)
    const projParam = String(project || '').trim();
    const rowProject = String(row.project || '').trim();
    const projectMatch = !projParam || normalizeProject_(rowProject) === normalizeProject_(projParam);

    return dateMatch && mandorMatch && projectMatch;
  });

  // Bagian sorting dan formatting rupiah sudah benar, tidak perlu diubah
  filteredData.sort((a, b) => {
    const partsA = a.tanggal.split('/');
    const dateA = new Date(parseInt(partsA[2]), parseInt(partsA[1]) - 1, parseInt(partsA[0]));

    const partsB = b.tanggal.split('/');
    const dateB = new Date(parseInt(partsB[2]), parseInt(partsB[1]) - 1, parseInt(partsB[0]));

    if (dateA.getTime() !== dateB.getTime()) {
      return dateA.getTime() - dateB.getTime();
    }
    const notaA = String(a.noNota || '');
    const notaB = String(b.noNota || '');
    return notaA.localeCompare(notaB);
  });
  const result = filteredData.map(row => {
    const newRow = { ...row };
    newRow.melops = sales_formatRupiahServer(parseFloat(newRow.melops || 0));
    newRow.melman = sales_formatRupiahServer(parseFloat(newRow.melman || 0));
    newRow.melckr = sales_formatRupiahServer(parseFloat(newRow.melckr || 0));

    return newRow;
  });

  const melCokerSummary = calculateMelCokerSummary(filteredData); // Hitung ringkasan Mel. Coker
  return {
    salesData: result, // Data tabel utama
    summaryMelCoker: { // Ringkasan Mel. Coker
      melCokerLess15: sales_formatRupiahServer(melCokerSummary.melCokerLess15),
      melCokerGreater15: sales_formatRupiahServer(melCokerSummary.melCokerGreater15)
    }
  };
}

function getJenisPasirOptions() {
  try {
    const hargaJualData = sales_getHargaJualData();
    const uniqueJenisPasir = [...new Set(hargaJualData.map(item => item.jenisPasir).filter(jp => jp))];
    return uniqueJenisPasir.sort();
  } catch (error) {
    return [];
  }
}

function getLaporanPenjualanData(startDateString, endDateString, filterJenisPasir, project) {
  try {
    let allSales = sales_getAllSalesData(); // Fungsi ini sudah ada dan mengambil semua data penjualan
    let filteredSales = allSales;
    let message = null;

    // Jika tidak ada tanggal yang diberikan, default ke hari ini
    if (!startDateString) {
        const today = new Date();
        startDateString = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
        endDateString = startDateString;
    }
    
    // Parse tanggal awal dan akhir
    const startDate = new Date(startDateString);
    startDate.setHours(0, 0, 0, 0); // Set ke awal hari

    // Jika endDateString tidak ada, samakan dengan startDateString
    const endDate = endDateString ? new Date(endDateString) : new Date(startDateString);
    endDate.setHours(23, 59, 59, 999); // Set ke akhir hari

    // 1. Filter berdasarkan rentang tanggal
    filteredSales = filteredSales.filter(item => {
        if (!item.tanggal) return false;
        const itemDate = parseDateFromString(item.tanggal); // Menggunakan helper 'dd/MM/yyyy' -> Date
        return itemDate && itemDate.getTime() >= startDate.getTime() && itemDate.getTime() <= endDate.getTime();
    });

    // 2. Filter berdasarkan jenis pasir jika ada
    if (filterJenisPasir && filterJenisPasir !== "") {
      filteredSales = filteredSales.filter(item => item.jenisPasir === filterJenisPasir);
    }

    // 3. Filter berdasarkan proyek jika ada (bandingkan setelah normalisasi)
    const proj = (project || '').toString().trim();
    if (proj) {
      filteredSales = filteredSales.filter(item => normalizeProject_(String(item.project || '')) === normalizeProject_(proj));
    }

    // Beri pesan jika tidak ada data ditemukan setelah filter
    if (filteredSales.length === 0) {
        message = "Tidak ada data penjualan yang ditemukan untuk kriteria yang dipilih.";
    }
    
    // Urutkan data berdasarkan tanggal (terbaru dulu) dan nomor nota
    filteredSales.sort((a, b) => {
      const dateA = parseDateFromString(a.tanggal);
      const dateB = parseDateFromString(b.tanggal);
      if (dateA && dateB) {
        if (dateB.getTime() !== dateA.getTime()) {
          return dateB.getTime() - dateA.getTime();
        }
      }
      return (parseInt(b.noNota) || 0) - (parseInt(a.noNota) || 0);
    });

    return { data: filteredSales, message: message };

  } catch (error) {
    return { data: [], message: "Terjadi kesalahan server: " + error.message };
  }
}

function exportToSpreadsheetServer_Penjualan(tableData, reportTypeTitle, overallPeriodTitle, project) {
  try {
    if (!tableData || tableData.length === 0) {
      return { success: false, message: "Tidak ada data untuk diekspor." };
    }

    // Bentuk nama file: REKAP PENJUALAN - PERIODE - NAMA PROYEK (spasi dipertahankan)
    const safe = (s) => String(s || '')
      .replace(/[\\/:*?"<>|]+/g, '')
      .replace(/\s+/g, ' ')
      .trim();
    const periodLabel = safe(overallPeriodTitle);
    const projLabel = safe(project);
    const spreadsheetName = `REKAP PENJUALAN - ${periodLabel}${projLabel ? ' - ' + projLabel : ''}`;

    const ss = SpreadsheetApp.create(spreadsheetName);

    try {
      if (typeof LAPORAN_PENJUALAN_FOLDER_ID !== 'undefined' && LAPORAN_PENJUALAN_FOLDER_ID) {
        const folder = DriveApp.getFolderById(LAPORAN_PENJUALAN_FOLDER_ID);
        DriveApp.getFileById(ss.getId()).moveTo(folder);
      }
    } catch (folderError) {
    }

    const groupedData = tableData.reduce((acc, item) => {
      const date = item.tanggal; 
      if (!acc[date]) {
        acc[date] = [];
      }
      acc[date].push(item);
      return acc;
    }, {});

    const sortedDates = Object.keys(groupedData).sort((a, b) => {
        const dateA = parseDateFromStringGS(a); 
        const dateB = parseDateFromStringGS(b);
        return dateA.getTime() - dateB.getTime(); 
    });

    let firstSheet = true;
    const headersPenjualan = ["NO.", "DEPO", "TANGGAL", "NAMA DRIVER", "NOPOL.", "JAM MUAT", "TUJUAN", "NO. NOTA", "VOL (mÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â³)", "HARGA /mÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â³", "TOTAL"];
    const numColsPenjualan = headersPenjualan.length;

    // Definisikan indeks kolom untuk penataan teks dan lebar kolom
    const colIndexNo = headersPenjualan.indexOf("NO.") + 1;
    const colIndexJamMuat = headersPenjualan.indexOf("JAM MUAT") + 1;
    const colIndexNoNota = headersPenjualan.indexOf("NO. NOTA") + 1;
    const colIndexVol = headersPenjualan.indexOf("VOL (mÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â³)") + 1; // Mendapatkan indeks kolom VOL

    // Definisikan format rupiah tanpa desimal
    const currencyFormat = '"Rp"#,##0';


    for (const dateKey of sortedDates) {
      const dailyData = groupedData[dateKey];
      const sheetName = dateKey.replace(/\//g, "-"); 
      let sheet;

      if (firstSheet) {
        sheet = ss.getSheetByName("Sheet1");
        if (sheet) {
          sheet.setName(sheetName);
        } else {
          sheet = ss.insertSheet(sheetName);
        }
        firstSheet = false;
      } else {
        sheet = ss.insertSheet(sheetName);
      }
      
      sheet.clear(); 
      sheet.setHiddenGridlines(true); // Sembunyikan garis kisi
      let currentRow = 1;

      // 1. Judul Laporan Utama (tanpa border)
      let titleRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      titleRange.setValue(reportTypeTitle).setFontWeight("bold").setFontSize(14).setHorizontalAlignment("center");
      titleRange.mergeAcross();
      // Pastikan tidak ada border
      titleRange.setBorder(false, false, false, false, false, false); 
      currentRow++;
      
      // 2. Tanggal Data (tanpa border)
      let dateTitleRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      dateTitleRange.setValue(`Tanggal Data: ${dateKey}`).setFontSize(12).setHorizontalAlignment("center");
      dateTitleRange.mergeAcross();
      // Pastikan tidak ada border
      dateTitleRange.setBorder(false, false, false, false, false, false);
      currentRow++;
      currentRow++; // Spasi setelah judul tanggal

      let totalVolKering = 0, grandTotalKering = 0;
      let totalVolKombor = 0, grandTotalKombor = 0;
      let noKering = 1, noKombor = 1;

      const dataKering = dailyData.filter(d => d.jenisPasir && String(d.jenisPasir).toLowerCase() === 'pasir kering');
      const dataKombor = dailyData.filter(d => d.jenisPasir && String(d.jenisPasir).toLowerCase() === 'pasir kombor');
      
      // --- PASIR KERING --- (tanpa border)
      const pasirKeringTitleRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      pasirKeringTitleRange.mergeAcross().setValue("PASIR KERING").setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");
      // Pastikan tidak ada border
      pasirKeringTitleRange.setBorder(false, false, false, false, false, false);
      currentRow++;

      // Header tabel Pasir Kering (dengan border hitam)
      let headerRangeKering = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      headerRangeKering.setValues([headersPenjualan]).setBackground("#e0e0e0").setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
      headerRangeKering.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      currentRow++;

      if (dataKering.length > 0) {
        const dataRowsKering = dataKering.map(item => {
          const vol = Math.round(((parseFloat(item.volume) || 0) * 10)) / 10;
          const harga = parseFloat(item.harga) || 0; 
          const total = parseFloat(item.total) || 0; 
          totalVolKering += vol;
          grandTotalKering += total;
          return [
            noKering++, item.depo || "KRAKITAN", item.tanggal, item.namaDriver, item.noPol,
            item.jamMuat, item.tujuan, item.noNota, vol, harga, total
          ];
        });
        const dataRangeKering = sheet.getRange(currentRow, 1, dataRowsKering.length, numColsPenjualan);
        dataRangeKering.setValues(dataRowsKering)
             .setFontSize(10).setVerticalAlignment("middle"); 
        dataRangeKering.setNumberFormat("@"); // Set semua ke teks biasa dulu
        
        // Atur teks rata tengah untuk kolom tertentu
        sheet.getRange(currentRow, colIndexNo, dataRowsKering.length, 1).setHorizontalAlignment("center"); // NO.
        sheet.getRange(currentRow, colIndexJamMuat, dataRowsKering.length, 1).setHorizontalAlignment("center"); // JAM MUAT
        sheet.getRange(currentRow, colIndexNoNota, dataRowsKering.length, 1).setHorizontalAlignment("center"); // NO. NOTA
        
        sheet.getRange(currentRow, colIndexVol, dataRowsKering.length, 1).setNumberFormat("0.0").setHorizontalAlignment("right"); // VOL
        sheet.getRange(currentRow, 10, dataRowsKering.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right"); // HARGA
        sheet.getRange(currentRow, 11, dataRowsKering.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right"); // TOTAL
        dataRangeKering.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow += dataRowsKering.length;

        // --- Baris Total Pasir Kering: (dengan border) ---
        const totalKeringRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan - 3); // Merged range for label
        totalKeringRange.merge();
        totalKeringRange.setValue("Total Pasir Kering:").setHorizontalAlignment("center").setFontWeight("bold").setFontSize(10).setBackground("#f0f0f0");
        
        sheet.getRange(currentRow, colIndexVol).setValue(Math.round(totalVolKering*10)/10).setNumberFormat("0.0").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 10).setValue("").setBackground("#f0f0f0"); // Kosongkan kolom harga
        sheet.getRange(currentRow, 11).setValue(grandTotalKering).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        
        // Terapkan border ke seluruh baris total pasir kering
        sheet.getRange(currentRow, 1, 1, numColsPenjualan).setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow++;
      } else {
        sheet.getRange(currentRow, 1, 1, numColsPenjualan).merge();
        sheet.getRange(currentRow, 1).setValue("Tidak ada data untuk Pasir Kering.").setFontStyle("italic").setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
      }
      currentRow++; // Spasi setelah total pasir kering

      // --- PASIR KOMBOR --- (tanpa border)
      const pasirKomborTitleRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      pasirKomborTitleRange.mergeAcross().setValue("PASIR KOMBOR").setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");
      // Pastikan tidak ada border
      pasirKomborTitleRange.setBorder(false, false, false, false, false, false);
      currentRow++;

      // Header tabel Pasir Kombor (dengan border hitam)
      let headerRangeKombor = sheet.getRange(currentRow, 1, 1, numColsPenjualan);
      headerRangeKombor.setValues([headersPenjualan]).setBackground("#e0e0e0").setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
      headerRangeKombor.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      currentRow++;

      if (dataKombor.length > 0) {
        const dataRowsKombor = dataKombor.map(item => {
          const vol = parseFloat(item.volume) || 0;
          const harga = parseFloat(item.harga) || 0;
          const total = parseFloat(item.total) || 0;
          totalVolKombor += vol;
          grandTotalKombor += total;
          return [
            noKombor++, item.depo || "KRAKITAN", item.tanggal, item.namaDriver, item.noPol,
            item.jamMuat, item.tujuan, item.noNota, vol, harga, total
          ];
        });
        const dataRangeKombor = sheet.getRange(currentRow, 1, dataRowsKombor.length, numColsPenjualan);
        dataRangeKombor.setValues(dataRowsKombor)
             .setFontSize(10).setVerticalAlignment("middle");
        dataRangeKombor.setNumberFormat("@"); // Set semua ke teks biasa dulu

        // Atur teks rata tengah untuk kolom tertentu
        sheet.getRange(currentRow, colIndexNo, dataRowsKombor.length, 1).setHorizontalAlignment("center"); // NO.
        sheet.getRange(currentRow, colIndexJamMuat, dataRowsKombor.length, 1).setHorizontalAlignment("center"); // JAM MUAT
        sheet.getRange(currentRow, colIndexNoNota, dataRowsKombor.length, 1).setHorizontalAlignment("center"); // NO. NOTA

        sheet.getRange(currentRow, colIndexVol, dataRowsKombor.length, 1).setNumberFormat("0.00").setHorizontalAlignment("right"); 
        sheet.getRange(currentRow, 10, dataRowsKombor.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right"); 
        sheet.getRange(currentRow, 11, dataRowsKombor.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right"); 
        dataRangeKombor.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow += dataRowsKombor.length;

        // --- Baris Total Pasir Kombor: (dengan border) ---
        const totalKomborRange = sheet.getRange(currentRow, 1, 1, numColsPenjualan - 3); // Merged range for label
        totalKomborRange.merge();
        totalKomborRange.setValue("Total Pasir Kombor:").setHorizontalAlignment("center").setFontWeight("bold").setFontSize(10).setBackground("#f0f0f0");
        
        sheet.getRange(currentRow, colIndexVol).setValue(totalVolKombor).setNumberFormat("0.00").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 10).setValue("").setBackground("#f0f0f0"); // Kosongkan kolom harga
        sheet.getRange(currentRow, 11).setValue(grandTotalKombor).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        
        // Terapkan border ke seluruh baris total pasir kombor
        sheet.getRange(currentRow, 1, 1, numColsPenjualan).setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow++;
      } else {
        sheet.getRange(currentRow, 1, 1, numColsPenjualan).merge();
        sheet.getRange(currentRow, 1).setValue("Tidak ada data untuk Pasir Kombor.").setFontStyle("italic").setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
      }
      currentRow++; // Spasi setelah total pasir kombor

      // Baris kosong di atas Grand Total Summary
      sheet.getRange(currentRow, 1, 1, numColsPenjualan).mergeAcross();
      currentRow++;

      // --- Daily Grand Summary ---
      const dailyGrandTotalVol = Math.round((totalVolKering + totalVolKombor) * 10) / 10;
      const dailyGrandTotalOverall = grandTotalKering + grandTotalKombor;

      // --- Definisi Kolom untuk Ringkasan Penjualan ---
      // Kolom untuk label dimulai 4 kolom dari kanan.
      const summaryLabelCol = Math.max(1, numColsPenjualan - 3);
      // Kolom untuk SEMUA nilai adalah kolom terakhir agar sejajar.
      const summaryValueCol = numColsPenjualan;

      // --- Grand Total Volume (mÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â³): ---
      // Lebar merge dihitung agar berhenti tepat sebelum kolom nilai.
      const volLabelMergeWidth = summaryValueCol - summaryLabelCol;
      const grandTotalVolLabelRange = sheet.getRange(currentRow, summaryLabelCol, 1, volLabelMergeWidth);
      grandTotalVolLabelRange.mergeAcross().setValue("Grand Total Volume (mÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â³):").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);

      // Nilai ditempatkan di kolom terakhir (summaryValueCol).
      sheet.getRange(currentRow, summaryValueCol).setValue(dailyGrandTotalVol).setNumberFormat("0.0").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, 1, 1, numColsPenjualan).setBorder(false, false, false, false, false, false);
      currentRow++;

      // --- Grand Total Keseluruhan: ---
      // Gunakan lebar merge yang sama agar label sejajar.
      const overallLabelMergeWidth = summaryValueCol - summaryLabelCol;
      const grandTotalOverallLabelRange = sheet.getRange(currentRow, summaryLabelCol, 1, overallLabelMergeWidth);
      grandTotalOverallLabelRange.mergeAcross().setValue("Grand Total Keseluruhan:").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);

      // Nilai juga ditempatkan di kolom terakhir yang sama (summaryValueCol).
      sheet.getRange(currentRow, summaryValueCol).setValue(dailyGrandTotalOverall).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, 1, 1, numColsPenjualan).setBorder(false, false, false, false, false, false);
      currentRow++;

      // --- Perkecil kolom "NO." dan "NO. NOTA" ---
      sheet.setColumnWidth(colIndexNo, 40); // Misalnya 40 piksel
      sheet.setColumnWidth(colIndexNoNota, 80); // Misalnya 80 piksel

      // --- Berikan pelebaran sedikit setiap kolom agar isi tabel tidak nempel dengan garis ---
      for (let i = 1; i <= numColsPenjualan; i++) {
        // Hanya autoResize jika lebar belum diatur secara manual
        if (i !== colIndexNo && i !== colIndexNoNota) {
          sheet.autoResizeColumn(i);
          const currentWidth = sheet.getColumnWidth(i);
          sheet.setColumnWidth(i, currentWidth + 10); // Tambahkan 10 piksel
        }
      }
    } 

    if (ss.getSheets().length > 1 && ss.getSheetByName("Sheet1")) {
        try {
            ss.deleteSheet(ss.getSheetByName("Sheet1"));
        } catch (e) {
        }
    }

    return { success: true, url: ss.getUrl(), name: ss.getName() };

  } catch (e) {
    return { success: false, message: "Gagal membuat Spreadsheet Penjualan: " + e.toString() };
  }
}

/**
 * Optimized export: server fetches filtered data to avoid sending large payloads from client.
 */
function exportToSpreadsheetServer_PenjualanByFilter(startDateString, endDateString, filterJenisPasir, project, reportTypeTitle, overallPeriodTitle) {
  try {
    const resp = getLaporanPenjualanData(startDateString, endDateString, filterJenisPasir, project);
    const data = (resp && resp.data) ? resp.data : [];
    return exportToSpreadsheetServer_Penjualan(data, reportTypeTitle, overallPeriodTitle, project);
  } catch (e) {
    return { success: false, message: 'Export gagal: ' + (e && e.message ? e.message : String(e)) };
  }
}

/**
 * Mengekspor laporan ke PDF.
 * @param {Array<Object>} reportData Data tabel yang akan diekspor.
 * @param {Object} summaryData Data ringkasan (totalVol, grandTotal).
 * @param {string} reportTitle Judul laporan.
 * @return {Object} Object berisi status sukses dan URL PDF atau pesan error.
 */
function exportLaporanToPdfServer(reportData, summaryData, reportTitle) {
  try {
    const htmlTemplate = HtmlService.createTemplateFromFile('LaporanHarianTemplate');
    htmlTemplate.data = reportData;
    htmlTemplate.summary = summaryData;
    htmlTemplate.reportTitle = reportTitle || "Laporan Harian Penjualan";
    const reportDate = reportTitle.includes(" - ") ? reportTitle.split(" - ")[1] : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");
    htmlTemplate.reportDateForTemplate = reportDate;
    const htmlContent = htmlTemplate.evaluate().getContent();
    const blob = Utilities.newBlob(htmlContent, MimeType.HTML, reportTitle + '.html').getAs(MimeType.PDF);
    
    const folderId = LAPORAN_PENJUALAN_FOLDER_ID;
    const folder = DriveApp.getFolderById(folderId);
    let pdfName = reportTitle.replace(/[^a-zA-Z0-9_ -]/g, '').replace(/\s+/g, '_');
    pdfName = `Laporan_Penjualan_${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss")}.pdf`;

    const pdfFile = folder.createFile(blob.setName(pdfName));
    return { success: true, url: pdfFile.getUrl(), name: pdfFile.getName() };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}