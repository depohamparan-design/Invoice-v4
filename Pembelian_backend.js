// --- Helper Functions (Prefix with 'util_' or keep as is if truly generic and no conflict) ---
function purchase_formatDate(date) {
  if (!date || !(date instanceof Date) || isNaN(date.valueOf())) return '';
  return Utilities.formatDate(date, Session.getScriptTimeZone(),  "dd/MM/yyyy")
}

function purchase_formatTime(time) {
  if (!time || !(time instanceof Date) || isNaN(time.valueOf())) return '';
  return Utilities.formatDate(time, Session.getScriptTimeZone(), "HH:mm");
}

function purchase_formatRupiahServer(number) {
  if (number == null || isNaN(number)) return 'Rp 0';
  return new Intl.NumberFormat('id-ID', {
    style: 'currency',
    currency: 'IDR',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0
  }).format(number);
}

// --- Data Fetching Functions (Prefix with 'purchase_') ---
function purchase_getHargaBeliData() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data harga beli (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  // Gunakan cache agar pemanggilan berulang (simpan/cetak) lebih cepat
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('hargaBeliData:v2');
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (e) {}
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Harga_Beli');
  if (!sheet) {
    console.error("Sheet 'Harga_Beli' tidak ditemukan.");
    return [];
  }
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return [];

  // Baca header secara dinamis agar mendukung kolom opsional seperti 'Restan'
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const norm = (s) => String(s).toLowerCase().replace(/\s+|_/g, '');
  const idxJenis = headers.findIndex(h => ['jenispasir','jenis','pasir'].includes(norm(h)));
  const idxHarga = headers.findIndex(h => ['harga','hargabeli'].includes(norm(h)));
  const idxRestan = headers.findIndex(h => ['restan','potongan','potonganvolume','potonganvol','index','indeks'].includes(norm(h)));

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const result = values.map(row => {
    const jenisPasir = idxJenis >= 0 ? row[idxJenis] : row[0];
    const hargaRaw = idxHarga >= 0 ? row[idxHarga] : row[1];
    const harga = (typeof hargaRaw === 'number')
      ? hargaRaw
      : (parseFloat(String(hargaRaw).replace(/[^0-9,.-]/g, '').replace(/\./g, '').replace(',', '.')) || 0);
    const restanRaw = idxRestan >= 0 ? row[idxRestan] : '';
    // Robust parsing: support comma decimals like "0,1" in sheet
    const restanNum = (typeof restanRaw === 'number')
      ? restanRaw
      : parseFloat(String(restanRaw).replace(',', '.'));
    const obj = { jenisPasir: jenisPasir, harga: harga };
    if (typeof restanNum === 'number' && isFinite(restanNum) && !isNaN(restanNum)) {
      obj.restan = restanNum;
    }
    return obj;
  });
  try { CacheService.getScriptCache().put('hargaBeliData:v2', JSON.stringify(result), 10800); } catch (e) {}
  return result;
}

// NEW: Fungsi untuk mendapatkan data harga DO
function purchase_getHargaDOData() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data harga DO (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  // Gunakan cache untuk mempercepat proses simpan/cetak
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('hargaDOData:v2');
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (e) {}
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Harga_DO'); // Pastikan nama sheet benar
  if (!sheet) {
    console.error("Sheet 'Harga_DO' tidak ditemukan.");
    return [];
  }
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return [];

  // Baca header dinamis untuk dukung kolom Supplier opsional
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const norm = (s) => String(s).toLowerCase().replace(/\s+|_/g, '');
  const idxJenis = headers.findIndex(h => ['jenispasir','jenis','pasir'].includes(norm(h)));
  const idxSupplier = headers.findIndex(h => ['supplier','namasupplier','vendor'].includes(norm(h)));
  const idxHargaDO = headers.findIndex(h => ['hargado','harga','harga_do'].includes(norm(h)));
  const idxOngkos = headers.findIndex(h => ['hargaongkosgendong','ongkosgendong','ongkos','hargaperkubik','hargaongkos'].includes(norm(h)));
  const idxRestan = headers.findIndex(h => ['restan','potongan','potonganvolume','potonganvol','index','indeks'].includes(norm(h)));

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const result = values.map(row => {
    const jenisPasir = idxJenis >= 0 ? row[idxJenis] : row[0];
    const supplier = idxSupplier >= 0 ? row[idxSupplier] : '';
    const hargaDORaw = idxHargaDO >= 0 ? row[idxHargaDO] : (idxSupplier >= 0 ? row[idxSupplier + 1] : row[1]);
    const ongkosRaw = idxOngkos >= 0 ? row[idxOngkos] : (idxSupplier >= 0 ? row[idxSupplier + 2] : row[2]);
    const hargaDO = (typeof hargaDORaw === 'number') ? hargaDORaw : (parseFloat(String(hargaDORaw).replace(/[^0-9,.-]/g, '').replace(/\./g, '').replace(',', '.')) || 0);
    const hargaOngkosGendong = (typeof ongkosRaw === 'number') ? ongkosRaw : (parseFloat(String(ongkosRaw).replace(/[^0-9,.-]/g, '').replace(/\./g, '').replace(',', '.')) || 0);
    const restanRaw = idxRestan >= 0 ? row[idxRestan] : '';
    const restan = (typeof restanRaw === 'number') ? restanRaw : parseFloat(String(restanRaw).replace(',', '.'));
    const obj = { jenisPasir, supplier, hargaDO, hargaOngkosGendong };
    if (typeof restan === 'number' && isFinite(restan) && !isNaN(restan)) obj.restan = restan;
    return obj;
  });
  try { CacheService.getScriptCache().put('hargaDOData:v2', JSON.stringify(result), 10800); } catch (e) {}
  return result;
}


function purchase_getDriverData() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'driver_read')) { // Membutuhkan izin baca driver
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data driver (membutuhkan "driver_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  const cache = CacheService.getScriptCache();
  const cacheKey = 'driverBongkarData';
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Driver_Bongkar');
  if (!sheet) {
    console.error("Sheet 'Driver_Bongkar' tidak ditemukan.");
    return [];
  }
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  // Driver_Bongkar sheet structure: nama, nopol, jenistruk, p, l, t, vol
  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues().map(row => ({
    nama: row[0],
    noPol: row[1],
    jenisTruk: row[2],
    p: parseFloat(row[3]) || 0,
    l: parseFloat(row[4]) || 0,
    t: parseFloat(row[5]) || 0,
    vol: parseFloat(row[6]) || 0
  }));
  cache.put(cacheKey, JSON.stringify(data), 600); // cache 10 menit
  return data;
}

// Updated function to get Mel_Pembelian data based on Jenis Truk
function purchase_getMelHargaData(jenisTruk) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data harga MEL (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Mel_Pembelian'); // Pastikan ini adalah sheet yang benar untuk pembelian
  const defaultMel = { melops: 0, melman: 0, melckr: 0, kantor: 0 };

  if (!sheet) {
    console.error("Sheet 'Mel_Pembelian' tidak ditemukan. Mengembalikan nilai default.");
    return defaultMel;
  }

  const data = sheet.getDataRange().getValues();
  const headerRow = data[0]; // Assuming first row is header
  const itemColIndex = headerRow.indexOf('Aitem'); // FIX: Changed from 'Item' to 'Aitem'
  const hargaCddColIndex = headerRow.indexOf('Harga CDD');
  const hargaDumpColIndex = headerRow.indexOf('Harga Dump');

  if (itemColIndex === -1 || hargaCddColIndex === -1 || hargaDumpColIndex === -1) {
    console.error("Header 'Aitem', 'Harga CDD', atau 'Harga Dump' tidak ditemukan di sheet 'Mel_Pembelian'.");
    return defaultMel;
  }

  const result = { ...defaultMel };
  for (let i = 1; i < data.length; i++) {
    const item = data[i][itemColIndex];
    let harga = 0;

    if (jenisTruk && String(jenisTruk).toLowerCase() === 'truk cdd') {
      harga = parseFloat(data[i][hargaCddColIndex]) || 0;
    } else if (jenisTruk && String(jenisTruk).toLowerCase() === 'truk dump') {
      harga = parseFloat(data[i][hargaDumpColIndex]) || 0;
    } else {
      harga = parseFloat(data[i][hargaCddColIndex]) || 0;
    }

    if (item && !isNaN(harga)) {
      const key = String(item).toLowerCase().replace(/\s/g, '').replace('.', '');
      if (result.hasOwnProperty(key)) {
        result[key] = harga;
      }
    }
  }
  return result;
}


function purchase_getHargaByJenisPasir(jenisPasir) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat harga berdasarkan jenis pasir (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  if (!jenisPasir) return 0;
  const hargaBeliData = purchase_getHargaBeliData();
  const hargaObj = hargaBeliData.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(jenisPasir).toLowerCase());
  return hargaObj && typeof hargaObj.harga === 'number' ? hargaObj.harga : 0;
}

function purchase_getNextNoNota() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) { // Membutuhkan izin baca untuk mendapatkan nomor nota terakhir
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mendapatkan nomor nota berikutnya (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Pembelian');
  if (!sheet) {
    console.error("Sheet 'Daftar_Pembelian' tidak ditemukan.");
    return 1;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
     return 1;
  }
  const lastNoNotaValue = sheet.getRange(lastRow, 1).getValue();
  const lastNoNota = parseInt(lastNoNotaValue);

  if (!isNaN(lastNoNota) && lastNoNota > 0) {
    return lastNoNota + 1;
  } else {
    const allNotaValues = sheet.getRange(2, 1, Math.max(1, lastRow -1), 1).getValues().flat().filter(v => !isNaN(parseInt(v)) && parseInt(v) > 0).map(v => parseInt(v));
    if (allNotaValues.length > 0) {
        return Math.max(...allNotaValues) + 1;
    }
    return 1;
  }
}

// --- Calculation Helper (Server-side) (Prefix with 'purchase_') ---
function purchase_calculateAllValues(data) {
  const p = parseFloat(data.p) || 0;
  const l = parseFloat(data.l) || 0;
  const t = parseFloat(data.t) || 0;
  const p1 = parseFloat(data.p1) || 0;
  const l1 = parseFloat(data.l1) || 0;
  const t1 = parseFloat(data.t1) || 0;
  const melops = parseFloat(data.melops) || 0;
  const melman = parseFloat(data.melman) || 0;
  const melckr = parseFloat(data.melckr) || 0;
  const kantor = parseFloat(data.kantor) || 0;
  const hargaBeli = parseFloat(data.harga) || 0;

  const vol = parseFloat(((p * l * t) / 1000000).toFixed(1));
  const volTambahan = parseFloat(((p1 * l1 * t1) / 1000000).toFixed(1));

  // Restan (potongan volume) dinamis per jenis pasir (tanpa fallback 0.5/0.3)
  let indexValue = 0;
  const jenisPasirLower = String(data.jenisPasir || '').toLowerCase();
  // Prioritaskan nilai yang dikirim dari form (optimasi performa)
  if (typeof data.restan === 'number' && isFinite(data.restan) && data.restan >= 0) {
    indexValue = data.restan;
  } else {
    // Jika DO dan ada supplier, coba ambil restan spesifik dari Harga_DO
    if (data.jenisTransaksi === 'Pembelian DO' && data.supplier) {
      try {
        const doData = purchase_getHargaDOData();
        const match = doData.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === jenisPasirLower && String(h.supplier || '').toLowerCase() === String(data.supplier || '').toLowerCase());
        if (match && typeof match.restan === 'number' && isFinite(match.restan) && match.restan >= 0) {
          indexValue = match.restan;
        }
      } catch (e) {}
    }
    // Fallback ke Harga_Beli jika belum terisi
    if (!(indexValue > 0 || indexValue === 0)) {
      try {
        const hb = purchase_getHargaBeliData();
        const rec = hb.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === jenisPasirLower);
        if (rec && typeof rec.restan === 'number' && isFinite(rec.restan) && rec.restan >= 0) {
          indexValue = rec.restan;
        }
      } catch (e) {}
    }
    // Tanpa fallback default: biarkan 0 jika tidak terkonfigurasi
  }
  
  const volA = parseFloat((vol + volTambahan - indexValue).toFixed(1));

  let jumlahKotor;
  let grandTotal;
  let totalOngkosGendong = 0;

  // PERUBAHAN UTAMA: Jumlah kotor selalu dihitung dari harga beli, baik reguler maupun DO.
  jumlahKotor = volA * hargaBeli;

  if (data.jenisTransaksi === 'Pembelian DO') {
      // Ongkos gendong tetap dihitung untuk disimpan ke sheet, tapi tidak mempengaruhi jumlah kotor.
      const hargaOngkosGendongPerM3 = parseFloat(data.hargaOngkosGendongPerM3) || 0;
      
      totalOngkosGendong = hargaOngkosGendongPerM3 * volA;
      totalOngkosGendong = Math.round(totalOngkosGendong / 1000) * 1000;
  }
  
  // Grand total dihitung dari jumlah kotor yang sudah seragam.
  grandTotal = jumlahKotor - (melops + melman + melckr + kantor);
  
  // Pembulatan final
  jumlahKotor = Math.round(jumlahKotor / 1000) * 1000;
  grandTotal = Math.round(grandTotal / 1000) * 1000;

  return {
    vol: vol,
    volTambahan: volTambahan,
    volA: volA,
    jumlahKotor: jumlahKotor, // Jumlah kotor sekarang sudah sama untuk semua jenis transaksi
    grandTotal: grandTotal,
    totalOngkosGendong: totalOngkosGendong // Nilai ini tetap dikirim untuk disimpan
  };
}


// --- CRUD Operations (Prefix with 'purchase_') ---
// Catat pergerakan Restan (IN saat pembelian menghasilkan restan; OUT saat penyesuaian mengurangi)
function purchase_logRestanMovement(opts) {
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
      opts.sumber || 'Pembelian',
      opts.arah || 'IN',
      opts.jenisPasir || '',
      opts.supplier || '',
      (isFinite(vol) && !isNaN(vol)) ? vol : 0,
      opts.catatan || '',
      userName
    ];
    sh.appendRow(row);
  } catch (e) {
    // silent fail to not block main flow
  }
}
function purchase_getAllSalesData() { // Renamed from getAllSalesData to reflect 'Pembelian' context
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat semua data pembelian (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  const cache = CacheService.getScriptCache();
  const cacheKey = 'pembelian_allSales';
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Pembelian');
  if (!sheet) {
    console.error("Sheet 'Daftar_Pembelian' tidak ditemukan.");
    return [];
  }
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  // New Mapping columns (0-25) based on user's provided structure:
  // NO.NOTA(0), JENIS PASIR(1), TANGGAL(2), Jenis Truk(3), NAMA DRIVER(4), NO.POL(5), JAM MUAT(6), VOL.A(7), HARGA(8), JUMLAH KOTOR(9), M.OPS(10), M.MAN(11), M.CKR(12), KANTOR(13), SAVE PDF(14), Mandor(15), Link PDF(16), P(17), L(18), T(19), VOL(20), P1(21), L1(22), T1(23), Vol Tambahan(24), Grand Total(25)
  // NEW COLUMNS: Jenis Transaksi(26), Harga DO(27), Ongkos Gendong(28), Supplier(29)

  const mapped = data.map(row => {
     const expectedCols = 30; // Total columns in sheet (0 to 29)
     while (row.length < expectedCols) {
         row.push('');
     }
     return {
        noNota: row[0],
        jenisPasir: row[1],
        tanggal: purchase_formatDate(row[2]),
        jenisTruk: row[3],
        namaDriver: row[4],
        noPol: row[5],
        jamMuat: purchase_formatTime(row[6]),
        volA: parseFloat(row[7]) || 0,
        harga: parseFloat(row[8]) || 0, // This will be Harga_Beli or Harga_DO_Flat
        jumlahKotor: parseFloat(row[9]) || 0,
        melops: parseFloat(row[10]) || 0,
        melman: parseFloat(row[11]) || 0,
        melckr: parseFloat(row[12]) || 0,
        kantor: parseFloat(row[13]) || 0,
        statusPdf: row[14] || '',
        mandor: row[15] || '',
        linkPdf: row[16] || '',
        p: parseFloat(row[17]) || 0,
        l: parseFloat(row[18]) || 0,
        t: parseFloat(row[19]) || 0,
        vol: parseFloat(row[20]) || 0,
        p1: parseFloat(row[21]) || 0,
        l1: parseFloat(row[22]) || 0,
        t1: parseFloat(row[23]) || 0,
        volTambahan: parseFloat(row[24]) || 0,
        grandTotal: parseFloat(row[25]) || 0,
        jenisTransaksi: row[26] || 'Pembelian Reguler', // NEW
        hargaDO: parseFloat(row[27]) || 0, // NEW
        ongkosGendong: parseFloat(row[28]) || 0, // NEW
        supplier: row[29] || '' // NEW
    };
  }).filter(item => item !== null && item.noNota);
  // Cache hasil hanya jika ukuran kecil, hindari error "argument terlalu besar" (limit ~100KB per entry)
  try {
    const json = JSON.stringify(mapped);
    if (json.length < 90000) {
      cache.put(cacheKey, json, 180);
    }
  } catch (e) { /* abaikan caching jika gagal */ }
  return mapped;
}

// Server-side pagination for Pembelian list
function purchase_getPurchasesPage(opts) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data pembelian (membutuhkan "pembelian_read").');
  }
  opts = opts || {};
  const page = Math.max(1, parseInt(opts.page, 10) || 1);
  const pageSize = Math.max(1, Math.min(200, parseInt(opts.pageSize, 10) || 25));
  const search = String(opts.search || '').toLowerCase();
  const jenisTransaksiFilter = String(opts.jenisTransaksi || '').trim();
  const sortField = String(opts.sortField || '').trim();
  const sortOrder = (String(opts.sortOrder || 'asc').toLowerCase() === 'desc') ? 'desc' : 'asc';

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Pembelian');
  if (!sheet) return { success: true, rows: [], totalRows: 0, page: page, pageSize: pageSize };
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: true, rows: [], totalRows: 0, page: page, pageSize: pageSize };

  const lastCol = sheet.getLastColumn();
  let rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  if (search) {
    rows = rows.filter(r => {
      const concat = [r[0], r[1], r[4], r[5]].join(' ').toLowerCase();
      return concat.indexOf(search) !== -1;
    });
  }

  if (jenisTransaksiFilter) {
    rows = rows.filter(r => String(r[26] || '') === jenisTransaksiFilter);
  }

  if (sortField) {
    const cmp = (a, b) => {
      let va, vb;
      switch (sortField) {
        case 'noNota': va = a[0]; vb = b[0]; break;
        case 'jenisPasir': va = a[1]; vb = b[1]; break;
        case 'tanggal': va = a[2] instanceof Date ? a[2] : new Date(a[2]); vb = b[2] instanceof Date ? b[2] : new Date(b[2]); break;
        case 'namaDriver': va = a[4]; vb = b[4]; break;
        case 'jumlahKotor': va = parseFloat(a[9]) || 0; vb = parseFloat(b[9]) || 0; break;
        case 'grandTotal': va = parseFloat(a[25]) || 0; vb = parseFloat(b[25]) || 0; break;
        default: va = a[0]; vb = b[0];
      }
      if (va == null && vb == null) return 0;
      if (va == null) return sortOrder === 'asc' ? -1 : 1;
      if (vb == null) return sortOrder === 'asc' ? 1 : -1;
      if (va instanceof Date && vb instanceof Date) { return sortOrder === 'asc' ? (va - vb) : (vb - va); }
      if (typeof va === 'number' && typeof vb === 'number') { return sortOrder === 'asc' ? (va - vb) : (vb - va); }
      const sa = String(va).toLowerCase(); const sb = String(vb).toLowerCase();
      return sortOrder === 'asc' ? sa.localeCompare(sb) : sb.localeCompare(sa);
    };
    rows.sort(cmp);
  }

  const totalRows = rows.length;
  const start = (page - 1) * pageSize;
  const end = Math.min(totalRows, start + pageSize);
  const pageRows = (start < end) ? rows.slice(start, end) : [];

  const mapped = pageRows.map(row => ({
    noNota: row[0],
    jenisPasir: row[1],
    tanggal: purchase_formatDate(row[2]),
    jenisTruk: row[3],
    namaDriver: row[4],
    noPol: row[5],
    jamMuat: purchase_formatTime(row[6]),
    volA: parseFloat(row[7]) || 0,
    harga: parseFloat(row[8]) || 0,
    jumlahKotor: parseFloat(row[9]) || 0,
    melops: parseFloat(row[10]) || 0,
    melman: parseFloat(row[11]) || 0,
    melckr: parseFloat(row[12]) || 0,
    kantor: parseFloat(row[13]) || 0,
    statusPdf: row[14] || '',
    mandor: row[15] || '',
    linkPdf: row[16] || '',
    p: parseFloat(row[17]) || 0,
    l: parseFloat(row[18]) || 0,
    t: parseFloat(row[19]) || 0,
    vol: parseFloat(row[20]) || 0,
    p1: parseFloat(row[21]) || 0,
    l1: parseFloat(row[22]) || 0,
    t1: parseFloat(row[23]) || 0,
    volTambahan: parseFloat(row[24]) || 0,
    grandTotal: parseFloat(row[25]) || 0,
    jenisTransaksi: row[26] || 'Pembelian Reguler',
    hargaDO: parseFloat(row[27]) || 0,
    ongkosGendong: parseFloat(row[28]) || 0,
    supplier: row[29] || ''
  }));

  return { success: true, rows: mapped, totalRows: totalRows, page: page, pageSize: pageSize };
}

function purchase_getInitialDashboardData() {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data pembelian.');
  }

  try {
    const cache = CacheService.getScriptCache();
    
    // Coba ambil data dari cache terlebih dahulu
    let hargaBeliData = cache.get('hargaBeliData:v2');
    if (!hargaBeliData) {
      hargaBeliData = purchase_getHargaBeliData();
      cache.put('hargaBeliData:v2', JSON.stringify(hargaBeliData), 10800); 
    } else {
      hargaBeliData = JSON.parse(hargaBeliData);
    }

    // NEW: Fetch Harga_DO data
    let hargaDOData = cache.get('hargaDOData:v2');
    if (!hargaDOData) {
      hargaDOData = purchase_getHargaDOData();
      cache.put('hargaDOData:v2', JSON.stringify(hargaDOData), 10800);
    } else {
      hargaDOData = JSON.parse(hargaDOData);
    }

    const driverBongkarData = purchase_getDriverData(); 
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Daftar_Pembelian');
    let serverPaging = false;
    let totalRows = 0;
    const DEFAULT_PAGE_SIZE = 25;
    if (sh) {
      const lastRow = sh.getLastRow();
      totalRows = Math.max(0, lastRow - 1);
      const THRESHOLD = 1500;
      serverPaging = totalRows > THRESHOLD;
    }
    let salesData = [];
    if (serverPaging) {
      const pageResp = purchase_getPurchasesPage({ page: 1, pageSize: DEFAULT_PAGE_SIZE });
      if (pageResp && pageResp.success) {
        salesData = pageResp.rows || [];
        totalRows = pageResp.totalRows || totalRows;
      }
    } else {
      salesData = purchase_getAllSalesData();
    }
    const nextNoNota = purchase_getNextNoNota();
    
    const permissions = {
      pembelian_read: isAuthorized(session.role, 'pembelian_read'),
      pembelian_add: isAuthorized(session.role, 'pembelian_add'),
      pembelian_edit: isAuthorized(session.role, 'pembelian_edit'),
      pembelian_delete: isAuthorized(session.role, 'pembelian_delete'),
      pembelian_pdf_create: isAuthorized(session.role, 'pembelian_pdf_create')
    };

    return {
      success: true,
      salesData: salesData,
      hargaBeliData: hargaBeliData,
      hargaDOData: hargaDOData, // NEW
      driverData: driverBongkarData,
      nextNoNota: nextNoNota,
      permissions: permissions,
      serverPaging: serverPaging,
      totalRows: totalRows,
      pageSize: DEFAULT_PAGE_SIZE
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function purchase_addNewData(formData) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_add')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menambah data pembelian (membutuhkan "pembelian_add").');
  }
  // --- AKHIR BLOK KEAMANAN ---

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Pembelian');
    if (!sheet) return { success: false, message: 'Sheet Daftar_Pembelian tidak ditemukan' };

    const tanggal = formData.tanggal ? new Date(formData.tanggal + 'T00:00:00') : new Date();
    const jamMuatParts = formData.jamMuat ? formData.jamMuat.split(':') : ['0', '0'];
    const jamMuatDate = new Date(tanggal.getFullYear(), tanggal.getMonth(), tanggal.getDate(), parseInt(jamMuatParts[0]), parseInt(jamMuatParts[1]), 0);

    const newNoNota = purchase_getNextNoNota();

    let hargaDOFlat = 0;
    let hargaOngkosGendongPerM3 = 0;
    let supplierVal = formData.supplier || '';

    if (formData.jenisTransaksi === 'Pembelian DO') {
        const hargaDOData = purchase_getHargaDOData();
        const match = hargaDOData.find(h => (
          h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(formData.jenisPasir).toLowerCase()
        ) && (
          !formData.supplier || (String(h.supplier || '').toLowerCase() === String(formData.supplier || '').toLowerCase())
        ));
        if (match) {
            hargaDOFlat = match.hargaDO;
            hargaOngkosGendongPerM3 = match.hargaOngkosGendong;
            supplierVal = match.supplier || supplierVal;
        }
    }

    const calculatedValues = purchase_calculateAllValues({
      p: formData.p,
      l: formData.l,
      t: formData.t,
      p1: formData.p1,
      l1: formData.l1,
      t1: formData.t1,
      harga: formData.harga, // For Pembelian Reguler
      melops: formData.melops,
      melman: formData.melman,
      melckr: formData.melckr,
      kantor: formData.kantor,
      jenisPasir: formData.jenisPasir,
      jenisTransaksi: formData.jenisTransaksi, // NEW
      hargaDOFlat: hargaDOFlat, // NEW
      hargaOngkosGendongPerM3: hargaOngkosGendongPerM3, // NEW
      supplier: supplierVal,
      restan: (typeof formData.restan === 'number') ? formData.restan : parseFloat(formData.restan) // kirim restan dari form jika ada
    });
    const { vol, volTambahan, volA, jumlahKotor, grandTotal, totalOngkosGendong } = calculatedValues;

    const newRow = [
      newNoNota,              // 0: NO.NOTA
      formData.jenisPasir,    // 1: JENIS PASIR
      tanggal,                // 2: TANGGAL
      formData.jenisTruk,     // 3: Jenis Truk
      formData.namaDriver,    // 4: NAMA DRIVER
      formData.noPol,         // 5: NO.POL
      jamMuatDate,            // 6: JAM MUAT
      volA,                   // 7: VOL.A (calculated)
      formData.harga,         // 8: HARGA (from form, will be Harga_Beli for biasa, or Harga_DO_Flat for DO)
      jumlahKotor,            // 9: JUMLAH KOTOR (calculated)
      formData.melops,        // 10: M.OPS (from form)
      formData.melman,        // 11: M.MAN (from form)
      formData.melckr,        // 12: M.CKR (from form)
      formData.kantor,        // 13: KANTOR (from form)
      '',                     // 14: SAVE PDF (status, empty initially)
      formData.mandor,        // 15: MANDOR (from form)
      '',                     // 16: Link PDF (empty initially)
      formData.p,             // 17: P (from form)
      formData.l,             // 18: L (from form)
      formData.t,             // 19: T (from form)
      vol,                    // 20: VOL (calculated from P,L,T)
      formData.p1,            // 21: P1 (from form)
      formData.l1,            // 22: L1 (from form)
      formData.t1,            // 23: T1 (from form)
      volTambahan,            // 24: Vol Tambahan (calculated)
      grandTotal,             // 25: Grand Total (calculated)
      formData.jenisTransaksi, // 26: NEW: Jenis Transaksi
      hargaDOFlat,            // 27: NEW: Harga DO
      totalOngkosGendong,     // 28: NEW: Ongkos Gendong
      supplierVal             // 29: NEW: Supplier
    ];
    sheet.appendRow(newRow);

    // Catat Restan dihasilkan dari transaksi pembelian (IN)
    try {
      const restanGenerated = (vol + volTambahan) - volA; // = index value efektif
      if (restanGenerated && restanGenerated !== 0) {
        purchase_logRestanMovement({
          tanggal: tanggal,
          noNota: newNoNota,
          sumber: formData.jenisTransaksi || 'Pembelian Reguler',
          arah: 'IN',
          jenisPasir: formData.jenisPasir,
          supplier: (formData.jenisTransaksi === 'Pembelian DO') ? (formData.supplier || '') : '',
          volume: restanGenerated,
          catatan: 'Restan dari pembelian (index)'
        });
      }
    } catch (e) {}

    const addedData = {
        noNota: newNoNota,
        jenisPasir: formData.jenisPasir,
        tanggal: purchase_formatDate(tanggal),
        jenisTruk: formData.jenisTruk,
        namaDriver: formData.namaDriver,
        noPol: formData.noPol,
        jamMuat: purchase_formatTime(jamMuatDate),
        volA: volA,
        harga: formData.harga,
        jumlahKotor: jumlahKotor,
        melops: formData.melops,
        melman: formData.melman,
        melckr: formData.melckr,
        kantor: formData.kantor,
        mandor: formData.mandor,
        statusPdf: '',
        linkPdf: '',
        p: formData.p,
        l: formData.l,
        t: formData.t,
        vol: vol,
        p1: formData.p1,
        l1: formData.l1,
        t1: formData.t1,
        volTambahan: volTambahan,
        grandTotal: grandTotal,
        jenisTransaksi: formData.jenisTransaksi, // NEW
        hargaDO: hargaDOFlat, // NEW
        ongkosGendong: totalOngkosGendong, // NEW
        supplier: supplierVal
    };
    // Invalidate cached sales list
    try { const _c = CacheService.getScriptCache(); _c.remove('pembelian_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: 'Data berhasil ditambahkan dengan No Nota: ' + newNoNota, noNota: newNoNota, newData: addedData };
  } catch (error) {
    console.error("Error di purchase_addNewData:", error, error.stack);
    return { success: false, message: 'Error menambahkan data: ' + error.message };
  }
}

function purchase_updateData(noNotaToUpdate, formData) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_edit')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mengupdate data pembelian (membutuhkan "pembelian_edit").');
  }
  // --- AKHIR BLOK KEAMANAN ---

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Pembelian');
    if (!sheet) return { success: false, message: 'Sheet Daftar_Pembelian tidak ditemukan' };

    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
    const allData = dataRange.getValues();
    let rowIndexInSheet = -1;

    for (let i = 0; i < allData.length; i++) {
      if (String(allData[i][0]) === String(noNotaToUpdate)) {
        rowIndexInSheet = i + 2;
        break;
      }
    }

    if (rowIndexInSheet === -1) {
      return { success: false, message: 'Data dengan NO.NOTA ' + noNotaToUpdate + ' tidak ditemukan' };
    }

    const existingRow = sheet.getRange(rowIndexInSheet, 1, 1, sheet.getLastColumn()).getValues()[0];

    const tanggal = formData.tanggal ? new Date(formData.tanggal + 'T00:00:00') : existingRow[2];
    const jamMuatParts = formData.jamMuat ? formData.jamMuat.split(':') : null;
    const jamMuatDate = jamMuatParts ? new Date(tanggal.getFullYear(), tanggal.getMonth(), tanggal.getDate(), parseInt(jamMuatParts[0]), parseInt(jamMuatParts[1]), 0) : existingRow[6];

    let hargaDOFlat = 0;
    let hargaOngkosGendongPerM3 = 0;
    let supplierVal = formData.supplier || '';

    if (formData.jenisTransaksi === 'Pembelian DO') {
        const hargaDOData = purchase_getHargaDOData();
        const match = hargaDOData.find(h => (
          h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(formData.jenisPasir).toLowerCase()
        ) && (
          !formData.supplier || (String(h.supplier || '').toLowerCase() === String(formData.supplier || '').toLowerCase())
        ));
        if (match) {
            hargaDOFlat = match.hargaDO;
            hargaOngkosGendongPerM3 = match.hargaOngkosGendong;
            supplierVal = match.supplier || supplierVal;
        }
    }

    const calculatedValues = purchase_calculateAllValues({
      p: formData.p,
      l: formData.l,
      t: formData.t,
      p1: formData.p1,
      l1: formData.l1,
      t1: formData.t1,
      harga: formData.harga, // For Pembelian Reguler
      melops: formData.melops,
      melman: formData.melman,
      melckr: formData.melckr,
      kantor: formData.kantor,
      jenisPasir: formData.jenisPasir,
      jenisTransaksi: formData.jenisTransaksi, // NEW
      hargaDOFlat: hargaDOFlat, // NEW
      hargaOngkosGendongPerM3: hargaOngkosGendongPerM3, // NEW
      supplier: supplierVal,
      restan: (typeof formData.restan === 'number') ? formData.restan : parseFloat(formData.restan)
    });
    const { vol, volTambahan, volA, jumlahKotor, grandTotal, totalOngkosGendong } = calculatedValues;

    // Update values based on new column mapping
    sheet.getRange(rowIndexInSheet, 2).setValue(formData.jenisPasir);
    sheet.getRange(rowIndexInSheet, 3).setValue(tanggal);
    sheet.getRange(rowIndexInSheet, 4).setValue(formData.jenisTruk);
    sheet.getRange(rowIndexInSheet, 5).setValue(formData.namaDriver);
    sheet.getRange(rowIndexInSheet, 6).setValue(formData.noPol);
    sheet.getRange(rowIndexInSheet, 7).setValue(jamMuatDate);
    sheet.getRange(rowIndexInSheet, 8).setValue(volA);
    sheet.getRange(rowIndexInSheet, 9).setValue(formData.harga); // Will be Harga_Beli or Harga_DO_Flat
    sheet.getRange(rowIndexInSheet, 10).setValue(jumlahKotor);
    sheet.getRange(rowIndexInSheet, 11).setValue(formData.melops);
    sheet.getRange(rowIndexInSheet, 12).setValue(formData.melman);
    sheet.getRange(rowIndexInSheet, 13).setValue(formData.melckr);
    sheet.getRange(rowIndexInSheet, 14).setValue(formData.kantor);
    // sheet.getRange(rowIndexInSheet, 15).setValue(''); // SAVE PDF (14) - keep existing status
    sheet.getRange(rowIndexInSheet, 16).setValue(formData.mandor);
    // sheet.getRange(rowIndexInSheet, 17).setValue(''); // Link PDF (16) - keep existing link
    sheet.getRange(rowIndexInSheet, 18).setValue(formData.p);
    sheet.getRange(rowIndexInSheet, 19).setValue(formData.l);
    sheet.getRange(rowIndexInSheet, 20).setValue(formData.t);
    sheet.getRange(rowIndexInSheet, 21).setValue(vol);
    sheet.getRange(rowIndexInSheet, 22).setValue(formData.p1);
    sheet.getRange(rowIndexInSheet, 23).setValue(formData.l1);
    sheet.getRange(rowIndexInSheet, 24).setValue(formData.t1);
    sheet.getRange(rowIndexInSheet, 25).setValue(volTambahan);
    sheet.getRange(rowIndexInSheet, 26).setValue(grandTotal);
    sheet.getRange(rowIndexInSheet, 27).setValue(formData.jenisTransaksi); // NEW: Jenis Transaksi
    sheet.getRange(rowIndexInSheet, 28).setValue(hargaDOFlat); // NEW: Harga DO
    sheet.getRange(rowIndexInSheet, 29).setValue(totalOngkosGendong); // NEW: Ongkos Gendong
    // NEW: Supplier (col 30)
    sheet.getRange(rowIndexInSheet, 30).setValue(supplierVal);
    
    // Catat penyesuaian restan jika ada perubahan (delta antara sebelum dan sesudah)
    try {
      const prevVol = parseFloat(existingRow[20]) || 0; // VOL
      const prevVolTambahan = parseFloat(existingRow[24]) || 0; // Vol Tambahan
      const prevVolA = parseFloat(existingRow[7]) || 0; // VOL.A
      const prevRestan = (prevVol + prevVolTambahan) - prevVolA;
      const newRestan = (vol + volTambahan) - volA;
      const delta = (newRestan - prevRestan);
      if (delta) {
        purchase_logRestanMovement({
          tanggal: tanggal,
          noNota: noNotaToUpdate,
          sumber: formData.jenisTransaksi || 'Pembelian Reguler',
          arah: delta > 0 ? 'IN' : 'OUT',
          jenisPasir: formData.jenisPasir,
          supplier: (formData.jenisTransaksi === 'Pembelian DO') ? (supplierVal || '') : '',
          volume: Math.abs(delta),
          catatan: 'Penyesuaian restan akibat edit pembelian'
        });
      }
    } catch (e) {}


    const updatedData = {
        noNota: parseInt(noNotaToUpdate),
        jenisPasir: formData.jenisPasir,
        tanggal: purchase_formatDate(tanggal),
        jenisTruk: formData.jenisTruk,
        namaDriver: formData.namaDriver,
        noPol: formData.noPol,
        jamMuat: purchase_formatTime(jamMuatDate),
        volA: volA,
        harga: formData.harga,
        jumlahKotor: jumlahKotor,
        melops: formData.melops,
        melman: formData.melman,
        melckr: formData.melckr,
        kantor: formData.kantor,
        mandor: formData.mandor,
        statusPdf: existingRow[14] || '',
        linkPdf: existingRow[16] || '',
        p: formData.p,
        l: formData.l,
        t: formData.t,
        vol: vol,
        p1: formData.p1,
        l1: formData.l1,
        t1: formData.t1,
        volTambahan: volTambahan,
        grandTotal: grandTotal,
        jenisTransaksi: formData.jenisTransaksi, // NEW
        hargaDO: hargaDOFlat, // NEW
        ongkosGendong: totalOngkosGendong // NEW
    };
    // Invalidate cached sales list
    try { const _c = CacheService.getScriptCache(); _c.remove('pembelian_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: 'Data berhasil diupdate', updatedData: updatedData };
  } catch (error) {
    console.error("Error di purchase_updateData:", error, error.stack);
    return { success: false, message: 'Error mengupdate data: ' + error.message };
  }
}

function purchase_deleteData(noNotaToDelete) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_delete')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menghapus data pembelian (membutuhkan "pembelian_delete").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Pembelian');
    if (!sheet) return { success: false, message: 'Sheet Daftar_Pembelian tidak ditemukan' };

    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1);
    const notaValues = dataRange.getValues();
    let rowIndexInSheet = -1;

    for (let i = 0; i < notaValues.length; i++) {
      if (String(notaValues[i][0]) === String(noNotaToDelete)) {
        rowIndexInSheet = i + 2;
        break;
      }
    }

    if (rowIndexInSheet === -1) {
      return { success: false, message: 'Data dengan NO.NOTA ' + noNotaToDelete + ' tidak ditemukan' };
    }
    sheet.deleteRow(rowIndexInSheet);
    // Invalidate cached sales list
    try { const _c = CacheService.getScriptCache(); _c.remove('pembelian_allSales'); _c.put('dashboard_cb', String(Date.now()), 21600); _c.put('dashboarddepo_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true, message: 'Data berhasil dihapus', deletedNoNota: parseInt(noNotaToDelete) };
  } catch (error) {
    console.error("Error di purchase_deleteData:", error, error.stack);
    return { success: false, message: 'Error menghapus data: ' + error.message };
  }
}

// --- PDF Generation Functions (Prefix with 'purchase_') ---
// Modified to handle multiple invoice types for DO
function purchase_getInvoiceHtml(noNota, invoiceType = 'pembelian_biasa') {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk membuat HTML invoice pembelian (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Daftar_Pembelian');

  const data = sheet.getDataRange().getValues();
  const salesDataRow = data.slice(1).find(row => row[0] == noNota);
  if (!salesDataRow) {
    return { success: false, message: 'Data dengan NO.NOTA ' + noNota + ' tidak ditemukan.' };
  }

  const expectedCols = 30; // Adjusted for new column count (Supplier added)
  while (salesDataRow.length < expectedCols) {
      salesDataRow.push('');
  }

  const jenisPasirForIndex = salesDataRow[1];
  let indexValueForPdf = '0';
  try {
    const jenisLower = String(jenisPasirForIndex).toLowerCase();
    // Jika DO dan ada supplier, coba dari Harga_DO
    if (String(salesDataRow[26] || '') === 'Pembelian DO') {
      const supplier = salesDataRow[29] || '';
      if (supplier) {
        const doData = purchase_getHargaDOData();
        const match = doData.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === jenisLower && String(h.supplier || '').toLowerCase() === String(supplier || '').toLowerCase());
        if (match && typeof match.restan === 'number' && isFinite(match.restan) && match.restan >= 0) {
          indexValueForPdf = String(match.restan);
        }
      }
    }
    // Fallback ke Harga_Beli
    if (indexValueForPdf === '0') {
      const hb = purchase_getHargaBeliData();
      const rec = hb.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === jenisLower);
      if (rec && typeof rec.restan === 'number' && isFinite(rec.restan) && rec.restan >= 0) {
        indexValueForPdf = String(rec.restan);
      }
    }
  } catch (e) { }

  // Calculate total jasa using raw values
  const melopsRaw = parseFloat(salesDataRow[10]) || 0;
  const melmanRaw = parseFloat(salesDataRow[11]) || 0;
  const melckrRaw = parseFloat(salesDataRow[12]) || 0;
  const kantorRaw = parseFloat(salesDataRow[13]) || 0;
  const totalJasaRaw = melopsRaw + melmanRaw + melckrRaw + kantorRaw;

  // Fetch Harga_DO data to get Harga_Ongkos_Gendong_Per_M3
  const hargaDOData = purchase_getHargaDOData();
  const selectedHargaDO = hargaDOData.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(jenisPasirForIndex).toLowerCase());
  const hargaOngkosGendongPerM3 = selectedHargaDO ? selectedHargaDO.hargaOngkosGendong : 0;


  const salesDataForPdf = {
      noNota: salesDataRow[0],
      jenisPasir: salesDataRow[1],
      tanggal: purchase_formatDate(salesDataRow[2]),
      jenisTruk: salesDataRow[3],
      namaDriver: salesDataRow[4],
      noPol: salesDataRow[5],
      jamMuat: purchase_formatTime(salesDataRow[6]),
      volA: salesDataRow[7],
      harga: purchase_formatRupiahServer(salesDataRow[8]), // This is Harga_Beli for regular, Harga_DO for DO
      jumlahKotor: purchase_formatRupiahServer(salesDataRow[9]),
      melops: purchase_formatRupiahServer(salesDataRow[10]), // Formatted for display
      melman: purchase_formatRupiahServer(salesDataRow[11]),
      melckr: purchase_formatRupiahServer(salesDataRow[12]),
      kantor: purchase_formatRupiahServer(salesDataRow[13]),
      totalJasa: purchase_formatRupiahServer(totalJasaRaw), // NEW: Formatted total jasa
      mandor: salesDataRow[15],
      p: salesDataRow[17],
      l: salesDataRow[18],
      t: salesDataRow[19],
      vol: salesDataRow[20],
      p1: salesDataRow[21],
      l1: salesDataRow[22],
      t1: salesDataRow[23],
      volTambahan: salesDataRow[24],
      grandTotal: purchase_formatRupiahServer(salesDataRow[25]),
      jenisTransaksi: salesDataRow[26] || 'Pembelian Reguler', // NEW
      hargaDO: purchase_formatRupiahServer(salesDataRow[27]), // NEW: Harga DO (flat)
      ongkosGendong: purchase_formatRupiahServer(salesDataRow[28]), // NEW: Total Ongkos Gendong (already rounded in calculateAllValues)
      supplier: salesDataRow[29] || '', // NEW: Supplier DO (optional)
      hargaOngkosGendongPerM3: purchase_formatRupiahServer(hargaOngkosGendongPerM3), // NEW: Harga per M3 formatted
      indexValue: indexValueForPdf
  };

  try {
    let htmlTemplate;
    if (salesDataForPdf.jenisTransaksi === 'Pembelian DO') {
        htmlTemplate = HtmlService.createTemplateFromFile('PembelianDOInvoiceTemplate'); // Use new template for DO
        htmlTemplate.invoiceType = invoiceType; // Pass the specific invoice type for rendering
    } else {
        htmlTemplate = HtmlService.createTemplateFromFile('PembelianInvoiceTemplate'); // Original template for regular
    }
    
    htmlTemplate.data = salesDataForPdf;
    const invoiceHtml = htmlTemplate.evaluate().getContent();
    return { success: true, html: invoiceHtml };
  } catch (e) {
    console.error("Error generating invoice HTML: " + e.message);
    return { success: false, message: "Gagal membuat HTML invoice: " + e.message };
  }
}

// Modified to handle multiple invoice types for DO
function purchase_savePdfInvoice(noNota) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_pdf_create')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk menyimpan PDF invoice pembelian (membutuhkan "pembelian_pdf_create").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Daftar_Pembelian');
    if (!sheet) return { success: false, message: 'Sheet Daftar_Pembelian tidak ditemukan' };

    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    let salesDataRow = null;
    let actualRowIndexInSheet = -1;

    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(noNota)) {
        salesDataRow = data[i];
        actualRowIndexInSheet = i + 2;
        break;
      }
    }

    if (!salesDataRow) {
      return { success: false, message: 'Data dengan NO.NOTA ' + noNota + ' tidak ditemukan untuk PDF.' };
    }
    
    const expectedCols = 29; // Adjusted for new column count
    if (salesDataRow.length < expectedCols) {
        while (salesDataRow.length < expectedCols) {
            salesDataRow.push('');
        }
    }

    const jenisPasirForIndex = salesDataRow[1];
    let indexValueForPdf = '0';
    try {
        const hb = purchase_getHargaBeliData();
        const rec = hb.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(jenisPasirForIndex).toLowerCase());
        if (rec && typeof rec.restan === 'number' && isFinite(rec.restan) && rec.restan >= 0) {
            indexValueForPdf = String(rec.restan);
        }
    } catch (e) {
        // biarkan default '0'
    }

    // Calculate total jasa using raw values
    const melopsRaw = parseFloat(salesDataRow[10]) || 0;
    const melmanRaw = parseFloat(salesDataRow[11]) || 0;
    const melckrRaw = parseFloat(salesDataRow[12]) || 0;
    const kantorRaw = parseFloat(salesDataRow[13]) || 0;
    const totalJasaRaw = melopsRaw + melmanRaw + melckrRaw + kantorRaw;

    // Fetch Harga_DO data to get Harga_Ongkos_Gendong_Per_M3
    const hargaDOData = purchase_getHargaDOData();
    const selectedHargaDO = hargaDOData.find(h => h.jenisPasir && String(h.jenisPasir).toLowerCase() === String(jenisPasirForIndex).toLowerCase());
    const hargaOngkosGendongPerM3 = selectedHargaDO ? selectedHargaDO.hargaOngkosGendong : 0;

    const salesDataForPdf = {
        noNota: salesDataRow[0],
        jenisPasir: salesDataRow[1],
        tanggal: purchase_formatDate(salesDataRow[2]),
        jenisTruk: salesDataRow[3],
        namaDriver: salesDataRow[4],
        noPol: salesDataRow[5],
        jamMuat: purchase_formatTime(salesDataRow[6]),
        volA: salesDataRow[7],
        harga: purchase_formatRupiahServer(salesDataRow[8]),
        jumlahKotor: purchase_formatRupiahServer(salesDataRow[9]),
        melops: purchase_formatRupiahServer(salesDataRow[10]),
        melman: purchase_formatRupiahServer(salesDataRow[11]),
        melckr: purchase_formatRupiahServer(salesDataRow[12]),
        kantor: purchase_formatRupiahServer(salesDataRow[13]),
        totalJasa: purchase_formatRupiahServer(totalJasaRaw), // NEW: Formatted total jasa
        mandor: salesDataRow[15],
        p: salesDataRow[17],
        l: salesDataRow[18],
        t: salesDataRow[19],
        vol: salesDataRow[20],
        p1: salesDataRow[21],
        l1: salesDataRow[22],
        t1: salesDataRow[23],
        volTambahan: salesDataRow[24],
        grandTotal: purchase_formatRupiahServer(salesDataRow[25]),
        jenisTransaksi: salesDataRow[26] || 'Pembelian Reguler', // NEW
        hargaDO: purchase_formatRupiahServer(salesDataRow[27]), // NEW
        ongkosGendong: purchase_formatRupiahServer(salesDataRow[28]), // NEW (already rounded)
        hargaOngkosGendongPerM3: purchase_formatRupiahServer(hargaOngkosGendongPerM3), // NEW: Harga per M3 formatted
        indexValue: indexValueForPdf
    };

    const folder = DriveApp.getFolderById(PURCHASE_INVOICE_FOLDER_ID);
    const pdfs = [];
    let pdfUrl = '';
    let pdfName = '';

    if (salesDataForPdf.jenisTransaksi === 'Pembelian DO') {
        const invoiceTypes = ['pembelian_do', 'nota_do', 'ongkos_gendong'];
        const invoiceTitles = {
            'pembelian_do': `Invoice_Pembelian_DO_NoNota_${noNota}`,
            'nota_do': `Nota_DO_NoNota_${noNota}`,
            'ongkos_gendong': `Nota_Ongkos_Gendong_NoNota_${noNota}`
        };

        for (const type of invoiceTypes) {
            const htmlTemplate = HtmlService.createTemplateFromFile('PembelianDOInvoiceTemplate');
            htmlTemplate.data = salesDataForPdf;
            htmlTemplate.invoiceType = type;
            const invoiceHtml = htmlTemplate.evaluate().getContent();
            const blob = Utilities.newBlob(invoiceHtml, MimeType.HTML).getAs(MimeType.PDF);
            pdfs.push({ blob: blob, name: invoiceTitles[type] + '.pdf' });
        }

        // Create a single combined PDF if needed, or save as separate files
        // For now, let's save them as separate files as requested "3 rangkap"
        const createdFilesUrls = [];
        for (const pdf of pdfs) {
            const file = folder.createFile(pdf.blob.setName(pdf.name));
            createdFilesUrls.push(file.getUrl());
        }
        pdfUrl = createdFilesUrls.join(', '); // Store all URLs
        pdfName = `DO_Invoices_NoNota_${noNota}.pdf`; // A generic name for the set
    } else {
        const htmlTemplate = HtmlService.createTemplateFromFile('PembelianInvoiceTemplate');
        htmlTemplate.data = salesDataForPdf;
        const invoiceHtml = htmlTemplate.evaluate().getContent();
        const blob = Utilities.newBlob(invoiceHtml, MimeType.HTML).getAs(MimeType.PDF);
        pdfName = `Invoice_Pembelian_NoNota_${noNota}.pdf`;
        const pdfFile = folder.createFile(blob.setName(pdfName));
        pdfUrl = pdfFile.getUrl();
    }

    if (actualRowIndexInSheet !== -1) {
        sheet.getRange(actualRowIndexInSheet, 15).setValue('PDF Dibuat');
        sheet.getRange(actualRowIndexInSheet, 17).setValue(pdfUrl);
    }
    
    const nextNoNota = purchase_getNextNoNota();

    return { 
        success: true, 
        message: `PDF berhasil dibuat dan disimpan di Drive: ${pdfUrl}`, 
        pdfUrl: pdfUrl,
        nextNoNota: nextNoNota
    };

  } catch (error) {
    console.error("Error di purchase_savePdfInvoice:", error, error.stack);
    return { success: false, message: 'Error membuat PDF: ' + error.message + (error.fileName ? ' di file ' + error.fileName : '') + (error.lineNumber ? ' baris ' + error.lineNumber + ' di ' + error.fileName : '') };
  }
}

function parseDateFromStringGS(dateString) { // dd/MM/yyyy
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split('/');
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return new Date(0); // return epoch if invalid
}


function purchase_getLoggedInUsername() {
  try {
    const loggedInUser = getActiveUserSession(); 
    return loggedInUser ? loggedInUser.fullName : '';
  } catch (e) {
    return '';
  }
}

/**
 * Mengambil data pembelian yang difilter berdasarkan rentang tanggal dan nama mandor.
 * Fungsi ini dipanggil dari sisi klien untuk tab Kalkulator Pembelian.
 * @param {string} startDateString Tanggal mulai dalam format YYYY-MM-DD.
 * @param {string} endDateString Tanggal akhir dalam format YYYY-MM-DD.
 * @param {string} mandorName Nama mandor untuk filter.
 * @returns {Array<Object>} Array objek data pembelian yang difilter dan diformat.
 */
function getFilteredPurchaseData(startDateString, endDateString, mandorName) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk melihat data pembelian yang difilter (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---

  let allPurchases = purchase_getAllSalesData();
  if (!allPurchases || allPurchases.length === 0) {
    return { purchaseData: [], summaryByJenisPasir: {} }; // Kembalikan objek kosong
  }
  
  // Parsing tanggal dari format dd-mm-yyyy
  const partsStart = startDateString.split('-');
  const startDate = new Date(parseInt(partsStart[2]), parseInt(partsStart[1]) - 1, parseInt(partsStart[0]));
  
  const partsEnd = endDateString.split('-');
  const endDate = new Date(parseInt(partsEnd[2]), parseInt(partsEnd[1]) - 1, parseInt(partsEnd[0]));

  endDate.setHours(23, 59, 59, 999);

  const filteredData = allPurchases.filter(row => {
    if (!row.tanggal) {
        return false;
    }
    const rowDate = parseDateFromStringGS(row.tanggal); // parseDateFromStringGS sudah ada dan menggunakan format dd/MM/yyyy
    const rowMandor = String(row.mandor || '').trim(); 
    const dateMatch = rowDate.getTime() >= startDate.getTime() && rowDate.getTime() <= endDate.getTime();
    const mandorMatch = !mandorName || mandorName === "" || rowMandor === mandorName;
    return dateMatch && mandorMatch;
  });

  // --- BAGIAN BARU: Agregasi Data Berdasarkan Jenis Pasir ---
  const summaryByJenisPasir = filteredData.reduce((acc, row) => {
    const jenisPasir = row.jenisPasir || 'Tidak Diketahui';
    const jumlahKotor = parseFloat(row.jumlahKotor) || 0;
    const volume = parseFloat(row.volA) || 0;

    if (!acc[jenisPasir]) {
      acc[jenisPasir] = {
        totalJumlahKotor: 0,
        totalVolume: 0
      };
    }
    acc[jenisPasir].totalJumlahKotor += jumlahKotor;
    acc[jenisPasir].totalVolume += volume;
    return acc;
  }, {});
  // --- AKHIR BAGIAN BARU ---

  // Format data untuk tabel (seperti sebelumnya)
  const formattedTableData = filteredData.map(row => {
    const newRow = { ...row };
    newRow.jumlahKotor = purchase_formatRupiahServer(parseFloat(newRow.jumlahKotor || 0));
    newRow.melops = purchase_formatRupiahServer(parseFloat(newRow.melops || 0));
    newRow.melman = purchase_formatRupiahServer(parseFloat(newRow.melman || 0));
    newRow.melckr = purchase_formatRupiahServer(parseFloat(newRow.melckr || 0));
    newRow.kantor = purchase_formatRupiahServer(parseFloat(newRow.kantor || 0));
    return newRow;
  });

  // Kembalikan objek yang berisi kedua set data
  return {
    purchaseData: formattedTableData,
    summaryByJenisPasir: summaryByJenisPasir
  };
}

function getUniqueMandorNames() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mendapatkan nama mandor unik (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  let allPurchases = purchase_getAllSalesData();

  if (!allPurchases || allPurchases.length === 0) {
    return [];
  }

  const mandorNames = new Set();
  allPurchases.forEach(row => {
    const mandor = String(row.mandor || '').trim();
    if (mandor) {
      mandorNames.add(mandor);
    }
  });

  return Array.from(mandorNames).sort();
}

/**
 * Mengambil data pembelian untuk laporan harian dengan filter.
 * @param {string} targetDateString - Tanggal spesifik dalam format 'YYYY-MM-DD'.
 * @param {string} filterMonthString - Bulan filter dalam format 'YYYY-MM'.
 * @param {string} filterJenisPasir - Jenis pasir untuk difilter.
 * @return {object} Object berisi data dan pesan.
 */
function getLaporanPembelianData(startDateString, endDateString, filterJenisPasir) {
  try {
    let allPurchases = purchase_getAllSalesData();
    let filteredPurchases = allPurchases;
    let message = null;

    if (!startDateString) {
        const today = new Date();
        startDateString = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
        endDateString = startDateString;
    }
    
    const startDate = new Date(startDateString);
    startDate.setHours(0, 0, 0, 0);

    const endDate = endDateString ? new Date(endDateString) : new Date(startDateString);
    endDate.setHours(23, 59, 59, 999);

    filteredPurchases = filteredPurchases.filter(item => {
        if (!item.tanggal) return false;
        const itemDate = parseDateFromStringGS(item.tanggal);
        return itemDate && itemDate.getTime() >= startDate.getTime() && itemDate.getTime() <= endDate.getTime();
    });

    if (filterJenisPasir && filterJenisPasir !== "") {
      filteredPurchases = filteredPurchases.filter(item => item.jenisPasir === filterJenisPasir);
    }

    if (filteredPurchases.length === 0) {
        message = "Tidak ada data pembelian yang ditemukan untuk kriteria yang dipilih.";
    }
    
    filteredPurchases.sort((a, b) => {
      const dateA = parseDateFromStringGS(a.tanggal);
      const dateB = parseDateFromStringGS(b.tanggal);
      if (dateA && dateB) {
        if (dateB.getTime() !== dateA.getTime()) {
          return dateB.getTime() - dateA.getTime();
        }
      }
      return (parseInt(b.noNota) || 0) - (parseInt(a.noNota) || 0);
    });

    return { data: filteredPurchases, message: message };

  } catch (error) {
    return { data: [], message: "Terjadi kesalahan server saat mengambil data pembelian: " + error.message };
  }
}

/**
 * Optimized export: server fetches filtered data to avoid large client->server payload.
 */
function exportToSpreadsheetServer_PembelianByFilter(startDateString, endDateString, filterJenisPasir, reportTypeTitle, overallPeriodTitle) {
  try {
    const resp = getLaporanPembelianData(startDateString, endDateString, filterJenisPasir);
    const data = (resp && resp.data) ? resp.data : [];
    return exportToSpreadsheetServer_Pembelian(data, reportTypeTitle, overallPeriodTitle);
  } catch (e) {
    return { success: false, message: 'Gagal export: ' + (e && e.message ? e.message : String(e)) };
  }
}

/**
 * Mendapatkan opsi unik untuk jenis pasir pembelian.
 * @return {Array<string>} Array berisi nama jenis pasir unik.
 */
function getJenisPasirOptionsPembelian() {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_read')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mendapatkan opsi jenis pasir pembelian (membutuhkan "pembelian_read").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  try {
    const hargaBeliData = purchase_getHargaBeliData();
    const uniqueJenisPasir = [...new Set(hargaBeliData.map(item => item.jenisPasir).filter(jp => jp))];
    return uniqueJenisPasir.sort();
  } catch (error) {
    return [];
  }
}

function exportToSpreadsheetServer_Pembelian(tableData, reportTypeTitle, overallPeriodTitle) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_report_export')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mengekspor laporan pembelian ke spreadsheet (membutuhkan "pembelian_report_export").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  try {
    if (!tableData || tableData.length === 0) {
      return { success: false, message: "Tidak ada data untuk diekspor." };
    }

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
    const safeOverallPeriodTitle = overallPeriodTitle.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
    const spreadsheetName = `${reportTypeTitle.replace(/\s+/g, '_')}_${safeOverallPeriodTitle}_${timestamp}`;
    const ss = SpreadsheetApp.create(spreadsheetName);

    try {
      if (typeof LAPORAN_PEMBELIAN_FOLDER_ID !== 'undefined' && LAPORAN_PEMBELIAN_FOLDER_ID) {
        const folder = DriveApp.getFolderById(LAPORAN_PEMBELIAN_FOLDER_ID);
        DriveApp.getFileById(ss.getId()).moveTo(folder);
      }
    } catch (folderError) {
      // Abaikan jika folder tidak ditemukan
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
    const headersPembelian = ["NO.", "DEPO", "TANGGAL", "NAMA DRIVER", "NOPOL.", "JAM MUAT", "NO. NOTA", "VOL (m³)", "HARGA /m³", "TOTAL"];
    const numColsPembelian = headersPembelian.length;

    const colIndexNo = headersPembelian.indexOf("NO.") + 1;
    const colIndexJamMuat = headersPembelian.indexOf("JAM MUAT") + 1;
    const colIndexNoNota = headersPembelian.indexOf("NO. NOTA") + 1;
    const colIndexVol = headersPembelian.indexOf("VOL (m³)") + 1;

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
      sheet.setHiddenGridlines(true);

      let currentRow = 1;

      let titleRangePemb = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      titleRangePemb.setValue(reportTypeTitle).setFontWeight("bold").setFontSize(14).setHorizontalAlignment("center");
      titleRangePemb.mergeAcross();
      currentRow++;
      
      // ===== BARIS YANG DIPERBAIKI =====
      let dateTitleRangePemb = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      // ===================================
      
      dateTitleRangePemb.setValue(`Tanggal Data: ${dateKey}`).setFontSize(12).setHorizontalAlignment("center");
      dateTitleRangePemb.mergeAcross();
      currentRow++;
      currentRow++;
      let totalVolKering = 0,
        grandTotalKering = 0;
      let totalVolKombor = 0,
        grandTotalKombor = 0;
      let noKering = 1,
        noKombor = 1;

      const dataKering = dailyData.filter(d => d.jenisPasir && String(d.jenisPasir).toLowerCase().includes('pasir kering'));
      const dataKombor = dailyData.filter(d => d.jenisPasir && String(d.jenisPasir).toLowerCase().includes('pasir kombor'));

      // --- PASIR KERING ---
      const pasirKeringTitleRange = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      pasirKeringTitleRange.mergeAcross().setValue("PASIR KERING").setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");
      currentRow++;
      let headerRangeKeringPemb = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      headerRangeKeringPemb.setValues([headersPembelian]).setBackground("#e0e0e0").setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
      headerRangeKeringPemb.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      currentRow++;
      if (dataKering.length > 0) {
        const dataRowsKering = dataKering.map(item => {
          const vol = Math.round(((parseFloat(item.volA) || 0) * 10)) / 10;
          const harga = parseFloat(item.harga) || 0;
          const total = parseFloat(item.jumlahKotor) || 0;
          totalVolKering += vol;
          grandTotalKering += total;
          return [
            noKering++, item.depo || "KRAKITAN", item.tanggal, item.namaDriver, item.noPol,
            item.jamMuat, item.noNota, vol, harga, total
          ];
        });
        const dataRangeKering = sheet.getRange(currentRow, 1, dataRowsKering.length, numColsPembelian);
        dataRangeKering.setValues(dataRowsKering)
          .setFontSize(10).setVerticalAlignment("middle");
        dataRangeKering.setNumberFormat("@");
        sheet.getRange(currentRow, colIndexNo, dataRowsKering.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexJamMuat, dataRowsKering.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexNoNota, dataRowsKering.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexVol, dataRowsKering.length, 1).setNumberFormat("0.0").setHorizontalAlignment("right");
        sheet.getRange(currentRow, 9, dataRowsKering.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right");
        sheet.getRange(currentRow, 10, dataRowsKering.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right");
        dataRangeKering.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow += dataRowsKering.length;
        const totalKeringRange = sheet.getRange(currentRow, 1, 1, numColsPembelian - 3);
        totalKeringRange.merge();
        totalKeringRange.setValue("Total Pasir Kering:").setHorizontalAlignment("center").setFontWeight("bold").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, colIndexVol).setValue(Math.round(totalVolKering*10)/10).setNumberFormat("0.0").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 9).setValue("").setBackground("#f0f0f0");
        sheet.getRange(currentRow, 10).setValue(grandTotalKering).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 1, 1, numColsPembelian).setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow++;
      } else {
        sheet.getRange(currentRow, 1, 1, numColsPembelian).merge();
        sheet.getRange(currentRow, 1).setValue("Tidak ada data untuk Pasir Kering.").setFontStyle("italic").setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
      }
      currentRow++;
      
      // --- PASIR KOMBOR ---
      const pasirKomborTitleRange = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      pasirKomborTitleRange.mergeAcross().setValue("PASIR KOMBOR").setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");
      currentRow++;
      let headerRangeKomborPemb = sheet.getRange(currentRow, 1, 1, numColsPembelian);
      headerRangeKomborPemb.setValues([headersPembelian]).setBackground("#e0e0e0").setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle");
      headerRangeKomborPemb.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      currentRow++;
      if (dataKombor.length > 0) {
        const dataRowsKombor = dataKombor.map(item => {
          const vol = Math.round(((parseFloat(item.volA) || 0) * 10)) / 10;
          const harga = parseFloat(item.harga) || 0;
          const total = parseFloat(item.jumlahKotor) || 0;
          totalVolKombor += vol;
          grandTotalKombor += total;
          return [
            noKombor++, item.depo || "KRAKITAN", item.tanggal, item.namaDriver, item.noPol,
            item.jamMuat, item.noNota, vol, harga, total
          ];
        });
        const dataRangeKombor = sheet.getRange(currentRow, 1, dataRowsKombor.length, numColsPembelian);
        dataRangeKombor.setValues(dataRowsKombor)
          .setFontSize(10).setVerticalAlignment("middle");
        dataRangeKombor.setNumberFormat("@");
        sheet.getRange(currentRow, colIndexNo, dataRowsKombor.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexJamMuat, dataRowsKombor.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexNoNota, dataRowsKombor.length, 1).setHorizontalAlignment("center");
        sheet.getRange(currentRow, colIndexVol, dataRowsKombor.length, 1).setNumberFormat("0.0").setHorizontalAlignment("right");
        sheet.getRange(currentRow, 9, dataRowsKombor.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right");
        sheet.getRange(currentRow, 10, dataRowsKombor.length, 1).setNumberFormat(currencyFormat).setHorizontalAlignment("right");
        dataRangeKombor.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow += dataRowsKombor.length;
        const totalKomborRange = sheet.getRange(currentRow, 1, 1, numColsPembelian - 3);
        totalKomborRange.merge();
        totalKomborRange.setValue("Total Pasir Kombor:").setHorizontalAlignment("center").setFontWeight("bold").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, colIndexVol).setValue(Math.round(totalVolKombor*10)/10).setNumberFormat("0.0").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 9).setValue("").setBackground("#f0f0f0");
        sheet.getRange(currentRow, 10).setValue(grandTotalKombor).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10).setBackground("#f0f0f0");
        sheet.getRange(currentRow, 1, 1, numColsPembelian).setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
        currentRow++;
      } else {
        sheet.getRange(currentRow, 1, 1, numColsPembelian).merge();
        sheet.getRange(currentRow, 1).setValue("Tidak ada data untuk Pasir Kombor.").setFontStyle("italic").setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
      }
      currentRow++;

      sheet.getRange(currentRow, 1, 1, numColsPembelian).mergeAcross();
      currentRow++;
      const dailyGrandTotalVol = Math.round((totalVolKering + totalVolKombor) * 10) / 10;
      const dailyGrandTotalOverall = grandTotalKering + grandTotalKombor;

      let summaryLabelColPemb = Math.max(1, numColsPembelian - 3);
      let summaryValueColVol = numColsPembelian;
      let summaryValueColOverall = numColsPembelian;

      const grandTotalVolLabelRange = sheet.getRange(currentRow, summaryLabelColPemb, 1, summaryValueColVol - summaryLabelColPemb);
      grandTotalVolLabelRange.mergeAcross().setValue("Grand Total Volume (m³):").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, summaryValueColVol).setValue(dailyGrandTotalVol).setNumberFormat("0.0").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, 1, 1, numColsPembelian).setBorder(false, false, false, false, false, false);
      currentRow++;
      const grandTotalOverallLabelRange = sheet.getRange(currentRow, summaryLabelColPemb, 1, summaryValueColOverall - summaryLabelColPemb);
      grandTotalOverallLabelRange.mergeAcross().setValue("Grand Total Keseluruhan:").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, summaryValueColOverall).setValue(dailyGrandTotalOverall).setNumberFormat(currencyFormat).setFontWeight("bold").setHorizontalAlignment("right").setFontSize(10);
      sheet.getRange(currentRow, 1, 1, numColsPembelian).setBorder(false, false, false, false, false, false);
      currentRow++;

      sheet.setColumnWidth(colIndexNo, 40);
      sheet.setColumnWidth(colIndexNoNota, 80);
      for (let i = 1; i <= numColsPembelian; i++) {
        if (i !== colIndexNo && i !== colIndexNoNota) {
          sheet.autoResizeColumn(i);
          const currentWidth = sheet.getColumnWidth(i);
          sheet.setColumnWidth(i, currentWidth + 10);
        }
      }
    }

    if (ss.getSheets().length > 1 && ss.getSheetByName("Sheet1")) {
      try {
        ss.deleteSheet(ss.getSheetByName("Sheet1"));
      } catch (e) {
        // abaikan
      }
    }

    return { success: true, url: ss.getUrl(), name: ss.getName() };
  } catch (e) {
    return { success: false, message: "Gagal membuat Spreadsheet Pembelian: " + e.toString() };
  }
}

function exportLaporanPembelianToPdfServer(reportDataFromClient, summaryDataFromClient, overallPeriodTitle) {
  // --- BLOK KEAMANAN (Pola Baru) ---
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'pembelian_report_export')) {
    throw new Error('Akses ditolak. Anda tidak memiliki izin untuk mengekspor laporan pembelian ke PDF (membutuhkan "pembelian_report_export").');
  }
  // --- AKHIR BLOK KEAMANAN ---
  try {
     if (!reportDataFromClient || reportDataFromClient.length === 0) {
      return { success: false, message: "Tidak ada data untuk membuat PDF." };
    }

    const reportTypeTitle = "REKAP PEMBELIAN";
    let combinedHtmlContent = "";
    const groupedData = reportDataFromClient.reduce((acc, item) => {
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
    for (const dateKey of sortedDates) {
      const dailyData = groupedData[dateKey];
      
      // --- PERUBAHAN: Memfilter data berdasarkan kata kunci ---
      const dataKering = dailyData.filter(item => item.jenisPasir && String(item.jenisPasir).toLowerCase().includes('pasir kering'));
      const dataKombor = dailyData.filter(item => item.jenisPasir && String(item.jenisPasir).toLowerCase().includes('pasir kombor'));
      
      const summaryKering = {
        totalVol: dataKering.reduce((sum, item) => sum + (parseFloat(item.volA) || 0), 0).toFixed(1),
        grandTotal: dataKering.reduce((sum, item) => sum + (parseFloat(item.jumlahKotor) || 0), 0)
      };
      
      const summaryKombor = {
        totalVol: dataKombor.reduce((sum, item) => sum + (parseFloat(item.volA) || 0), 0).toFixed(1),
        grandTotal: dataKombor.reduce((sum, item) => sum + (parseFloat(item.jumlahKotor) || 0), 0)
      };
      // --- AKHIR PERUBAHAN ---

      const htmlTemplate = HtmlService.createTemplateFromFile('LaporanPembelianTemplate');
      
      // Mengirim data yang sudah difilter ke template
      htmlTemplate.dataKering = dataKering;
      htmlTemplate.dataKombor = dataKombor;
      htmlTemplate.summaryKering = summaryKering;
      htmlTemplate.summaryKombor = summaryKombor;
      
      htmlTemplate.reportTitle = reportTypeTitle;
      htmlTemplate.reportDateForTemplate = dateKey;

      combinedHtmlContent += htmlTemplate.evaluate().getContent();
      if (dateKey !== sortedDates[sortedDates.length - 1]) {
        combinedHtmlContent += '<div style="page-break-after:always;"></div>';
      }
    }
    
    const blob = Utilities.newBlob(combinedHtmlContent, MimeType.HTML, overallPeriodTitle + '.html').getAs(MimeType.PDF);
    const folderId = typeof LAPORAN_PEMBELIAN_FOLDER_ID !== 'undefined' ? LAPORAN_PEMBELIAN_FOLDER_ID : DriveApp.getRootFolder().getId();
    const folder = DriveApp.getFolderById(folderId);
    const safeOverallPeriodTitle = overallPeriodTitle.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
    const pdfName = `Laporan_Pembelian_${safeOverallPeriodTitle}_${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss")}.pdf`;

    const pdfFile = folder.createFile(blob.setName(pdfName));
    return { success: true, url: pdfFile.getUrl(), name: pdfFile.getName() };
  } catch (e) {
    return { success: false, message: "Gagal membuat PDF Pembelian: " + e.toString() };
  }
}

function parseDateFromStringGS(dateString) { // dd/MM/yyyy
  if (!dateString || typeof dateString !== 'string') return null;
  const parts = dateString.split('/');
  if (parts.length === 3) {
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  return new Date(0); // return epoch if invalid
}


function purchase_getLoggedInUsername() {
  try {
    const loggedInUser = getActiveUserSession(); 
    return loggedInUser ? loggedInUser.fullName : '';
  } catch (e) {
    return '';
  }
}

function clearCache() {
  const cache = CacheService.getScriptCache();
  cache.remove('hargaBeliData');
  cache.remove('hargaBeliData:v2');
  cache.remove('hargaDOData');
  cache.remove('hargaDOData:v2');
  console.log('Cache untuk hargaBeliData dan hargaDOData telah dihapus.');
}
