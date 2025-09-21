function dashboardDepo_defaultRange() {
  const today = new Date();
  return {
    start: new Date(today.getFullYear(), today.getMonth() - 1, 23),
    end: new Date(today.getFullYear(), today.getMonth(), 22)
  };
}

/**
 * =================================================================
 * BACKEND UNTUK DASHBOARD DEPO (VERSI REVISI & FIXED)
 * =================================================================
 * Perubahan:
 * 1. PENGHAPUSAN CACHE: Menghapus seluruh penggunaan `CacheService` untuk memastikan data selalu yang terbaru.
 * 2. PECAH FUNGSI: Fungsi `getDashboardDepoData` dipecah menjadi dua fungsi yang lebih kecil:
 * - `getDashboardKpis`: Hanya untuk mengambil data Key Performance Indicators (KPI).
 * - `getDashboardCharts`: Hanya untuk mengambil data Grafik.
 * **PENTING**: Anda perlu mengubah kode frontend (JavaScript) untuk memanggil kedua fungsi ini secara terpisah.
 * 3. Tujuannya adalah untuk mengatasi error "Argumen terlalu besar: value" dengan mengirimkan data dalam potongan yang lebih kecil.
 */

// Konstanta untuk nama sheet
const SHEET_RESTAN_ADJUSTMENTS = 'Restan_Adjustments';
const SHEET_STOCK_ADJUSTMENTS = 'Stock_Adjustments';


/**
 * Mengambil data KPI untuk dashboard.
 * @param {Array<string>} dateRangeISO - Array berisi 2 string tanggal ISO.
 * @returns {object} Objek berisi data KPI.
 */
function getDashboardKpis(dateRangeISO) {
  try {
    const penjualanData = _getSheetData(SHEET_PENJUALAN);
    const pembelianData = _getSheetData(SHEET_PEMBELIAN);
    const restanAdjustmentsData = _getSheetData(SHEET_RESTAN_ADJUSTMENTS);

    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);

    const filteredPenjualan = _filterDataByDate(penjualanData, 2, startDate, endDate);
    const filteredPembelian = _filterDataByDate(pembelianData, 2, startDate, endDate);

    const kpis = _calculateKpis(filteredPenjualan, filteredPembelian, penjualanData, pembelianData, restanAdjustmentsData);

    return { success: true, data: kpis };
  } catch (e) {
    console.error(`Error in getDashboardKpis: ${e.toString()}\n${e.stack}`);
    return { success: false, error: e.toString() };
  }
}

/**
 * Mengambil data Grafik untuk dashboard.
 * @param {Array<string>} dateRangeISO - Array berisi 2 string tanggal ISO.
 * @returns {object} Objek berisi data untuk semua grafik.
 */
function getDashboardCharts(dateRangeISO) {
  try {
    const penjualanData = _getSheetData(SHEET_PENJUALAN);
    const pembelianData = _getSheetData(SHEET_PEMBELIAN);

    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);

    const filteredPenjualan = _filterDataByDate(penjualanData, 2, startDate, endDate);
    const filteredPembelian = _filterDataByDate(pembelianData, 2, startDate, endDate);

    const charts = _prepareChartData(filteredPenjualan, filteredPembelian);

    return { success: true, data: charts };
  } catch (e) {
    console.error(`Error in getDashboardCharts: ${e.toString()}\n${e.stack}`);
    return { success: false, error: e.toString() };
  }
}

/**
 * Aggregator: gabungkan KPI dan Charts dalam satu panggilan untuk mengurangi round-trip.
 * Gunakan ScriptCache TTL pendek untuk mempercepat first load; invalidasi via 'dashboarddepo_cb'.
 */
function getDashboardDepoData(dateRangeISO) {
  try {
    let range;
    if (!dateRangeISO || dateRangeISO.length < 2) {
      range = dashboardDepo_defaultRange();
      dateRangeISO = [range.start.toISOString(), range.end.toISOString()];
    } else {
      range = { start: new Date(dateRangeISO[0]), end: new Date(dateRangeISO[1]) };
    }
    const startDate = new Date(range.start);
    startDate.setHours(0, 0, 0, 0);
    const endDate = new Date(range.end);
    endDate.setHours(23, 59, 59, 999);

    const penjualanData = _getSheetData(SHEET_PENJUALAN);
    const pembelianData = _getSheetData(SHEET_PEMBELIAN);
    const restanAdjustmentsData = _getSheetData(SHEET_RESTAN_ADJUSTMENTS);
    const stockAdjustmentsData = _getSheetData(SHEET_STOCK_ADJUSTMENTS);

    const filteredPenjualan = _filterDataByDate(penjualanData, 2, startDate, endDate);
    const filteredPembelian = _filterDataByDate(pembelianData, 2, startDate, endDate);

    const kpis = _calculateKpis(filteredPenjualan, filteredPembelian, penjualanData, pembelianData, restanAdjustmentsData, stockAdjustmentsData);
    const charts = _prepareChartData(filteredPenjualan, filteredPembelian);

    return { success: true, kpis: kpis, charts: charts };
  } catch (e) {
    console.error('Error in getDashboardDepoData: ' + e.toString());
    return { success: false, error: e.toString() };
  }
}

function getDashboardOperasional(dateRangeISO, sheetNameOpsional) {
  try {
    if (!dateRangeISO || dateRangeISO.length < 2) {
      const range = dashboardDepo_defaultRange();
      dateRangeISO = [range.start.toISOString(), range.end.toISOString()];
    }
    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);
    endDate.setHours(23,59,59,999);

    const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
    const sheetName = sheetNameOpsional || JURNALDEPO_SHEET_NAME;
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return { success: true, summary: { totalPemasukan: 0, totalPengeluaran: 0 }, charts: { 
        komposisiPemasukan: { labels: [], datasets: [{ data: [], backgroundColor: [] }] },
        komposisiPengeluaran: { labels: [], datasets: [{ data: [], backgroundColor: [] }] },
        trenSaldo: { labels: [], datasets: [{ label: 'Saldo', data: [] }] },
        topPengeluaran: { labels: [], datasets: [{ label: 'Beban', data: [] }] }
      }};
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: true, summary: { totalPemasukan: 0, totalPengeluaran: 0 }, charts: { 
        komposisiPemasukan: { labels: [], datasets: [{ data: [], backgroundColor: [] }] },
        komposisiPengeluaran: { labels: [], datasets: [{ data: [], backgroundColor: [] }] },
        trenSaldo: { labels: [], datasets: [{ label: 'Saldo', data: [] }] },
        topPengeluaran: { labels: [], datasets: [{ label: 'Beban', data: [] }] }
      }};
    }

    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

    // Indeks kolom berdasarkan template Jurnal Depo
    const COL_TANGGAL = 1; // 0-based
    const COL_JENIS = 2;
    const COL_KATEGORI = 3;
    const COL_DEBIT = 7;
    const COL_KREDIT = 8;

    // Filter rentang tanggal
    const inRange = data.filter(row => {
      const v = row[COL_TANGGAL];
      if (!v) return false;
      const d = (v instanceof Date) ? v : new Date(v);
      if (isNaN(d)) return false;
      return d >= startDate && d <= endDate;
    });
    // Saldo awal (sebelum periode)
    let openingDebit = 0;
    let openingKredit = 0;
    data.forEach(row => {
      const v = row[COL_TANGGAL];
      if (!v) return;
      const d = (v instanceof Date) ? v : new Date(v);
      if (isNaN(d)) return;
      if (d < startDate) {
        openingDebit += parseFloat(row[COL_DEBIT]) || 0;
        openingKredit += parseFloat(row[COL_KREDIT]) || 0;
      }
    });
    const openingBalance = openingDebit - openingKredit;

    // Totals
    let totalPemasukan = 0;
    let totalPengeluaran = 0;
    const pemasukanByKategori = {};
    const pengeluaranByKategori = {};
    const deltaByDate = {};

    inRange.forEach(row => {
      const tanggal = row[COL_TANGGAL];
      const d = (tanggal instanceof Date) ? tanggal : new Date(tanggal);
      const dateStr = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      const kategori = (row[COL_KATEGORI] || 'Lainnya').toString().trim() || 'Lainnya';
      const debit = parseFloat(row[COL_DEBIT]) || 0; // pemasukan
      const kredit = parseFloat(row[COL_KREDIT]) || 0; // pengeluaran

      totalPemasukan += debit;
      totalPengeluaran += kredit;

      if (debit > 0) pemasukanByKategori[kategori] = (pemasukanByKategori[kategori] || 0) + debit;
      if (kredit > 0) pengeluaranByKategori[kategori] = (pengeluaranByKategori[kategori] || 0) + kredit;

      const delta = debit - kredit;
      deltaByDate[dateStr] = (deltaByDate[dateStr] || 0) + delta;
    });

    // Tren saldo (kumulatif tanpa saldo awal)
    // Bangun daftar tanggal lengkap dalam periode
    const datesSorted = (function(){
      const arr = [];
      const tz = Session.getScriptTimeZone();
      const d0 = new Date(startDate.getTime());
      d0.setHours(0,0,0,0);
      const d1 = new Date(endDate.getTime());
      d1.setHours(0,0,0,0);
      for (let d = new Date(d0); d <= d1; d.setDate(d.getDate() + 1)) {
        arr.push(Utilities.formatDate(new Date(d), tz, 'yyyy-MM-dd'));
      }
      return arr;
    })();

    let running = openingBalance;
    const saldoSeries = datesSorted.map(date => {
      running += (deltaByDate[date] || 0);
      return running;
    });

    // Top beban
    const pengeluaranEntries = Object.entries(pengeluaranByKategori).sort((a,b)=> b[1]-a[1]).slice(0,7);
    const topBeban = {
      labels: pengeluaranEntries.map(e=> e[0]),
      datasets: [{ label: 'Beban', data: pengeluaranEntries.map(e=> e[1]), backgroundColor: '#dc3545' }]
    };

    // Komposisi (persentase) memanfaatkan helper yang ada
    const colors = ['#0d6efd', '#198754', '#ffc107', '#dc3545', '#0dcaf0', '#6f42c1', '#fd7e14'];
    const komposisiPemasukan = _createCompositionData(pemasukanByKategori, colors);
    const komposisiPengeluaran = _createCompositionData(pengeluaranByKategori, colors);

    const charts = {
      komposisiPemasukan: komposisiPemasukan,
      komposisiPengeluaran: komposisiPengeluaran,
      trenSaldo: { labels: datesSorted, datasets: [{ label: 'Saldo', data: saldoSeries, borderColor: '#0d6efd', backgroundColor: 'rgba(13,110,253,0.1)', fill: true, tension: 0.3, borderWidth: 2 }] },
      topPengeluaran: topBeban
    };

    return { success: true, summary: { totalPemasukan, totalPengeluaran }, charts };
  } catch (e) {
    console.error('Error in getDashboardOperasional: ' + e.toString());
    return { success: false, error: e.toString() };
  }
}

/**
 * Menyimpan data penyesuaian (pengurangan) stok restan ke sheet.
 * @param {object} adjustmentData - Data dari form modal.
 * @returns {object} Objek status keberhasilan.
 */
function saveRestanAdjustment(adjustmentData) {
  try {
    if (!adjustmentData.volume || adjustmentData.volume <= 0) throw new Error("Volume yang dikurangi harus lebih besar dari 0.");
    if (!adjustmentData.tanggal) throw new Error("Tanggal pengurangan wajib diisi.");

    // Gunakan logger terpusat agar skema konsisten (IN/OUT, dll.)
    try {
      if (typeof purchase_logRestanMovement === 'function') {
        purchase_logRestanMovement({
          tanggal: new Date(adjustmentData.tanggal),
          noNota: '',
          sumber: 'Manual',
          arah: 'OUT',
          jenisPasir: adjustmentData.jenisPasir,
          supplier: '',
          volume: parseFloat(adjustmentData.volume) || 0,
          catatan: adjustmentData.keterangan || 'Penyesuaian manual dari Dashboard'
        });
        return { success: true };
      }
    } catch (e) {
      // fallback bila fungsi tidak tersedia: simpan minimal
    }

    // Fallback minimal bila logger tidak tersedia: tetap catat ringkas
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_RESTAN_ADJUSTMENTS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_RESTAN_ADJUSTMENTS);
      sheet.appendRow(['Tanggal', 'Jenis Pasir', 'Volume Dikurangi', 'Keterangan']);
      sheet.getRange('A1:D1').setFontWeight('bold');
    }
    sheet.appendRow([
      new Date(adjustmentData.tanggal),
      adjustmentData.jenisPasir,
      adjustmentData.volume,
      adjustmentData.keterangan || ''
    ]);

    return { success: true };
  } catch (e) {
    console.error(`Error in saveRestanAdjustment: ${e.toString()}\n${e.stack}`);
    return { success: false, error: e.toString() };
  }
}

/**
 * Menghitung semua Key Performance Indicators (KPI).
 * @param {Array} filteredPenjualan - Data penjualan yang sudah difilter tanggal.
 * @param {Array} filteredPembelian - Data pembelian yang sudah difilter tanggal.
 * @param {Array} allPenjualan - Semua data penjualan (untuk stok kumulatif).
 * @param {Array} allPembelian - Semua data pembelian (untuk stok kumulatif).
 * @param {Array} allRestanAdjustments - Semua data penyesuaian restan.
 * @param {Array} allStockAdjustments - Semua data penyesuaian stok (IN/OUT).
 * @returns {object} Objek berisi nilai-nilai KPI.
 */
function _calculateKpis(filteredPenjualan, filteredPembelian, allPenjualan, allPembelian, allRestanAdjustments, allStockAdjustments) {
  const totalPenjualan = _sumColumn(filteredPenjualan, 9);
  const totalBiayaPembelian = _sumColumn(filteredPembelian, 9);
  
  const labaKotor = totalPenjualan - totalBiayaPembelian;

  // Menghitung volume per jenis pasir (berdasarkan kolom 1: Jenis Pasir)
  const volumePenjualanPerJenis = _groupDataByCategory(filteredPenjualan, 1, 7); // Kolom 7: Volume
  const volumePembelianPerJenis = _groupDataByCategory(filteredPembelian, 1, 7); // Kolom 7: Volume

  // Menghitung total nilai (rupiah) per jenis pasir (berdasarkan kolom 9: Total Harga)
  const totalPenjualanPerJenis = _groupDataByCategory(filteredPenjualan, 1, 9);
  const totalPembelianPerJenis = _groupDataByCategory(filteredPembelian, 1, 9);

  // Kalkulasi Stok Kumulatif
  const kumulatifBeliPerJenisRaw = _groupDataByCategory(allPembelian, 1, 7);
  const kumulatifJualPerJenisRaw = _groupDataByCategory(allPenjualan, 1, 7);
  const kumulatifBeliPerJenis = _mergeByNormalizedSandType(kumulatifBeliPerJenisRaw);
  const kumulatifJualPerJenis = _mergeByNormalizedSandType(kumulatifJualPerJenisRaw);
  // Penyesuaian Stok (IN/OUT) kumulatif sepanjang waktu
  const adjPerJenisRaw = _groupStockAdjustmentsByJenis(allStockAdjustments);
  const adjPerJenis = _mergeByNormalizedSandType(adjPerJenisRaw);
  const stokPerJenis = {};
  const allJenisPasir = [...new Set([
    ...Object.keys(kumulatifBeliPerJenis),
    ...Object.keys(kumulatifJualPerJenis),
    ...Object.keys(adjPerJenis || {})
  ])];
  
  allJenisPasir.forEach(jenis => {
    if(!jenis || jenis === 'Tidak Diketahui') return;
    stokPerJenis[jenis] = (kumulatifBeliPerJenis[jenis] || 0) - (kumulatifJualPerJenis[jenis] || 0) + (adjPerJenis[jenis] || 0);
  });

  // Fitur restan dipindahkan ke halaman Manajament Restan; tidak dihitung di dashboard.

  // Days of Cover (DOC): stok / rata-rata penjualan harian (berdasar data terfilter)
  const daysMap = _groupDataByDate(filteredPenjualan, 2, 7); // date -> total vol jual
  const numberOfDays = Object.keys(daysMap).length || 0;
  const avgPenjualanHarianPerJenis = {};
  const docPerJenis = {};
  Object.keys(volumePenjualanPerJenis).forEach(jenis => {
    const vol = volumePenjualanPerJenis[jenis] || 0;
    const avg = numberOfDays > 0 ? (vol / numberOfDays) : 0;
    avgPenjualanHarianPerJenis[jenis] = avg;
    const stok = stokPerJenis[jenis] || 0;
    docPerJenis[jenis] = (avg > 0) ? (stok / avg) : null; // null jika tidak ada penjualan
  });

  return {
    totalPenjualan,
    totalBiayaPembelian,
    jumlahTransaksiPenjualan: filteredPenjualan.length,
    jumlahTransaksiPembelian: filteredPembelian.length,
    volumePenjualanPerJenis,
    volumePembelianPerJenis,
    totalPenjualanPerJenis,
    totalPembelianPerJenis,
    stokPerJenis,
    totalStok: Object.values(stokPerJenis).reduce((a,b)=> a + (parseFloat(b)||0), 0),
    avgPenjualanHarianPerJenis,
    docPerJenis,
    labaKotor,
  };
}

// Normalisasi nama jenis pasir untuk konsolidasi stok
function _normalizeSandType(name) {
  const raw = (name || '').toString().trim().toLowerCase();
  if (!raw) return name;
  // Gabungkan variasi "Pasir Kering Talang" ke "Pasir Kering"
  if (raw.includes('kering') && raw.includes('talang')) return 'Pasir Kering';
  // Tambahkan aturan lain bila diperlukan
  // Kembalikan kapitalisasi awal bila ingin seragam
  // Sederhana: kapitalisasi tiap kata
  try {
    return raw.replace(/\b\w/g, c => c.toUpperCase());
  } catch (e) {
    return name;
  }
}

function _mergeByNormalizedSandType(mapObj) {
  const res = {};
  Object.keys(mapObj || {}).forEach(k => {
    const norm = _normalizeSandType(k);
    const val = parseFloat(mapObj[k]) || 0;
    if (!norm || norm === 'Tidak Diketahui') return;
    res[norm] = (res[norm] || 0) + val;
  });
  return res;
}

// Kelompokkan penyesuaian stok: IN sebagai +, OUT sebagai -
function _groupStockAdjustmentsByJenis(rows) {
  const acc = {};
  if (!rows || rows.length === 0) return acc;
  // Asumsi kolom: [Tanggal, Jenis Pasir, Arah, Volume, Keterangan, User, Timestamp]
  rows.forEach(r => {
    const jenis = (r[1] || '').toString().trim();
    const arah = (r[2] || '').toString().trim().toUpperCase();
    const vol = parseFloat(r[3]) || 0;
    if (!jenis || !vol) return;
    const sign = (arah === 'IN' || arah === '+') ? 1 : (arah === 'OUT' || arah === '-') ? -1 : 0;
    if (sign === 0) return;
    acc[jenis] = (acc[jenis] || 0) + sign * vol;
  });
  return acc;
}

/**
 * Simpan penyesuaian stok (IN/OUT) ke sheet Stock_Adjustments
 */
function saveStockAdjustment(adj) {
  try {
    const session = getActiveUserSession && getActiveUserSession();
    if (!session || !session.isLoggedIn) throw new Error('Sesi tidak valid.');
    if (!(isAuthorized && isAuthorized(session.role, 'stock_adjust_create'))) {
      throw new Error('Anda tidak memiliki izin untuk membuat penyesuaian stok.');
    }
    if (!adj) throw new Error('Data penyesuaian kosong');
    const jenis = (adj.jenisPasir || '').toString().trim();
    const arah = (adj.arah || '').toString().trim().toUpperCase();
    const volume = parseFloat(adj.volume) || 0;
    const tanggal = adj.tanggal ? new Date(adj.tanggal) : new Date();
    const keterangan = adj.keterangan || '';
    if (!jenis) throw new Error('Jenis pasir wajib');
    if (!['IN','OUT','+','-'].includes(arah)) throw new Error('Arah penyesuaian tidak valid');
    if (volume <= 0) throw new Error('Volume harus > 0');

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_STOCK_ADJUSTMENTS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_STOCK_ADJUSTMENTS);
      sheet.appendRow(['Tanggal','Jenis Pasir','Arah','Volume','Keterangan','User','Timestamp']);
      sheet.getRange('A1:G1').setFontWeight('bold');
    }
    let user = '';
    try { const s = getActiveUserSession && getActiveUserSession(); user = s && s.fullName ? s.fullName : ''; } catch (e) {}
    sheet.appendRow([tanggal, jenis, arah, volume, keterangan, user, new Date()]);
    try { CacheService.getScriptCache().put('dashboarddepo_cb', String(Date.now()), 600); } catch (e) {}
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Update penyesuaian stok berdasarkan Timestamp unik.
 */
function updateStockAdjustment(adj) {
  try {
    const session = getActiveUserSession && getActiveUserSession();
    if (!session || !session.isLoggedIn) throw new Error('Sesi tidak valid.');
    if (!(isAuthorized && isAuthorized(session.role, 'stock_adjust_edit'))) {
      throw new Error('Anda tidak memiliki izin untuk mengedit penyesuaian stok.');
    }
    const ts = adj && adj.ts ? new Date(adj.ts) : null;
    if (!ts || isNaN(ts)) throw new Error('Parameter ts tidak valid');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(SHEET_STOCK_ADJUSTMENTS);
    if (!sh) throw new Error('Sheet Stock_Adjustments tidak ditemukan');
    const lastRow = sh.getLastRow();
    if (lastRow < 2) throw new Error('Data penyesuaian kosong');
    const values = sh.getRange(2,1,lastRow-1,sh.getLastColumn()).getValues();
    let targetRow = -1;
    for (let i=0;i<values.length;i++){
      const rowTs = values[i][6];
      if (rowTs && rowTs instanceof Date && rowTs.getTime() === ts.getTime()) { targetRow = i+2; break; }
    }
    if (targetRow === -1) throw new Error('Penyesuaian tidak ditemukan');
    const tanggal = adj.tanggal ? new Date(adj.tanggal) : values[targetRow-2][0];
    const jenis = adj.jenisPasir || values[targetRow-2][1];
    const arah = (adj.arah || values[targetRow-2][2]).toString().toUpperCase();
    const volume = (adj.volume != null ? parseFloat(adj.volume) : values[targetRow-2][3]) || 0;
    const ket = adj.keterangan != null ? adj.keterangan : values[targetRow-2][4];
    if (!jenis) throw new Error('Jenis pasir wajib');
    if (!['IN','OUT','+','-'].includes(arah)) throw new Error('Arah tidak valid');
    if (volume <= 0) throw new Error('Volume harus > 0');
    sh.getRange(targetRow,1,1,5).setValues([[tanggal, jenis, arah, volume, ket]]);
    try { CacheService.getScriptCache().put('dashboarddepo_cb', String(Date.now()), 600); } catch (e) {}
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Hapus penyesuaian stok berdasarkan Timestamp unik.
 */
function deleteStockAdjustment(tsValue) {
  try {
    const session = getActiveUserSession && getActiveUserSession();
    if (!session || !session.isLoggedIn) throw new Error('Sesi tidak valid.');
    if (!(isAuthorized && isAuthorized(session.role, 'stock_adjust_delete'))) {
      throw new Error('Anda tidak memiliki izin untuk menghapus penyesuaian stok.');
    }
    const ts = tsValue ? new Date(tsValue) : null;
    if (!ts || isNaN(ts)) throw new Error('Parameter ts tidak valid');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(SHEET_STOCK_ADJUSTMENTS);
    if (!sh) throw new Error('Sheet Stock_Adjustments tidak ditemukan');
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { success: true };
    const values = sh.getRange(2,1,lastRow-1,sh.getLastColumn()).getValues();
    let targetRow = -1;
    for (let i=0;i<values.length;i++){
      const rowTs = values[i][6];
      if (rowTs && rowTs instanceof Date && rowTs.getTime() === ts.getTime()) { targetRow = i+2; break; }
    }
    if (targetRow === -1) return { success: true };
    sh.deleteRow(targetRow);
    try { CacheService.getScriptCache().put('dashboarddepo_cb', String(Date.now()), 600); } catch (e) {}
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Mengembalikan izin CRUD penyesuaian stok untuk user aktif.
 */
function getStockAdjustmentPermissions() {
  try {
    const session = getActiveUserSession && getActiveUserSession();
    if (!session || !session.isLoggedIn) {
      return { success: true, permissions: { canCreate: false, canEdit: false, canDelete: false } };
    }
    const role = session.role;
    const perms = {
      canCreate: isAuthorized && isAuthorized(role, 'stock_adjust_create'),
      canEdit: isAuthorized && isAuthorized(role, 'stock_adjust_edit'),
      canDelete: isAuthorized && isAuthorized(role, 'stock_adjust_delete'),
    };
    return { success: true, permissions: perms };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}
/**
 * Mengambil N penyesuaian stok terbaru untuk ditampilkan di dashboard.
 * @param {number} limit
 */
function getRecentStockAdjustments(limit) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(SHEET_STOCK_ADJUSTMENTS);
    if (!sh) return { success: true, items: [] };
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { success: true, items: [] };
    const data = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
    const items = data.map(r => ({
      tanggal: (r[0] instanceof Date) ? r[0].toISOString() : r[0],
      jenisPasir: r[1],
      arah: r[2],
      volume: r[3],
      keterangan: r[4],
      user: r[5],
      ts: (r[6] instanceof Date) ? r[6].toISOString() : r[6]
    }));
    items.sort((a,b) => {
      const ta = a.ts instanceof Date ? a.ts.getTime() : (a.tanggal instanceof Date ? a.tanggal.getTime() : 0);
      const tb = b.ts instanceof Date ? b.ts.getTime() : (b.tanggal instanceof Date ? b.tanggal.getTime() : 0);
      return tb - ta;
    });
    const n = Math.max(1, parseInt(limit || 5, 10));
    return { success: true, items: items.slice(0, n) };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}


/**
 * Menyiapkan data yang terstruktur untuk semua grafik.
 * @param {Array} filteredPenjualan - Data penjualan yang sudah difilter tanggal.
 * @param {Array} filteredPembelian - Data pembelian yang sudah difilter tanggal.
 * @returns {object} Objek berisi data untuk setiap grafik.
 */
function _prepareChartData(filteredPenjualan, filteredPembelian) {
    const colors = ['#0d6efd', '#198754', '#ffc107', '#dc3545', '#0dcaf0', '#6f42c1', '#fd7e14'];
    const saleColors = ['#0d6efd', '#0dcaf0', '#0b5ed7', '#4dabf7'];
    const purchaseColors = ['#20c997', '#157347', '#198754', '#69db7c'];
    const priceSaleColors = ['#ffc107', '#fd7e14', '#ff5733', '#f76707'];
    const pricePurchaseColors = ['#dc3545', '#9b2226', '#ae2012', '#c92a2a'];

    // Tren Volume
    const trenPenjualanVolPerJenis = _groupDataByDateAndCategory(filteredPenjualan, 2, 1, 7);
    const trenPembelianVolPerJenis = _groupDataByDateAndCategory(filteredPembelian, 2, 1, 7);
    const trenPenjualanVolTotal = _groupDataByDate(filteredPenjualan, 2, 7);
    const trenPembelianVolTotal = _groupDataByDate(filteredPembelian, 2, 7);
    
    const allDatesVol = [...new Set([
      ...Object.keys(trenPenjualanVolTotal), 
      ...Object.keys(trenPembelianVolTotal)
    ])].sort();
    
    const datasetsVolume = [];
    
    datasetsVolume.push({
        label: 'Total Penjualan',
        data: allDatesVol.map(date => trenPenjualanVolTotal[date] || 0),
        borderColor: '#0d6efd',
        backgroundColor: 'rgba(13, 110, 253, 0.1)',
        fill: true, tension: 0.3, borderWidth: 3,
    });
    datasetsVolume.push({
        label: 'Total Pembelian',
        data: allDatesVol.map(date => trenPembelianVolTotal[date] || 0),
        borderColor: '#198754',
        backgroundColor: 'rgba(25, 135, 84, 0.1)',
        fill: true, tension: 0.3, borderWidth: 3,
    });

    Object.keys(trenPenjualanVolPerJenis).forEach((jenis, index) => {
        datasetsVolume.push({
            label: `Jual - ${jenis}`,
            data: allDatesVol.map(date => (trenPenjualanVolPerJenis[jenis] || {})[date] || 0),
            borderColor: saleColors[index % saleColors.length],
            fill: false, tension: 0.3, borderDash: [5, 5],
        });
    });
    Object.keys(trenPembelianVolPerJenis).forEach((jenis, index) => {
        datasetsVolume.push({
            label: `Beli - ${jenis}`,
            data: allDatesVol.map(date => (trenPembelianVolPerJenis[jenis] || {})[date] || 0),
            borderColor: purchaseColors[index % purchaseColors.length],
            fill: false, tension: 0.3, borderDash: [5, 5],
        });
    });

    // Tren Harga
    const trenHargaJualPerJenis = _groupDataByDateAndCategoryWithLastValue(filteredPenjualan, 2, 1, 8);
    const trenHargaBeliPerJenis = _groupDataByDateAndCategoryWithLastValue(filteredPembelian, 2, 1, 8);
    
    const allDatesHarga = [...new Set([
      ...Object.keys(trenHargaJualPerJenis.allDates), 
      ...Object.keys(trenHargaBeliPerJenis.allDates)
    ])].sort();
    
    const datasetsHarga = [];
    Object.keys(trenHargaJualPerJenis.data).forEach((jenis, index) => {
        datasetsHarga.push({
            label: `Harga Jual - ${jenis}`,
            data: allDatesHarga.map(date => trenHargaJualPerJenis.data[jenis][date] || null),
            borderColor: priceSaleColors[index % priceSaleColors.length],
            fill: false, tension: 0.3, spanGaps: true,
        });
    });
    Object.keys(trenHargaBeliPerJenis.data).forEach((jenis, index) => {
        datasetsHarga.push({
            label: `Harga Beli - ${jenis}`,
            data: allDatesHarga.map(date => trenHargaBeliPerJenis.data[jenis][date] || null),
            borderColor: pricePurchaseColors[index % pricePurchaseColors.length],
            borderDash: [5, 5], fill: false, tension: 0.3, spanGaps: true,
        });
    });

    return { 
      trenVolume: { labels: allDatesVol, datasets: datasetsVolume },
      trenHarga: { labels: allDatesHarga, datasets: datasetsHarga },
      komposisiPenjualan: _createCompositionData(_groupDataByCategory(filteredPenjualan, 1, 7), colors),
      komposisiPembelian: _createCompositionData(_groupDataByCategory(filteredPembelian, 1, 7), colors),
      distribusiTujuan: _createBarData(_groupDataByCategory(filteredPenjualan, 6, 7), 'Volume per Tujuan', colors[0]),
      distribusiTruk: _createBarData(_groupDataByCategory(filteredPembelian, 3, 7), 'Volume per Jenis Truk', colors[1]),
    };
}


// --- HELPER FUNCTIONS ---

/**
 * Mengambil semua data dari sheet tertentu tanpa caching.
 * @param {string} sheetName - Nama sheet yang akan dibaca.
 * @returns {Array} Data dari sheet.
 */
function _getSheetData(sheetName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  // Konversi tanggal menjadi string ISO agar konsisten
  return data.map(row => {
    return row.map(cell => {
      if (cell instanceof Date) {
        return cell.toISOString();
      }
      return cell;
    });
  });
}

function _filterDataByDate(data, dateColumnIndex, startDate, endDate) {
  if (!data || data.length === 0) return [];
  // Set jam akhir menjadi 23:59:59 untuk memastikan data di hari terakhir ikut terfilter
  endDate.setHours(23, 59, 59, 999);
  return data.filter(row => {
    const rowDateValue = row[dateColumnIndex];
    if (!rowDateValue) return false;
    const rowDate = new Date(rowDateValue);
    return rowDate >= startDate && rowDate <= endDate;
  });
}

function _sumColumn(data, columnIndex) {
  return data.reduce((sum, row) => sum + (parseFloat(row[columnIndex]) || 0), 0);
}

function _groupDataByCategory(data, categoryIndex, valueIndex) {
  return data.reduce((acc, row) => {
    const category = (row[categoryIndex] || 'Tidak Diketahui').toString().trim();
    if (category === 'Tidak Diketahui' || category === '') return acc;
    const value = parseFloat(row[valueIndex]) || 0;
    acc[category] = (acc[category] || 0) + value;
    return acc;
  }, {});
}

function _groupDataByDate(data, dateIndex, valueIndex) {
    return data.reduce((acc, row) => {
        const dateValue = row[dateIndex];
        if (!dateValue) return acc;
        const date = new Date(dateValue);
        if (isNaN(date.getTime())) return acc;
        const dateString = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
        const value = parseFloat(row[valueIndex]) || 0;
        acc[dateString] = (acc[dateString] || 0) + value;
        return acc;
    }, {});
}

function _groupDataByDateAndCategory(data, dateIndex, categoryIndex, valueIndex) {
  return data.reduce((acc, row) => {
    const dateValue = row[dateIndex];
    if (!dateValue) return acc;
    const date = new Date(dateValue);
    if (isNaN(date.getTime())) return acc;
    const dateString = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
    const category = (row[categoryIndex] || 'Tidak Diketahui').toString().trim();
    if (category === 'Tidak Diketahui' || category === '') return acc;

    if (!acc[category]) {
      acc[category] = {};
    }
    const value = parseFloat(row[valueIndex]) || 0;
    acc[category][dateString] = (acc[category][dateString] || 0) + value;
    return acc;
  }, {});
}

function _groupDataByDateAndCategoryWithLastValue(data, dateIndex, categoryIndex, valueIndex) {
  const sortedData = data.sort((a, b) => new Date(a[dateIndex]) - new Date(b[dateIndex]));
  const result = {};
  const allDates = {};

  sortedData.forEach(row => {
    const dateValue = row[dateIndex];
    if (!dateValue) return;
    const date = new Date(dateValue);
    if (isNaN(date.getTime())) return;
    const dateString = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
    const category = (row[categoryIndex] || 'Tidak Diketahui').toString().trim();
    if (category === 'Tidak Diketahui' || category === '') return;

    allDates[dateString] = true;
    if (!result[category]) {
      result[category] = {};
    }
    result[category][dateString] = parseFloat(row[valueIndex]) || 0;
  });

  return { data: result, allDates: allDates };
}

function _createCompositionData(groupedData, colors) {
    const sortedEntries = Object.entries(groupedData).sort(([, a], [, b]) => b - a);
    const total = Object.values(groupedData).reduce((sum, val) => sum + val, 0);
    const rawValues = sortedEntries.map(entry => entry[1]);
    const percents = sortedEntries.map(entry => total > 0 ? (entry[1] / total) * 100 : 0);
    return {
        labels: sortedEntries.map(entry => entry[0]),
        datasets: [{
            data: percents,
            rawValues: rawValues,
            backgroundColor: colors,
        }]
    };
}

function _createBarData(groupedData, label, color) {
    const sortedEntries = Object.entries(groupedData).sort(([, a], [, b]) => b - a);
    return {
        labels: sortedEntries.map(entry => entry[0]),
        datasets: [{
            label: label,
            data: sortedEntries.map(entry => entry[1]),
            backgroundColor: color,
        }]
    };
}

