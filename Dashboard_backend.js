/**
 * =================================================================
 * Dashboard_backend.gs - Logika Backend untuk Halaman Dashboard
 * =================================================================
 * @version 3.0 - Memecah fungsi untuk mengatasi error "Argument too large"
 */

// --- Fungsi Helper (Tidak Berubah) ---

function dashboard_parseDate(dateValue) {
  if (!dateValue) return null;
  if (dateValue instanceof Date && !isNaN(dateValue)) return dateValue;

  let parsedDate = new Date(dateValue);
  if (!isNaN(parsedDate.getTime())) {
    const tzOffset = parsedDate.getTimezoneOffset();
    if (parsedDate.getUTCHours() === 0 && parsedDate.getUTCMinutes() === 0 && tzOffset !== 0) {
        // Abaikan hasil ini dan lanjutkan ke parsing manual
    } else {
        return parsedDate;
    }
  }

  const parts = String(dateValue).split(/[/|-]/);
  if (parts.length === 3) {
    const day = parseInt(parts[0], 10);
    const month = parseInt(parts[1], 10) - 1;
    let year = parseInt(parts[2], 10);
    if (year < 100) year += 2000;
    
    if (!isNaN(day) && !isNaN(month) && !isNaN(year)) {
      parsedDate = new Date(year, month, day); 
      if (!isNaN(parsedDate.getTime())) return parsedDate;
    }
  }
  return null;
}

function getLocalDateString(date) {
    if (!(date instanceof Date)) return null;
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
}

function getDateRange(filter) {
  if (filter && filter.startsWith('custom:')) {
    const parts = filter.replace('custom:', '').split('|');
    const startIso = parts[0];
    const endIso = parts[1] || parts[0];
    const start = new Date(startIso);
    const end = new Date(endIso);
    start.setHours(0, 0, 0, 0);
    end.setHours(23, 59, 59, 999);
    return { startDate: start, endDate: end, filterKey: filter };
  }

  const today = new Date();
  const startDate = new Date(today.getFullYear(), today.getMonth() - 1, 23);
  const endDate = new Date(today.getFullYear(), today.getMonth(), 22, 23, 59, 59, 999);
  const filterKey = `custom:${startDate.toISOString().slice(0,10)}|${endDate.toISOString().slice(0,10)}`;
  return { startDate, endDate, filterKey };
}

/**
 * Aggregator: gabungkan KPI, charts, dan (opsional) activities dalam satu panggilan.
 * Menggunakan ScriptCache TTL pendek untuk mengurangi latensi awal.
 */
function getDashboardData(filter) {
  try {
    const cache = { get: () => null, put: () => {} };
    
    const key = 'dashboard_' + String(filter || 'thisMonth');
    const cached = cache.get(key);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }

    // Hitung data sekali (menghindari multiple read)
    const { filteredPenjualan, filteredPembelian, pMap, bMap, startDate, endDate, penjualanData, pembelianData } = getFilteredData(filter || 'thisMonth');

    // KPI
    const totalVolumeTerjual = filteredPenjualan.reduce((sum, row) => sum + (parseFloat(row[pMap['VOLUME']]) || 0), 0);
    const totalVolumeDibeli = filteredPembelian.reduce((sum, row) => sum + (parseFloat(row[bMap['VOL.A']]) || 0), 0);
    const totalMuatan = filteredPenjualan.length;
    const totalBongkaran = filteredPembelian.length;
    const kpi = { totalVolumeTerjual, totalVolumeDibeli, totalMuatan, totalBongkaran };

    // Charts
    const volumeByDate = {};
    const timeDiff = endDate.getTime() - startDate.getTime();
    const days = timeDiff / (1000*3600*24);
    const agg = days <= 35 ? 'day' : (days <= 180 ? 'week' : 'month');
    const groupKey = (d) => {
      if (agg === 'day') return getLocalDateString(d);
      if (agg === 'week') { const s = new Date(d); s.setDate(d.getDate() - d.getDay()); return getLocalDateString(s); }
      return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
    };
    const labelFromKey = (k) => {
      if (agg === 'day') return new Date(k+'T00:00:00').toLocaleDateString('id-ID',{day:'2-digit',month:'short'});
      if (agg === 'week') return `W ${new Date(k+'T00:00:00').toLocaleDateString('id-ID',{day:'2-digit',month:'short'})}`;
      const parts = k.split('-');
      const y = parts[0];
      const m = parts[1];
      return new Date(y,parseInt(m)-1,1).toLocaleDateString('id-ID',{month:'short',year:'2-digit'});
    };
    filteredPenjualan.forEach(r=>{ const d=dashboard_parseDate(r[pMap['Tanggal']]); if(d){ const k=groupKey(d); (volumeByDate[k]||(volumeByDate[k]={sales:0,purchases:0})).sales += parseFloat(r[pMap['VOLUME']])||0; }});
    filteredPembelian.forEach(r=>{ const d=dashboard_parseDate(r[bMap['TANGGAL']]); if(d){ const k=groupKey(d); (volumeByDate[k]||(volumeByDate[k]={sales:0,purchases:0})).purchases += parseFloat(r[bMap['VOL.A']])||0; }});
    const keys = Object.keys(volumeByDate).sort();
    const volumeTrend = { labels: keys.map(labelFromKey), salesData: keys.map(k=>(volumeByDate[k].sales||0).toFixed(1)), purchasesData: keys.map(k=>(volumeByDate[k].purchases||0).toFixed(1)) };

    const salesBySand = filteredPenjualan.reduce((a,r)=>{ const t=r[pMap['JENIS PASIR']]||'Tidak Diketahui'; a[t]=(a[t]||0)+(parseFloat(r[pMap['VOLUME']])||0); return a; },{});
    const purchasesBySand = filteredPembelian.reduce((a,r)=>{ const t=r[bMap['JENIS PASIR']]||'Tidak Diketahui'; a[t]=(a[t]||0)+(parseFloat(r[bMap['VOL.A']])||0); return a; },{});
    const driverSales = filteredPenjualan.reduce((a,r)=>{ const d=r[pMap['NAMA DRIVER']]||'Tidak Diketahui'; a[d]=(a[d]||0)+(parseFloat(r[pMap['VOLUME']])||0); return a; },{});
    const driverPurch = filteredPembelian.reduce((a,r)=>{ const d=r[bMap['NAMA DRIVER']]||'Tidak Diketahui'; a[d]=(a[d]||0)+(parseFloat(r[bMap['VOL.A']])||0); return a; },{});
    const topSales = Object.entries(driverSales).sort(([,A],[,B])=>B-A).slice(0,10);
    const topPurch = Object.entries(driverPurch).sort(([,A],[,B])=>B-A).slice(0,10);
    const charts = {
      volumeTrend,
      sandComposition: { sales: { labels:Object.keys(salesBySand), data:Object.values(salesBySand).map(v=>v.toFixed(1)) }, purchases: { labels:Object.keys(purchasesBySand), data:Object.values(purchasesBySand).map(v=>v.toFixed(1)) } },
      driverLeaderboard: { sales: { labels: topSales.map(e=>e[0]), data: topSales.map(e=>e[1].toFixed(1)) }, purchases: { labels: topPurch.map(e=>e[0]), data: topPurch.map(e=>e[1].toFixed(1)) } }
    };

    // Activities (terbaru 5)
    const recentSales = penjualanData.slice(-5).reverse().map(row => ({
      nota: row[pMap['NO.NOTA']], driver: row[pMap['NAMA DRIVER']], tujuan: row[pMap['TUJUAN']], volume: (parseFloat(row[pMap['VOLUME']])||0).toFixed(1)
    }));
    const recentPurchases = pembelianData.slice(-5).reverse().map(row => ({
      nota: row[bMap['NO.NOTA']], jenisPasir: row[bMap['JENIS PASIR']], driver: row[bMap['NAMA DRIVER']], jumlah: (parseFloat(row[bMap['JUMLAH KOTOR']])||0).toLocaleString('id-ID',{style:'currency',currency:'IDR',minimumFractionDigits:0,maximumFractionDigits:0})
    }));
    const activities = { recentSales, recentPurchases };

    const payload = { success: true, kpi, charts, activities };
    
    return payload;
  } catch (e) {
    Logger.log('Error in getDashboardData: ' + e.toString());
    return { success: false, error: e.message };
  }
}

function filterDataByDate(data, dateIndex, startDate, endDate) {
  if (typeof dateIndex === 'undefined') return data;
  return data.filter(row => {
    const dateValue = row[dateIndex];
    const parsedDate = dashboard_parseDate(dateValue);
    if (parsedDate) {
      const time = parsedDate.getTime();
      return time >= startDate.getTime() && time <= endDate.getTime();
    }
    return false;
  });
}

// --- FUNGSI PENGAMBILAN DATA YANG DIPERBARUI ---

/**
 * Mendapatkan data yang sudah difilter dari kedua sheet.
 * Fungsi ini menjadi dasar untuk fungsi-fungsi lainnya.
 */
function getFilteredData(timeFilter) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const penjualanSheet = ss.getSheetByName(SHEET_PENJUALAN);
  const pembelianSheet = ss.getSheetByName(SHEET_PEMBELIAN);

  if (!penjualanSheet || !pembelianSheet) {
    throw new Error('Sheet Penjualan atau Pembelian tidak ditemukan.');
  }

  const penjualanDataWithHeader = penjualanSheet.getDataRange().getValues();
  const pembelianDataWithHeader = pembelianSheet.getDataRange().getValues();
  
  const penjualanHeader = penjualanDataWithHeader[0];
  const penjualanData = penjualanDataWithHeader.slice(1);
  const pembelianHeader = pembelianDataWithHeader[0];
  const pembelianData = pembelianDataWithHeader.slice(1);

  const pMap = penjualanHeader.reduce((map, header, i) => (map[header] = i, map), {});
  const bMap = pembelianHeader.reduce((map, header, i) => (map[header] = i, map), {});

  const { startDate, endDate } = getDateRange(timeFilter);
  const filteredPenjualan = filterDataByDate(penjualanData, pMap['Tanggal'], startDate, endDate);
  const filteredPembelian = filterDataByDate(pembelianData, bMap['TANGGAL'], startDate, endDate);

  return { filteredPenjualan, filteredPembelian, pMap, bMap, startDate, endDate, penjualanData, pembelianData };
}

/**
 * [BARU] Fungsi khusus untuk menghitung dan mengembalikan data KPI.
 */
function getDashboardKpiData(timeFilter = 'thisMonth') {
  try {
    const { filteredPenjualan, filteredPembelian, pMap, bMap } = getFilteredData(timeFilter);
    
    const totalVolumeTerjual = filteredPenjualan.reduce((sum, row) => sum + (parseFloat(row[pMap['VOLUME']]) || 0), 0);
    const totalVolumeDibeli = filteredPembelian.reduce((sum, row) => sum + (parseFloat(row[bMap['VOL.A']]) || 0), 0);
    const totalMuatan = filteredPenjualan.length;
    const totalBongkaran = filteredPembelian.length;

    return {
      success: true,
      kpi: {
        totalVolumeTerjual: totalVolumeTerjual.toFixed(1),
        totalVolumeDibeli: totalVolumeDibeli.toFixed(1),
        totalMuatan: totalMuatan,
        totalBongkaran: totalBongkaran
      }
    };
  } catch (e) {
    Logger.log('Error in getDashboardKpiData: ' + e.toString());
    return { success: false, error: e.message };
  }
}

/**
 * [BARU] Fungsi khusus untuk menghasilkan dan mengembalikan data untuk semua grafik.
 */
function getDashboardChartData(timeFilter = 'thisMonth') {
  try {
    const { filteredPenjualan, filteredPembelian, pMap, bMap, startDate, endDate } = getFilteredData(timeFilter);
    
    // 1. Data untuk Tren Volume (Line Chart)
    const volumeByDate = {};
    const timeDifference = endDate.getTime() - startDate.getTime();
    const daysDifference = timeDifference / (1000 * 3600 * 24);
    let aggregationFormat = daysDifference <= 35 ? 'day' : (daysDifference <= 180 ? 'week' : 'month');

    const getGroupKey = (date) => {
      if (aggregationFormat === 'day') return getLocalDateString(date);
      if (aggregationFormat === 'week') {
        const startOfWeek = new Date(date);
        startOfWeek.setDate(date.getDate() - date.getDay());
        return getLocalDateString(startOfWeek);
      }
      return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
    };
    
    const getLabel = (key) => {
        if (aggregationFormat === 'day') return new Date(key + 'T00:00:00').toLocaleDateString('id-ID', { day: '2-digit', month: 'short' });
        if (aggregationFormat === 'week') return `W ${new Date(key + 'T00:00:00').toLocaleDateString('id-ID', { day: '2-digit', month: 'short' })}`;
        const [year, month] = key.split('-');
        return new Date(year, parseInt(month) - 1, 1).toLocaleDateString('id-ID', { month: 'short', year: '2-digit' });
    };

    filteredPenjualan.forEach(row => {
      const date = dashboard_parseDate(row[pMap['Tanggal']]);
      if (date) {
        const key = getGroupKey(date);
        if (!volumeByDate[key]) volumeByDate[key] = { sales: 0, purchases: 0 };
        volumeByDate[key].sales += parseFloat(row[pMap['VOLUME']]) || 0;
      }
    });

    filteredPembelian.forEach(row => {
      const date = dashboard_parseDate(row[bMap['TANGGAL']]);
      if (date) {
        const key = getGroupKey(date);
        if (!volumeByDate[key]) volumeByDate[key] = { sales: 0, purchases: 0 };
        volumeByDate[key].purchases += parseFloat(row[bMap['VOL.A']]) || 0;
      }
    });

    const sortedKeys = Object.keys(volumeByDate).sort();
    const trendLabels = sortedKeys.map(getLabel);
    const salesTrendData = sortedKeys.map(key => (volumeByDate[key].sales || 0).toFixed(1));
    const purchasesTrendData = sortedKeys.map(key => (volumeByDate[key].purchases || 0).toFixed(1));

    // 2. Data untuk Komposisi Jenis Pasir (Donut Chart)
    const salesBySandType = filteredPenjualan.reduce((acc, row) => {
      const type = row[pMap['JENIS PASIR']] || 'Tidak Diketahui';
      acc[type] = (acc[type] || 0) + (parseFloat(row[pMap['VOLUME']]) || 0);
      return acc;
    }, {});
    const purchasesBySandType = filteredPembelian.reduce((acc, row) => {
      const type = row[bMap['JENIS PASIR']] || 'Tidak Diketahui';
      acc[type] = (acc[type] || 0) + (parseFloat(row[bMap['VOL.A']]) || 0);
      return acc;
    }, {});

    // 3. Data untuk Papan Peringkat Driver (Bar Chart)
    const salesByDriver = filteredPenjualan.reduce((acc, row) => {
      const driver = row[pMap['NAMA DRIVER']] || 'Tidak Diketahui';
      acc[driver] = (acc[driver] || 0) + (parseFloat(row[pMap['VOLUME']]) || 0);
      return acc;
    }, {});
    const purchasesByDriver = filteredPembelian.reduce((acc, row) => {
      const driver = row[bMap['NAMA DRIVER']] || 'Tidak Diketahui';
      acc[driver] = (acc[driver] || 0) + (parseFloat(row[bMap['VOL.A']]) || 0);
      return acc;
    }, {});
    
    const sortedSalesDrivers = Object.entries(salesByDriver).sort(([, a], [, b]) => b - a).slice(0, 10);
    const sortedPurchasesDrivers = Object.entries(purchasesByDriver).sort(([, a], [, b]) => b - a).slice(0, 10);

    return {
      success: true,
      charts: {
        volumeTrend: { labels: trendLabels, salesData: salesTrendData, purchasesData: purchasesTrendData },
        sandComposition: {
          sales: { labels: Object.keys(salesBySandType), data: Object.values(salesBySandType).map(v => v.toFixed(1)) },
          purchases: { labels: Object.keys(purchasesBySandType), data: Object.values(purchasesBySandType).map(v => v.toFixed(1)) }
        },
        driverLeaderboard: {
          sales: { labels: sortedSalesDrivers.map(e => e[0]), data: sortedSalesDrivers.map(e => e[1].toFixed(1)) },
          purchases: { labels: sortedPurchasesDrivers.map(e => e[0]), data: sortedPurchasesDrivers.map(e => e[1].toFixed(1)) }
        }
      }
    };
  } catch (e) {
    Logger.log('Error in getDashboardChartData: ' + e.toString());
    return { success: false, error: e.message };
  }
}

/**
 * [BARU] Fungsi khusus untuk mengambil aktivitas terakhir.
 * Tidak memerlukan filter waktu karena selalu mengambil 5 data terakhir dari keseluruhan data.
 */
function getDashboardRecentActivities() {
  try {
    // Untuk aktivitas terakhir, kita tidak perlu filter tanggal, jadi kita ambil data mentah.
    const { penjualanData, pembelianData, pMap, bMap } = getFilteredData('allTime'); // Cukup untuk mendapatkan map header

    const recentSales = penjualanData.slice(-5).reverse().map(row => ({
      nota: row[pMap['NO.NOTA']],
      driver: row[pMap['NAMA DRIVER']],
      tujuan: row[pMap['TUJUAN']],
      volume: (parseFloat(row[pMap['VOLUME']]) || 0).toFixed(1)
    }));

    const recentPurchases = pembelianData.slice(-5).reverse().map(row => ({
      nota: row[bMap['NO.NOTA']],
      jenisPasir: row[bMap['JENIS PASIR']],
      driver: row[bMap['NAMA DRIVER']],
      jumlah: (parseFloat(row[bMap['JUMLAH KOTOR']]) || 0).toLocaleString('id-ID', { style: 'currency', currency: 'IDR', minimumFractionDigits: 0, maximumFractionDigits: 0 })
    }));

    return { success: true, activities: { recentSales, recentPurchases } };
  } catch (e) {
    Logger.log('Error in getDashboardRecentActivities: ' + e.toString());
    return { success: false, error: e.message };
  }
}

