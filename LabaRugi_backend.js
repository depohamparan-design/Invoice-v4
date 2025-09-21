/**
 * Backend Laporan Laba Rugi Depo Hamparan
 *
 * Catatan:
 * - Revenue diambil dari total penjualan (kolom total Rp = index 9) dalam periode.
 * - Margin keuntungan diambil dari sheet Margin_Proyek (kolom Project, Jenis, Margin Rp).
 *   Laba kotor = volume penjualan * margin nominal per jenis. Jika mapping tidak ditemukan nilainya 0.
 * - Beban operasional diambil dari Jurnal Depo (kredit) dan dikelompokkan per kategori.
 * - Per proyek: pendapatan, laba kotor, dan beban dialokasikan proporsional kontribusi revenue.
 */

const LR_EXPORT_FOLDER_ID = '1kLBFShaL5l_8Z29p5RErXG1nqdiBd74K';
/**
 * Ringkasan harian: total penjualan, pembelian, beban operasional, pengeluaran, saldo per tanggal.
 * @param {Array<string>} dateRangeISO [startISO, endISO]
 */
function labaRugi_getDailySummary(dateRangeISO) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, error: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    if (!dateRangeISO || dateRangeISO.length < 2) throw new Error('Rentang tanggal tidak valid');
    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);
    endDate.setHours(23,59,59,999);

    // Cache ringkas harian per periode + change-buster
    const cache = CacheService.getScriptCache();
    const cb = cache.get('dashboarddepo_cb') || 'cb0';
    const key = ['lr_daily', String(dateRangeISO[0]).slice(0,10), String(dateRangeISO[1]).slice(0,10), cb].join('_');
    const cached = cache.get(key);
    if (cached) { try { return JSON.parse(cached); } catch(e) {} }

    const penjualanData = _getSheetData(SHEET_PENJUALAN);
    const pembelianData = _getSheetData(SHEET_PEMBELIAN);
    const filteredPenjualan = _filterDataByDate(penjualanData, 2, startDate, endDate);
    const filteredPembelian = _filterDataByDate(pembelianData, 2, startDate, endDate);

    // Group totals by date
    const jualByDate = _groupDataByDate(filteredPenjualan, 2, 9);
    const beliByDate = _groupDataByDate(filteredPembelian, 2, 9);
    const jualVolByDate = _groupDataByDate(filteredPenjualan, 2, 7);
    const beliVolByDate = _groupDataByDate(filteredPembelian, 2, 7);

    // Operasional (Jurnal Depo): pengeluaran (kredit) by date
    const opr = _getOperasionalSummaryByDate(startDate, endDate);
    const bebanByDate = opr.kreditByDate || {};

    const allDates = Array.from(new Set([ ...Object.keys(jualByDate), ...Object.keys(beliByDate), ...Object.keys(bebanByDate) ])).sort();
    const rows = [];
    let sumJual = 0, sumBeli = 0, sumBeban = 0, sumOut = 0, sumSaldo = 0, sumVolJual = 0, sumVolBeli = 0;
    allDates.forEach(d => {
      const penjualan = parseFloat(jualByDate[d] || 0);
      const pembelian = parseFloat(beliByDate[d] || 0);
      const volJual = parseFloat(jualVolByDate[d] || 0);
      const volBeli = parseFloat(beliVolByDate[d] || 0);
      const beban = parseFloat(bebanByDate[d] || 0);
      const totalOut = pembelian + beban;
      const saldo = penjualan - totalOut;
      rows.push({ tanggal: d, penjualan, penjualanVolume: volJual, pembelian, pembelianVolume: volBeli, bebanOperasional: beban, totalPengeluaran: totalOut, saldoHarian: saldo });
      sumJual += penjualan; sumBeli += pembelian; sumBeban += beban; sumOut += totalOut; sumSaldo += saldo; sumVolJual += volJual; sumVolBeli += volBeli;
    });

    const payload = { success: true, rows, summary: { totalPenjualan: sumJual, totalPembelian: sumBeli, totalBeban: sumBeban, totalPengeluaran: sumOut, totalSaldo: sumSaldo, totalVolumePenjualan: sumVolJual, totalVolumePembelian: sumVolBeli } };
    try {
      try {
      try {
      try {
      cache.put(key, JSON.stringify(payload), 180);
    } catch (err) {}
    } catch (err) {}
    } catch (err) {}
    } catch (err) {}
    return payload;
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Detail harian: per tanggal + proyek, breakdown penjualan per jenis pasir dan beban operasional per kategori.
 * Pembelian dialokasikan proporsional terhadap revenue proyek pada tanggal tsb.
 * @param {Array<string>} dateRangeISO
 * @param {{project?: string, jenisPasir?: string}} filter
 */
function labaRugi_getDailyDetail(dateRangeISO, filter) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, error: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    if (!dateRangeISO || dateRangeISO.length < 2) throw new Error('Rentang tanggal tidak valid');
    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);
    endDate.setHours(23,59,59,999);
    const projectFilter = (filter && filter.project) ? String(filter.project).trim().toLowerCase() : '';
    const jenisFilter = (filter && filter.jenisPasir) ? String(filter.jenisPasir).trim().toLowerCase() : '';

    // Cache detail per periode + filter + change-buster
    const cache = CacheService.getScriptCache();
    const cb = cache.get('dashboarddepo_cb') || 'cb0';
    const safe = (s) => (s || '').replace(/[^a-z0-9]+/ig,'-');
    const key = ['lr_detail', String(dateRangeISO[0]).slice(0,10), String(dateRangeISO[1]).slice(0,10), safe(projectFilter), safe(jenisFilter), cb].join('_');
    const cached = cache.get(key);
    if (cached) { try { return JSON.parse(cached); } catch(e) {} }

    const penjualan = _getSheetData(SHEET_PENJUALAN);
    const pembelian = _getSheetData(SHEET_PEMBELIAN);
    const jual = _filterDataByDate(penjualan, 2, startDate, endDate);
    const beli = _filterDataByDate(pembelian, 2, startDate, endDate);

    // Revenue per tanggal+project dan per jenis pasir (dinamis)
    const map = {}; // key: date|project -> data row
    const totalJualByDate = {}; // date -> total revenue
    const totalJualByDateJenis = {}; // date -> { jenis -> total revenue }
    const sandTypesSetAll = new Set();
    jual.forEach(r => {
      const d = _fmtDate(r[2]);
      const jenisRaw = _lrNormalizeSandType(r[1]);
      const jenisLower = jenisRaw.toLowerCase();
      const proyek = String(r[17] || 'Umum');
      const proyekNorm = proyek.trim();
      if (jenisRaw) sandTypesSetAll.add(jenisRaw);
      if (projectFilter && proyekNorm.toLowerCase() !== projectFilter) return;
      if (jenisFilter && jenisLower !== jenisFilter) return;
      const revenue = parseFloat(r[9]) || 0;
      const volume = parseFloat(r[7]) || 0;
      const key = d + '|' + proyekNorm;
      if (!map[key]) map[key] = { tanggal: d, project: proyekNorm, projectDisplay: _lrPrettifyProjectName(proyekNorm), revenueByJenis: {}, purchaseByJenis: {}, volumeByJenis: {}, purchaseVolumeByJenis: {}, totalPenjualan: 0, totalVolumePenjualan: 0, pembelianTotal: 0, pembelianVolumeTotal: 0, expenseByCategory: {}, totalPengeluaran: 0 };
      map[key].revenueByJenis[jenisRaw] = (map[key].revenueByJenis[jenisRaw] || 0) + revenue;
      map[key].totalPenjualan += revenue;
      map[key].volumeByJenis[jenisRaw] = (map[key].volumeByJenis[jenisRaw] || 0) + volume;
      map[key].totalVolumePenjualan += volume;
      totalJualByDate[d] = (totalJualByDate[d] || 0) + revenue;
      if (!totalJualByDateJenis[d]) totalJualByDateJenis[d] = {};
      totalJualByDateJenis[d][jenisRaw] = (totalJualByDateJenis[d][jenisRaw] || 0) + revenue;
    });

    // Pembelian per tanggal (total) dan per tanggal+jenis
    const pembByDate = _groupDataByDate(beli, 2, 9);
    const pembByDateJenis = {};
    const pembVolByDateJenis = {};
    beli.forEach(r => {
      const d = _fmtDate(r[2]);
      const jenisBeli = _lrNormalizeSandType(r[1]);
      if (jenisBeli) sandTypesSetAll.add(jenisBeli);
      const total = parseFloat(r[9]) || 0;
      const volPemb = parseFloat(r[7]) || 0;
      if (!pembByDateJenis[d]) pembByDateJenis[d] = {};
      if (!pembVolByDateJenis[d]) pembVolByDateJenis[d] = {};
      pembByDateJenis[d][jenisBeli] = (pembByDateJenis[d][jenisBeli] || 0) + total;
      pembVolByDateJenis[d][jenisBeli] = (pembVolByDateJenis[d][jenisBeli] || 0) + volPemb;
    });

    // Operasional per tanggal per kategori
    const opr = _getOperasionalSummaryByDate(startDate, endDate, true);
    const bebanDetail = opr.kreditByDateAndKategori || {};
    const expenseCategoriesSet = new Set();
    Object.keys(bebanDetail).forEach(ds => { const m = bebanDetail[ds] || {}; Object.keys(m).forEach(k => { if (k) expenseCategoriesSet.add(k); }); });
    let expenseCategories = Array.from(expenseCategoriesSet).sort();

    const expenseTotalsByDate = {};
    const expenseTotalsByDateCat = {};
    Object.keys(bebanDetail).forEach(dateKey => {
      const catMap = bebanDetail[dateKey] || {};
      let totalVal = 0;
      const normalizedCatMap = {};
      Object.keys(catMap).forEach(cat => {
        const val = parseFloat(catMap[cat] || 0);
        if (!isFinite(val)) return;
        normalizedCatMap[cat] = val;
        totalVal += val;
      });
      expenseTotalsByDate[dateKey] = totalVal;
      expenseTotalsByDateCat[dateKey] = normalizedCatMap;
    });
    const allocatedExpenseByDate = {};
    const allocatedExpenseByDateCat = {};


    // Alokasikan pembelian per jenis (berdasar porsi revenueByJenis) & beban proporsional revenue total per tanggal
    Object.keys(map).forEach(key => {
      const row = map[key];
      const date = row.tanggal;
      const totalRevDate = parseFloat(totalJualByDate[date] || 0);
      const p = totalRevDate > 0 ? (row.totalPenjualan / totalRevDate) : 0;
      // Pembelian per jenis: alokasi per porsi revenueByJenis pada tanggal tersebut
      const pdj = pembByDateJenis[date] || {};
      const pvj = pembVolByDateJenis[date] || {};
      let pembTot = 0;
      let pembVolTot = 0;
      Object.keys(pdj).forEach(jenis => {
        const totalJenis = parseFloat(pdj[jenis] || 0);
        const totalRevJenis = (totalJualByDateJenis[date] && totalJualByDateJenis[date][jenis]) || 0;
        const rowRevJenis = row.revenueByJenis[jenis] || 0;
        const propJenis = totalRevJenis > 0 ? (rowRevJenis / totalRevJenis) : 0;
        const alloc = Math.round(totalJenis * propJenis);
        if (alloc) row.purchaseByJenis[jenis] = alloc;
        pembTot += alloc;
        const totalVolJenis = parseFloat(pvj[jenis] || 0);
        const allocVol = totalVolJenis * propJenis;
        if (allocVol) row.purchaseVolumeByJenis[jenis] = (row.purchaseVolumeByJenis[jenis] || 0) + allocVol;
        pembVolTot += allocVol;
      });
      row.pembelianTotal = pembTot;
      row.pembelianVolumeTotal = pembVolTot;

      // Beban operasional: alokasi proporsional per kategori
      const bd = bebanDetail[date] || {};
      row.expenseByCategory = {};
      let sumExp = 0;
      expenseCategories.forEach(cat => {
        const v = parseFloat(bd[cat] || 0);
        const alloc = Math.round(v * p);
        if (alloc) row.expenseByCategory[cat] = alloc;
        if (alloc) {
          if (!allocatedExpenseByDateCat[date]) allocatedExpenseByDateCat[date] = {};
          allocatedExpenseByDateCat[date][cat] = (allocatedExpenseByDateCat[date][cat] || 0) + alloc;
        }
        sumExp += alloc;
      });
      allocatedExpenseByDate[date] = (allocatedExpenseByDate[date] || 0) + sumExp;
      row.totalPengeluaran = row.pembelianTotal + sumExp;
    });

    Object.keys(expenseTotalsByDate).forEach(date => {
      const remainingTotalRaw = (expenseTotalsByDate[date] || 0) - (allocatedExpenseByDate[date] || 0);
      const remainingTotal = Math.round(remainingTotalRaw);
      if (!remainingTotal) return;
      const catTotals = expenseTotalsByDateCat[date] || {};
      const allocCats = allocatedExpenseByDateCat[date] || {};
      const remainingCats = {};
      let sumRemaining = 0;
      Object.keys(catTotals).forEach(cat => {
        const diff = parseFloat(catTotals[cat] || 0) - parseFloat(allocCats[cat] || 0);
        const rounded = Math.round(diff);
        if (rounded) {
          remainingCats[cat] = rounded;
          sumRemaining += rounded;
        }
      });
      if (sumRemaining !== remainingTotal) {
        const adjustment = remainingTotal - sumRemaining;
        if (adjustment) {
          remainingCats['Penyesuaian'] = (remainingCats['Penyesuaian'] || 0) + adjustment;
          sumRemaining += adjustment;
        }
      }
      if (!sumRemaining) return;
      const syntheticKey = date + '|Tanpa Penjualan';
      if (!map[syntheticKey]) {
        map[syntheticKey] = {
          tanggal: date,
          project: 'Tanpa Penjualan',
          projectDisplay: 'Tanpa Penjualan',
          revenueByJenis: {},
          purchaseByJenis: {},
          volumeByJenis: {},
          purchaseVolumeByJenis: {},
          totalPenjualan: 0,
          totalVolumePenjualan: 0,
          pembelianTotal: 0,
          pembelianVolumeTotal: 0,
          expenseByCategory: {},
          totalPengeluaran: 0
        };
      }
      map[syntheticKey].expenseByCategory = remainingCats;
      map[syntheticKey].totalPengeluaran = map[syntheticKey].pembelianTotal + sumRemaining;
      expenseCategories = Array.from(new Set(expenseCategories.concat(Object.keys(remainingCats)))).sort();
    });

    const rows = Object.values(map).sort((a,b) => a.tanggal.localeCompare(b.tanggal) || String(a.project).localeCompare(String(b.project)) );
    rows.forEach(row => {
      row.projectDisplay = row.projectDisplay || _lrPrettifyProjectName(row.project);
    });
    const sandTypes = Array.from(sandTypesSetAll).sort();
    const payload = { success: true, rows, meta: { sandTypes: sandTypes, expenseCategories: expenseCategories } };
    cache.put(key, JSON.stringify(payload), 180);
    return payload;
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Ringkasan periode (bulan/periode): Pendapatan, HPP, Laba Kotor, Beban, Laba Bersih + per proyek.
 * @param {Array<string>} dateRangeISO
 */

function labaRugi_getPeriodSummary(dateRangeISO) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, error: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    if (!dateRangeISO || dateRangeISO.length < 2) throw new Error('Rentang tanggal tidak valid');
    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);
    endDate.setHours(23,59,59,999);

    const cache = CacheService.getScriptCache();
    const cb = cache.get('dashboarddepo_cb') || 'cb0';
    const key = ['lr_period', String(dateRangeISO[0]).slice(0,10), String(dateRangeISO[1]).slice(0,10), cb].join('_');
    const cached = cache.get(key);
    if (cached) { try { return JSON.parse(cached); } catch(e) {} }

    const penjualan = _getSheetData(SHEET_PENJUALAN);
    const pembelian = _getSheetData(SHEET_PEMBELIAN);
    const jual = _filterDataByDate(penjualan, 2, startDate, endDate);
    const beli = _filterDataByDate(pembelian, 2, startDate, endDate);
    const opr = _getOperasionalSummaryByDate(startDate, endDate);

    const periodData = _lrComputePeriodData(jual, beli, opr);
    const payload = { success: true, summary: periodData.summary, perProject: periodData.perProject, sandTypes: periodData.sandTypes };
    cache.put(key, JSON.stringify(payload), 180);
    return payload;
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}


/**
 * Bagi laba bersih ke beberapa pihak sesuai porsi persen.
 * @param {Array<string>} dateRangeISO
 * @param {{shares: Array<{name:string, percent:number}>}} cfg
 */
function labaRugi_getShareProfit(dateRangeISO, cfg) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, error: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    const p = labaRugi_getPeriodSummary(dateRangeISO); // sudah cache
    if (!p || !p.success) return p;
    const net = (p.summary && p.summary.netProfit) || 0;
    const shares = (cfg && cfg.shares) || [];
    const rows = shares.map(s => ({ name: s.name, percent: s.percent, nominal: Math.round(net * (parseFloat(s.percent||0)/100)) }));
    return { success: true, netProfit: net, shares: rows };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}


function labaRugi_exportToSpreadsheet(dateRangeISO, filter) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, message: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    if (!dateRangeISO || !dateRangeISO.length || dateRangeISO.length < 2) throw new Error('Rentang tanggal tidak valid');
    const summaryResp = labaRugi_getDailySummary(dateRangeISO);
    if (!summaryResp || !summaryResp.success) {
      throw new Error(summaryResp && summaryResp.error ? summaryResp.error : 'Gagal mengambil ringkasan harian.');
    }
    const detailResp = labaRugi_getDailyDetail(dateRangeISO, filter || {});
    if (!detailResp || !detailResp.success) {
      throw new Error(detailResp && detailResp.error ? detailResp.error : 'Gagal mengambil detail harian.');
    }
    const periodResp = labaRugi_getPeriodSummary(dateRangeISO);
    if (!periodResp || !periodResp.success) {
      throw new Error(periodResp && periodResp.error ? periodResp.error : 'Gagal mengambil ringkasan periode.');
    }
    return _lrCreateSpreadsheetExport(dateRangeISO, summaryResp, detailResp, periodResp);
  } catch (e) {
    return { success: false, message: e && e.message ? e.message : String(e) };
  }
}

function _lrCreateSpreadsheetExport(dateRangeISO, summaryResp, detailResp, periodResp) {
  const startLabel = String(dateRangeISO[0] || '').slice(0, 10);
  const endLabel = String(dateRangeISO[1] || '').slice(0, 10);
  let ssName = ('Laba Rugi ' + startLabel + ' s.d ' + endLabel).replace(/[\/:*?"<>|]+/g, ' ').trim();
  if (!ssName) ssName = 'Laba Rugi Export';

  const ss = SpreadsheetApp.create(ssName);
  const summarySheet = ss.getSheets()[0];
  _lrWriteDailySummarySheet(summarySheet, summaryResp.rows || [], summaryResp.summary || {});

  const detailSheet = ss.insertSheet('Detail Harian');
  _lrWriteDetailSheet(detailSheet, detailResp.rows || [], detailResp.meta || {});

  const periodSheet = ss.insertSheet('Laba Rugi Per Proyek');
  _lrWritePeriodSheet(periodSheet, periodResp.perProject || [], periodResp.sandTypes || []);

  summarySheet.setFrozenRows(1);
  detailSheet.setFrozenRows(1);
  periodSheet.setFrozenRows(1);

  summarySheet.autoResizeColumns(1, Math.max(1, summarySheet.getLastColumn()));
  detailSheet.autoResizeColumns(1, Math.max(1, detailSheet.getLastColumn()));
  periodSheet.autoResizeColumns(1, Math.max(1, periodSheet.getLastColumn()));

  const file = DriveApp.getFileById(ss.getId());
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const exportName = (ssName + ' ' + timestamp).replace(/\s+/g, ' ').trim();
  try { file.setName(exportName); } catch (err) {}

  try {
    const folder = DriveApp.getFolderById(LR_EXPORT_FOLDER_ID);
    folder.addFile(file);
    try {
      const root = DriveApp.getRootFolder();
      if (root) root.removeFile(file);
    } catch (removeErr) {}
  } catch (folderErr) {}

  return { success: true, url: file.getUrl(), name: file.getName(), message: 'Spreadsheet ' + file.getName() + ' siap dibuka.' };

}

function _lrWriteDailySummarySheet(sheet, rows, summary) {
  sheet.clear();
  sheet.setHiddenGridlines(true);
  sheet.setName('Ringkasan Harian');
  const headers = ['Tanggal', 'Total Penjualan', 'Total Pembelian', 'Biaya Operasional', 'Total Pengeluaran'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

  const data = (rows || []).map(r => [r.tanggal, r.penjualan || 0, r.pembelian || 0, r.bebanOperasional || 0, r.totalPengeluaran || 0]);
  if (data.length) {
    sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    sheet.getRange(2, 2, data.length, headers.length - 1).setNumberFormat('"Rp"#,##0');
  }

  const totals = ['TOTAL', summary.totalPenjualan || 0, summary.totalPembelian || 0, summary.totalBeban || 0, summary.totalPengeluaran || 0];
  const totalRowIndex = (data.length || 0) + 2;
  sheet.getRange(totalRowIndex, 1, 1, headers.length).setValues([totals]).setFontWeight('bold');
  sheet.getRange(totalRowIndex, 2, 1, headers.length - 1).setNumberFormat('"Rp"#,##0');
}

function _lrWriteDetailSheet(sheet, rows, meta) {
  sheet.clear();
  sheet.setHiddenGridlines(true);
  const sandTypes = Array.from(new Set(((meta && meta.sandTypes) || []).filter(Boolean))).sort();
  let expenseCategories = Array.from(new Set(((meta && meta.expenseCategories) || []).filter(cat => cat && String(cat).toLowerCase() !== 'modal belanja'))).sort();
  const headers = ['Tanggal', 'Proyek'];
  sandTypes.forEach(type => headers.push('Penjualan ' + type));
  headers.push('Total Penjualan');
  sandTypes.forEach(type => headers.push('Pembelian ' + type));
  headers.push('Total Pembelian');
  expenseCategories.forEach(cat => headers.push(cat));
  headers.push('Total Pengeluaran');
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

  const data = (rows || []).map(r => {
    const line = [r.tanggal, r.projectDisplay || r.project || '-'];
    sandTypes.forEach(type => {
      const value = (r.revenueByJenis && r.revenueByJenis[type]) || 0;
      line.push(value);
    });
    line.push(r.totalPenjualan || 0);
    sandTypes.forEach(type => {
      const value = (r.purchaseByJenis && r.purchaseByJenis[type]) || 0;
      line.push(value);
    });
    line.push(r.pembelianTotal || 0);
    expenseCategories.forEach(cat => {
      const value = (r.expenseByCategory && r.expenseByCategory[cat]) || 0;
      line.push(value);
    });
    line.push(r.totalPengeluaran || 0);
    return line;
  });

  if (data.length) {
    sheet.getRange(2, 1, data.length, headers.length).setValues(data);
  }

  const jualTotals = {};
  const beliTotals = {};
  const bebanTotals = {};
  let totalPenjualan = 0;
  let totalPembelian = 0;
  let totalPengeluaran = 0;
  (rows || []).forEach(r => {
    sandTypes.forEach(type => {
      jualTotals[type] = (jualTotals[type] || 0) + ((r.revenueByJenis && r.revenueByJenis[type]) || 0);
      beliTotals[type] = (beliTotals[type] || 0) + ((r.purchaseByJenis && r.purchaseByJenis[type]) || 0);
    });
    expenseCategories.forEach(cat => {
      bebanTotals[cat] = (bebanTotals[cat] || 0) + ((r.expenseByCategory && r.expenseByCategory[cat]) || 0);
    });
    totalPenjualan += r.totalPenjualan || 0;
    totalPembelian += r.pembelianTotal || 0;
    totalPengeluaran += r.totalPengeluaran || 0;
  });

  const totals = ['TOTAL', ''];
  sandTypes.forEach(type => totals.push(jualTotals[type] || 0));
  totals.push(totalPenjualan);
  sandTypes.forEach(type => totals.push(beliTotals[type] || 0));
  totals.push(totalPembelian);
  expenseCategories.forEach(cat => totals.push(bebanTotals[cat] || 0));
  totals.push(totalPengeluaran);

  const totalRowIndex = (data.length || 0) + 2;
  sheet.getRange(totalRowIndex, 1, 1, headers.length).setValues([totals]).setFontWeight('bold');
  const numericRows = Math.max(1, data.length + 1);
  sheet.getRange(2, 2, numericRows, headers.length - 1).setNumberFormat('"Rp"#,##0');
}

function _lrWritePeriodSheet(sheet, rows, sandTypesInput) {
  sheet.clear();
  sheet.setHiddenGridlines(true);
  const sandTypes = Array.from(new Set((sandTypesInput || []).filter(Boolean))).sort();
  const headers = ['Proyek', 'Pendapatan'];
  sandTypes.forEach(type => headers.push('Laba ' + type));
  headers.push('Laba Kotor', 'Beban Operasional', 'Laba Bersih');
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

  if (!rows.length) {
    sheet.getRange(2, 1).setValue('Tidak ada data').setFontColor('#6c757d');
    sheet.getRange(2, 1, 1, headers.length).mergeAcross();
    return;
  }

  const data = rows.map(r => {
    const line = [r.projectDisplay || r.project || '-'];
    line.push(r.revenue || 0);
    const marginMap = r.marginByJenis || {};
    sandTypes.forEach(type => {
      const value = marginMap.hasOwnProperty(type) ? marginMap[type] : 0;
      line.push(value);
    });
    const gross = (typeof r.marginNominal === 'number' ? r.marginNominal : r.grossProfit) || 0;
    line.push(gross);
    line.push(r.operasional || 0);
    line.push(r.netProfit || 0);
    return line;
  });

  sheet.getRange(2, 1, data.length, headers.length).setValues(data);
  sheet.getRange(2, 2, data.length, headers.length - 1).setNumberFormat('"Rp"#,##0');

  const totals = ['TOTAL'];
  let totalPendapatan = 0;
  const marginTotals = {};
  let totalGross = 0;
  let totalOperasional = 0;
  let totalNet = 0;
  rows.forEach(r => {
    totalPendapatan += r.revenue || 0;
    const marginMap = r.marginByJenis || {};
    sandTypes.forEach(type => {
      marginTotals[type] = (marginTotals[type] || 0) + (marginMap.hasOwnProperty(type) ? marginMap[type] : 0);
    });
    const gross = (typeof r.marginNominal === 'number' ? r.marginNominal : r.grossProfit) || 0;
    totalGross += gross;
    totalOperasional += r.operasional || 0;
    totalNet += r.netProfit || 0;
  });
  totals.push(totalPendapatan);
  sandTypes.forEach(type => totals.push(marginTotals[type] || 0));
  totals.push(totalGross);
  totals.push(totalOperasional);
  totals.push(totalNet);

  const totalRowIndex = data.length + 2;
  sheet.getRange(totalRowIndex, 1, 1, headers.length).setValues([totals]).setFontWeight('bold');
  sheet.getRange(totalRowIndex, 2, 1, headers.length - 1).setNumberFormat('"Rp"#,##0');
}

// =================== Helpers (Operasional) ===================

function _getOperasionalSummaryByDate(startDate, endDate, withKategoriDetail) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_JURNAL);
  const sh = ss.getSheetByName(JURNALDEPO_SHEET_NAME);
  if (!sh) return { totalDebit: 0, totalKredit: 0, kreditByDate: {}, kreditByDateAndKategori: {} };
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { totalDebit: 0, totalKredit: 0, kreditByDate: {}, kreditByDateAndKategori: {} };
  const vals = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
  const COL_TANGGAL = 1; // 0-based
  const COL_KATEGORI = 3;
  const COL_DEBIT = 7;
  const COL_KREDIT = 8;
  const kreditByDate = {};
  const kreditByDateAndKategori = {};
  let totalDebit = 0, totalKredit = 0;
  vals.forEach(r => {
    const v = r[COL_TANGGAL];
    if (!v) return;
    const d = (v instanceof Date) ? v : new Date(v);
    if (isNaN(d)) return;
    if (d < startDate || d > endDate) return;
    const ds = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const debit = parseFloat(r[COL_DEBIT]) || 0;
    const kredit = parseFloat(r[COL_KREDIT]) || 0;
    const katRaw = (r[COL_KATEGORI] || 'Lain-lain').toString().trim();
    const kat = katRaw || 'Lain-lain';
    // Abaikan kategori belanja pasir (sudah tercakup di sheet Pembelian)
    const lowerKat = kat.toLowerCase();
    if (/belanja\s*pasir/.test(lowerKat)) {
      return; // skip dari perhitungan pengeluaran operasional
    }
    totalDebit += debit; totalKredit += kredit;
    kreditByDate[ds] = (kreditByDate[ds] || 0) + kredit;
    if (withKategoriDetail) {
      if (!kreditByDateAndKategori[ds]) kreditByDateAndKategori[ds] = {};
      kreditByDateAndKategori[ds][kat] = (kreditByDateAndKategori[ds][kat] || 0) + kredit;
    }
  });
  return { totalDebit, totalKredit, kreditByDate, kreditByDateAndKategori };
}

function _fmtDate(v) {
  const d = (v instanceof Date) ? v : new Date(v);
  if (isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function _sumOtherCategories(map, known) {
  const kset = new Set((known||[]).map(s => String(s).toLowerCase()));
  return Object.keys(map||{}).reduce((acc, k) => {
    if (!kset.has(String(k).toLowerCase())) acc += parseFloat(map[k]||0) || 0;
    return acc;
  }, 0);
}

function _coerceNumberFlexible(value) {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') {
    return isNaN(value) ? null : value;
  }
  if (typeof value === 'string') {
    let text = value.trim();
    if (!text) return null;
    const isNegative = text.startsWith('-');
    const percent = text.includes('%');
    text = text.replace(/[^0-9,\.\,-]/g, '');
    if (!text || text === '-' || text === '.' || text === ',') return null;
    const lastComma = text.lastIndexOf(',');
    const lastDot = text.lastIndexOf('.');
    if (lastComma > -1 && lastDot > -1) {
      if (lastComma > lastDot) {
        text = text.replace('.', '').replace(',', '.');
      } else {
        text = text.replace(',', '');
      }
    } else if (lastComma > -1) {
      text = text.replace(',', '.');
    }
    if (isNegative && text[0] !== '-') text = '-' + text;
    const parsed = parseFloat(text);
    if (isNaN(parsed)) return null;
    return percent ? parsed : parsed;
  }
  const num = Number(value);
  return isNaN(num) ? null : num;
}


function _loadMarginConfig() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'lr_margin_cfg_v2';
  if (cache) {
    const cached = cache.get(cacheKey);
    if (cached) {
      try { return JSON.parse(cached); } catch (err) {}
    }
  }
  const cfg = { version: 2, byProject: {}, projectLabels: {} };
  try {
    const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      if (cache) cache.put(cacheKey, JSON.stringify(cfg), 60);
      return cfg;
    }
    const values = sheet.getDataRange().getValues();
    if (!values || values.length < 2) {
      if (cache) cache.put(cacheKey, JSON.stringify(cfg), 60);
      return cfg;
    }
    const headers = values[0].map(h => String(h || '').trim().toLowerCase());
    const idxProject = headers.findIndex(h => ['project', 'proyek', 'nama proyek', 'nama'].includes(h));
    const idxJenis = headers.findIndex(h => ['jenis', 'jenispasir', 'jenis pasir', 'produk', 'item', 'material'].includes(h));
    const idxMargin = headers.findIndex(h => ['margin', 'marginprofit', 'margin rp', 'margin_rp', 'margin (rp)', 'nilai', 'value'].includes(h));
    if (idxProject === -1 || idxJenis === -1 || idxMargin === -1) {
      if (cache) cache.put(cacheKey, JSON.stringify(cfg), 60);
      return cfg;
    }
    values.slice(1).forEach(row => {
      const projectRaw = row[idxProject];
      const jenisRaw = row[idxJenis];
      if (projectRaw == null || jenisRaw == null) return;
      const projectLabel = String(projectRaw).trim();
      const jenisLabelInput = String(jenisRaw).trim();
      if (!projectLabel || !jenisLabelInput) return;
      const marginNominal = _coerceNumberFlexible(row[idxMargin]);
      if (marginNominal === null) return;

      const projectKey = _lrNormalizeProjectKey(projectLabel);
      if (!projectKey) return;
      if (projectKey === 'default' || projectKey === '*') return;

      const jenisLabel = jenisLabelInput === '*' ? '*' : _lrNormalizeSandType(jenisLabelInput);
      const jenisKey = jenisLabel === '*' ? '*' : jenisLabel.toLowerCase();
      const value = Math.round(marginNominal);

      if (!cfg.byProject[projectKey]) {
        cfg.byProject[projectKey] = { label: projectLabel, jenis: {} };
      }
      cfg.projectLabels[projectKey] = projectLabel;
      const bucket = cfg.byProject[projectKey].jenis;
      if (jenisKey === '*') {
        bucket['*'] = value;
      } else {
        bucket[jenisKey] = value;
      }
    });
  } catch (err) {
    console.error('LR margin config error: ' + err);
  }
  try {
    if (cache) cache.put(cacheKey, JSON.stringify(cfg), 300);
  } catch (err) {}
  return cfg;
}

function _lrNormalizeProjectKey(project) {
  if (typeof margin_normalizeProjectKey === 'function') {
    return margin_normalizeProjectKey(project);
  }
  return (project || '').toString().trim().toLowerCase();
}

function _lrPrettifyProjectName(name) {
  if (typeof margin_prettifyProjectName === 'function') {
    return margin_prettifyProjectName(name);
  }
  if (!name) return '-';
  return String(name).replace(/_/g, ' ').replace(/\s+/g, ' ').trim();
}

function _lrNormalizeSandType(name) {
  const raw = (name || '').toString().trim().toLowerCase();
  if (!raw) return '';
  if (raw.includes('kering')) return 'Pasir Kering';
  if (raw.includes('kombor')) return 'Pasir Kombor';
  if (raw.includes('cuci')) return 'Pasir Cuci';
  try {
    return raw.replace(/\w/g, c => c.toUpperCase());
  } catch (e) {
    return (name || '').toString();
  }
}



function _lrLookupMarginPerUnit(config, project, jenis) {
  if (!config) return 0;
  const jenisKey = (jenis ? _lrNormalizeSandType(jenis) : '').toLowerCase();
  if (!jenisKey) return 0;
  const projectKey = _lrNormalizeProjectKey(project);
  const byProject = config.byProject || {};

  const projectEntry = byProject[projectKey];
  if (!projectEntry || !projectEntry.jenis) return 0;
  if (Object.prototype.hasOwnProperty.call(projectEntry.jenis, jenisKey)) {
    return projectEntry.jenis[jenisKey];
  }
  if (Object.prototype.hasOwnProperty.call(projectEntry.jenis, '*')) {
    return projectEntry.jenis['*'];
  }
  return 0;
}



function _lrReadMarginSnapshot(row) {
  if (!row) return null;
  const perUnitRaw = row.length > 19 ? _coerceNumberFlexible(row[19]) : null;
  const totalRaw = row.length > 20 ? _coerceNumberFlexible(row[20]) : null;
  const hasPerUnit = perUnitRaw !== null;
  const hasTotal = totalRaw !== null;
  if (!hasPerUnit && !hasTotal) return null;
  const volume = row.length > 7 ? (_coerceNumberFlexible(row[7]) || 0) : 0;
  const perUnit = hasPerUnit ? perUnitRaw : (volume ? (totalRaw || 0) / volume : 0);
  const total = hasTotal ? totalRaw : Math.round((perUnit || 0) * volume);
  const safePerUnit = isFinite(perUnit) ? perUnit : 0;
  const safeTotal = isFinite(total) ? total : 0;
  return { perUnit: safePerUnit, total: safeTotal };
}

function _lrAggregateProjectStats(salesRows, marginResolver) {
  const effectiveResolver = (marginResolver && typeof marginResolver.lookupPerUnit === 'function') ? marginResolver : margin_createResolver();
  const perProject = {};
  let totalRevenue = 0;
  let totalMargin = 0;
  let totalVolume = 0;
  const volumeByJenisGlobal = {};
  const sandTypesSet = new Set();
  (salesRows || []).forEach(row => {
    if (!row) return;
    const project = (row[17] || 'Umum').toString().trim() || 'Umum';
    const revenue = parseFloat(row[9]) || 0;
    const volumeRaw = parseFloat(row[7]);
    const volume = isFinite(volumeRaw) ? volumeRaw : 0;
    const jenisLabel = _lrNormalizeSandType(row[1]);
    const jenisKey = jenisLabel ? jenisLabel.toLowerCase() : '';

    const snapshot = _lrReadMarginSnapshot(row);
    let marginPerUnit = snapshot ? snapshot.perUnit : null;
    let marginValue = snapshot ? Math.round(snapshot.total || 0) : 0;
    if (!snapshot) {
      const tanggalTransaksi = row[2];
      const resolved = effectiveResolver.lookupPerUnit(project, jenisLabel, tanggalTransaksi);
      marginPerUnit = (typeof resolved === 'number' && isFinite(resolved)) ? resolved : 0;
      marginValue = Math.round((marginPerUnit || 0) * volume);
    }
    if (!isFinite(marginValue)) marginValue = 0;

    const stats = perProject[project] || { revenue: 0, margin: 0, marginByJenis: {}, revenueByJenis: {}, volumeByJenis: {}, jenisDisplay: {}, projectDisplay: _lrPrettifyProjectName(project), volume: 0 };
    stats.projectDisplay = stats.projectDisplay || _lrPrettifyProjectName(project);
    stats.revenue += revenue;
    stats.margin += marginValue;
    stats.volume += volume;
    if (jenisLabel) sandTypesSet.add(jenisLabel);
    if (jenisKey) {
      stats.marginByJenis[jenisKey] = (stats.marginByJenis[jenisKey] || 0) + marginValue;
      stats.revenueByJenis[jenisKey] = (stats.revenueByJenis[jenisKey] || 0) + revenue;
      stats.volumeByJenis[jenisKey] = (stats.volumeByJenis[jenisKey] || 0) + volume;
      stats.jenisDisplay[jenisKey] = jenisLabel;
      volumeByJenisGlobal[jenisKey] = (volumeByJenisGlobal[jenisKey] || 0) + volume;
    }
    perProject[project] = stats;

    totalRevenue += revenue;
    totalMargin += marginValue;
    totalVolume += volume;
  });
  return { perProject, totalRevenue, totalMargin, totalVolume, volumeByJenisGlobal, sandTypes: Array.from(sandTypesSet) };
}

function _lrProjectMarginDisplayMap(projectStats) {
  const result = {};
  if (!projectStats) return result;
  const marginByJenis = projectStats.marginByJenis || {};
  const labels = projectStats.jenisDisplay || {};
  Object.keys(marginByJenis).forEach(key => {
    const label = labels[key] || _lrNormalizeSandType(key);
    const name = label || key;
    result[name] = marginByJenis[key];
  });
  return result;
}
function _lrProjectVolumeDisplayMap(projectStats) {
  const result = {};
  if (!projectStats) return result;
  const volumeByJenis = projectStats.volumeByJenis || {};
  const labels = projectStats.jenisDisplay || {};
  Object.keys(volumeByJenis).forEach(key => {
    const label = labels[key] || _lrNormalizeSandType(key);
    const name = label || key;
    result[name] = volumeByJenis[key];
  });
  return result;
}

function _lrComputePeriodData(jualRows, beliRows, operasionalSummary) {
  const resolver = margin_createResolver();
  const stats = _lrAggregateProjectStats(jualRows || [], resolver);
  const beban = parseFloat((operasionalSummary && operasionalSummary.totalKredit) || 0);

  const purchaseVolumeByJenisTotal = {};
  (beliRows || []).forEach(row => {
    if (!row) return;
    const jenisLabel = _lrNormalizeSandType(row[1]);
    if (!jenisLabel) return;
    const jenisKey = jenisLabel.toLowerCase();
    const volRaw = parseFloat(row[7]);
    const volume = isFinite(volRaw) ? volRaw : 0;
    if (!volume) return;
    purchaseVolumeByJenisTotal[jenisKey] = (purchaseVolumeByJenisTotal[jenisKey] || 0) + volume;
  });
  const totalPurchaseVolume = Object.values(purchaseVolumeByJenisTotal).reduce((acc, val) => acc + (isFinite(val) ? Number(val) : 0), 0);

  const totalRevenue = stats.totalRevenue || 0;
  const totalMargin = stats.totalMargin || 0;
  const sandTypes = Array.from(new Set((stats.sandTypes || []).filter(Boolean))).sort();

  const perProject = Object.keys(stats.perProject || {}).sort().map(projectName => {
    const projectStats = stats.perProject[projectName] || {};
    const revenue = projectStats.revenue || 0;
    const gross = projectStats.margin || 0;
    const volumePenjualan = projectStats.volume || 0;
    const prop = totalRevenue > 0 ? revenue / totalRevenue : 0;
    const bebanAlloc = Math.round(beban * prop);
    const display = projectStats.projectDisplay || _lrPrettifyProjectName(projectName);
    const marginByJenis = _lrProjectMarginDisplayMap(projectStats);
    const volumeByJenisDisplay = _lrProjectVolumeDisplayMap(projectStats);
    const volumeByJenisRaw = projectStats.volumeByJenis || {};
    const jenisDisplay = projectStats.jenisDisplay || {};

    const purchaseVolumeByJenisDisplay = {};
    let purchaseVolume = 0;
    Object.keys(purchaseVolumeByJenisTotal).forEach(jenisKey => {
      const totalSalesVolumeJenis = (stats.volumeByJenisGlobal && stats.volumeByJenisGlobal[jenisKey]) || 0;
      if (!totalSalesVolumeJenis) return;
      const projectSalesVolJenis = volumeByJenisRaw[jenisKey] || 0;
      if (!projectSalesVolJenis) return;
      const allocVol = purchaseVolumeByJenisTotal[jenisKey] * (projectSalesVolJenis / totalSalesVolumeJenis);
      if (!allocVol) return;
      const label = jenisDisplay[jenisKey] || _lrNormalizeSandType(jenisKey);
      const name = label || jenisKey;
      purchaseVolumeByJenisDisplay[name] = (purchaseVolumeByJenisDisplay[name] || 0) + allocVol;
      purchaseVolume += allocVol;
    });

    return {
      project: projectName,
      projectDisplay: display,
      revenue,
      marginNominal: gross,
      grossProfit: gross,
      operasional: bebanAlloc,
      netProfit: gross - bebanAlloc,
      hpp: gross,
      marginByJenis: marginByJenis,
      volumePenjualan,
      volumePembelian: purchaseVolume,
      volumeByJenis: volumeByJenisDisplay,
      purchaseVolumeByJenis: purchaseVolumeByJenisDisplay
    };
  });

  const summary = {
    revenue: totalRevenue,
    marginNominal: totalMargin,
    marginAverage: totalRevenue > 0 ? totalMargin / totalRevenue : 0,
    grossProfit: totalMargin,
    operasional: beban,
    netProfit: totalMargin - beban,
    hpp: totalMargin,
    volumePenjualan: stats.totalVolume || 0,
    volumePembelian: totalPurchaseVolume
  };

  return { summary, perProject, sandTypes } ;
}


/**
 * Aggregator: data awal (daily summary + period summary) dalam 1 kali baca sumber.
 */

function labaRugi_getInitData(dateRangeISO) {
  const session = getActiveUserSession();
  if (!session || !session.isLoggedIn || !isAuthorized(session.role, 'labarugi_read')) {
    return { success: false, error: 'Akses ditolak. Membutuhkan izin labarugi_read.' };
  }
  try {
    if (!dateRangeISO || dateRangeISO.length < 2) throw new Error('Rentang tanggal tidak valid');
    const startDate = new Date(dateRangeISO[0]);
    const endDate = new Date(dateRangeISO[1]);
    endDate.setHours(23,59,59,999);

    const cache = CacheService.getScriptCache();
    const cb = cache.get('dashboarddepo_cb') || 'cb0';
    const key = ['lr_init', String(dateRangeISO[0]).slice(0,10), String(dateRangeISO[1]).slice(0,10), cb].join('_');
    const cached = cache.get(key);
    if (cached) { try { return JSON.parse(cached); } catch(e) {} }

    const penjualan = _getSheetData(SHEET_PENJUALAN);
    const pembelian = _getSheetData(SHEET_PEMBELIAN);
    const jual = _filterDataByDate(penjualan, 2, startDate, endDate);
    const beli = _filterDataByDate(pembelian, 2, startDate, endDate);
    const opr = _getOperasionalSummaryByDate(startDate, endDate, true);

    const jualByDate = _groupDataByDate(jual, 2, 9);
    const beliByDate = _groupDataByDate(beli, 2, 9);
    const jualVolByDate = _groupDataByDate(jual, 2, 7);
    const beliVolByDate = _groupDataByDate(beli, 2, 7);
    const bebanByDate = (opr && opr.kreditByDate) || {};
    const allDates = Array.from(new Set([ ...Object.keys(jualByDate), ...Object.keys(beliByDate), ...Object.keys(bebanByDate) ])).sort();
    const dailyRows = [];
    let sumJ=0,sumB=0,sumO=0,sumOut=0,sumSaldo=0,sumVolJ=0,sumVolB=0;
    allDates.forEach(d => {
      const penjualanRp = parseFloat(jualByDate[d] || 0);
      const pembelianRp = parseFloat(beliByDate[d] || 0);
      const volJual = parseFloat(jualVolByDate[d] || 0);
      const volBeli = parseFloat(beliVolByDate[d] || 0);
      const bebanRp = parseFloat(bebanByDate[d] || 0);
      const out = pembelianRp + bebanRp;
      const saldo = penjualanRp - out;
      dailyRows.push({ tanggal: d, penjualan: penjualanRp, penjualanVolume: volJual, pembelian: pembelianRp, pembelianVolume: volBeli, bebanOperasional: bebanRp, totalPengeluaran: out, saldoHarian: saldo });
      sumJ += penjualanRp; sumB += pembelianRp; sumO += bebanRp; sumOut += out; sumSaldo += saldo; sumVolJ += volJual; sumVolB += volBeli;
    });

    const dailySummary = { totalPenjualan: sumJ, totalPembelian: sumB, totalBeban: sumO, totalPengeluaran: sumOut, totalSaldo: sumSaldo, totalVolumePenjualan: sumVolJ, totalVolumePembelian: sumVolB };

    const periodData = _lrComputePeriodData(jual, beli, opr);
    const payload = { success: true, daily: { rows: dailyRows, summary: dailySummary }, period: periodData };
    cache.put(key, JSON.stringify(payload), 180);
    return payload;
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}














