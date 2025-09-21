/**
 * Backend untuk Manajemen Penagihan (Invoice Penjualan)
 * - Membuat invoice dari transaksi penjualan yang belum ditagihkan
 * - Mencegah double-invoice dengan kolom InvoiceID pada Daftar_Penjualan
 * - Mencatat pembayaran parsial dan update status
 */

// Nama sheet standar
const BILLING_SHEET_INVOICE = 'Invoice_Penjualan';
const BILLING_SHEET_PEMBAYARAN = 'Pembayaran_InvoicePenjualan';
const BILLING_SHEET_PEMBAYARAN_DETAIL = 'Pembayaran_Detail_InvoicePenjualan';
const BILLING_SHEET_SALES = 'Daftar_Penjualan';

function billing_require(feature) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, feature)) {
    throw new Error('Akses ditolak. Membutuhkan izin: ' + feature);
  }
  return session;
}

function billing_getSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  return sh || null;
}

function billing_ensureSheetWithHeaders(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    // Pastikan kolom header minimal tersedia
    const lastCol = Math.max(sh.getLastColumn(), headers.length);
    const existing = (lastCol > 0) ? (sh.getRange(1, 1, 1, lastCol).getValues()[0] || []) : [];
    const exLower = existing.map(h => (h || '').toString().trim().toLowerCase());
    headers.forEach((h, i) => {
      if (!exLower[i] || exLower[i] === '' || exLower[i] !== h.toLowerCase()) {
        sh.getRange(1, i + 1).setValue(h);
      }
    });
  }
  return sh;
}

function billing_getHeaderIndexMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return {};
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim());
  const idx = {};
  headers.forEach((h, i) => { idx[h] = i; idx[h.toLowerCase()] = i; });
  return idx;
}

function billing_ensureColumn(sheet, headerName) {
  const idx = billing_getHeaderIndexMap_(sheet);
  const lc = (headerName || '').toLowerCase();
  if (typeof idx[lc] === 'number') return idx[lc];
  const insertAt = Math.max(1, sheet.getLastColumn() + 1);
  sheet.getRange(1, insertAt).setValue(headerName);
  return insertAt - 1; // zero-based index
}

function billing_formatDate(d) {
  if (!(d instanceof Date) || isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
}

function billing_parseDateInput(s) {
  if (!s) return null;
  // Expect yyyy-mm-dd or dd/mm/yyyy
  const str = String(s).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return new Date(str + 'T00:00:00');
  const m = str.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (m) return new Date(`${m[3]}-${m[2]}-${m[1]}T00:00:00`);
  const d = new Date(str);
  return isNaN(d) ? null : d;
}

// Helper: Normalisasi ID invoice agar tahan terhadap variasi spasi/dash
function billing_normalizeId_(s) {
  try {
    return String(s || '')
      .replace(/[\u2010-\u2015\u2212]/g, '-') // ganti berbagai jenis dash ke '-'
      .replace(/\s+/g, '') // hilangkan semua spasi
      .trim()
      .toLowerCase();
  } catch (e) {
    return String(s || '').trim().toLowerCase();
  }
}

function billing_generateInvoiceNo_(ss) {
  // Ambil bulan dan tahun
  const now = new Date();
  const bulan = Utilities.formatDate(now, Session.getScriptTimeZone(), 'MM'); // 09
  const tahun = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy'); // 2025

  const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, [
    'InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir',
    'Total','Dibayar','Outstanding','Status'
  ]);

  const lastRow = sh.getLastRow();
  // Ambil semua nomor invoice existing
  const data = (lastRow > 1) ? sh.getRange(2, 1, lastRow - 1, 1).getValues().flat().filter(Boolean) : [];

  // Filter berdasarkan bulan/tahun berjalan
  const pattern = `INV/HMP/`;
  const nums = data
    .filter(v => String(v).indexOf(pattern) === 0 && v.includes(`/${bulan}-${tahun}`))
    .map(v => {
      const parts = String(v).split('/');
      return parseInt(parts[2], 10) || 0; // ambil nomor urut (0001)
    })
    .filter(n => !isNaN(n));

  const next = (nums.length ? Math.max.apply(null, nums) : 0) + 1;
  const nomorUrut = ('000' + next).slice(-4); // 0001

  // Format akhir: INV/HMP/0001/09-2025
  return `INV/HMP/${nomorUrut}/${bulan}-${tahun}`;
}

function billing_getJenisPasirList_(project) {
  // Gunakan data harga jual sebagai sumber daftar jenis pasir
  try {
    if (typeof sales_getHargaJualDataByProject === 'function') {
      const items = sales_getHargaJualDataByProject(project || 'PT_ADP_YOGYAKARTA');
      return (items || []).map(x => x && x.jenisPasir).filter(Boolean);
    }
  } catch (e) {}
  return [];
}

function billing_getInitialData(project, dateFrom, dateTo, jenisPasir) {
  billing_require('penagihan_read');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const projList = (typeof sales_listProjects === 'function') ? sales_listProjects() : ['PT_ADP_YOGYAKARTA'];
    // Default project should be PT_ADP_YOGYAKARTA when available
    const DEFAULT_PROJ = 'PT_ADP_YOGYAKARTA';
    const proj = project || (projList.find(p => normalizeProject_(p) === DEFAULT_PROJ) || projList[0]);
    const jenisList = billing_getJenisPasirList_(proj);

    const summary = billing_getSummaryByProject_(proj);
    const eligible = billing_listEligibleTransactions({ project: proj, dateFrom: dateFrom, dateTo: dateTo, jenisPasir: jenisPasir });
    const invoices = billing_listInvoices({ project: proj, dateFrom: dateFrom, dateTo: dateTo });

    return {
      success: true,
      projects: projList,
      project: proj,
      jenisPasirList: jenisList,
      jenisPasir: jenisPasir || '',
      summary: summary,
      eligible: eligible,
      invoices: invoices
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function billing_listEligibleTransactions(filter) {
  billing_require('penagihan_read');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(BILLING_SHEET_SALES);
  if (!sh) return [];

  // Pastikan kolom InvoiceID tersedia
  const idxInvoiceID = billing_ensureColumn(sh, 'InvoiceID');

  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];

  const lastCol = sh.getLastColumn();
  const range = sh.getRange(2, 1, lastRow - 1, lastCol);
  const values = range.getValues();

  // Indeks kolom data penting (fallback ke posisi standar dari Penjualan_backend)
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
  const findIdx = (names, fallback) => {
    const targets = Array.isArray(names) ? names.map(n => n.toLowerCase()) : [String(names).toLowerCase()];
    for (let i = 0; i < headers.length; i++) {
      const h = headers[i];
      if (targets.includes(h)) return i;
    }
    return fallback;
  };
  const iNoNota = findIdx(['nonota','no nota','no_nota'], 0);
  const iJenis = findIdx(['jenispasir','jenis pasir','jenis_pasir'], 1);
  const iTanggal = findIdx(['tanggal'], 2);
  const iVolume = findIdx(['volume'], 7);
  const iHarga = findIdx(['harga'], 8);
  const iTotal = findIdx(['total'], 9);
  const iProject = findIdx(['project','proyek'], 17);

  let from = billing_parseDateInput(filter && filter.dateFrom);
  let to = billing_parseDateInput(filter && filter.dateTo);
  // Jadikan batas akhir inklusif sepanjang hari (23:59:59.999)
  if (to) {
    to = new Date(to.getFullYear(), to.getMonth(), to.getDate(), 23, 59, 59, 999);
  }
  const project = (filter && filter.project) ? String(filter.project).trim() : '';
  const jenisFilter = (filter && filter.jenisPasir) ? String(filter.jenisPasir).trim().toLowerCase() : '';

  const rows = values.map((r, idx0) => {
    const inv = String(r[idxInvoiceID] || '').trim();
    const tgl = r[iTanggal] instanceof Date ? r[iTanggal] : (r[iTanggal] ? new Date(r[iTanggal]) : null);
    const jenis = r[iJenis];
    const proj = r[iProject] || '';
    const okDate = (!from || (tgl && tgl >= from)) && (!to || (tgl && tgl <= to));
    const okProject = !project || normalizeProject_(String(proj||'')) === normalizeProject_(String(project||''));
    const okJenis = !jenisFilter || String(jenis || '').toLowerCase() === jenisFilter;
    const eligible = !inv && okDate && okProject && okJenis;
    return {
      _rowIndex: idx0 + 2, // 1-based with header offset
      noNota: r[iNoNota],
      tanggal: billing_formatDate(tgl),
      jenisPasir: jenis,
      volume: parseFloat(r[iVolume]) || 0,
      harga: parseFloat(r[iHarga]) || 0,
      total: parseFloat(r[iTotal]) || (parseFloat(r[iVolume])||0) * (parseFloat(r[iHarga])||0),
      invoiceId: inv || '',
      project: proj || '',
      statusInvoice: inv ? ('Invoice #' + inv) : 'Belum Ditagihkan',
      selectable: eligible
    };
  }).filter(r => r.selectable === true);
  return rows;
}

function billing_createInvoice(payload) {
  billing_require('penagihan_add');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const salesSheet = ss.getSheetByName(BILLING_SHEET_SALES);
    if (!salesSheet) throw new Error('Sheet Daftar_Penjualan tidak ditemukan');
    const invSheet = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);

    // Pastikan kolom InvoiceID
    const idxInvoiceID = billing_ensureColumn(salesSheet, 'InvoiceID');

    const noNotaList = (payload && payload.noNotaList) ? payload.noNotaList : [];
    if (!Array.isArray(noNotaList) || noNotaList.length === 0) {
      return { success: false, message: 'Tidak ada transaksi dipilih.' };
    }

    // Ambil semua data sales untuk validasi
    const lastRow = salesSheet.getLastRow();
    const lastCol = salesSheet.getLastColumn();
    const headers = salesSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const arr = Array.isArray(names) ? names.map(n => n.toLowerCase()) : [String(names).toLowerCase()];
      for (let i = 0; i < headers.length; i++) if (arr.includes(headers[i])) return i;
      return fallback;
    };
    const iNoNota = findIdx(['nonota','no nota','no_nota'], 0);
    const iTanggal = findIdx(['tanggal'], 2);
    const iTotal = findIdx(['total'], 9);
    const iProject = findIdx(['project','proyek'], 17);

    if (lastRow <= 1) return { success: false, message: 'Tidak ada data penjualan.' };
    const values = salesSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

    // Index by NoNota
    const mapByNo = new Map();
    values.forEach((r, idx0) => mapByNo.set(String(r[iNoNota]), { row: r, index: idx0 + 2 }));

    // Validasi eligible (tidak memiliki InvoiceID)
    const invalid = [];
    let total = 0;
    let minDate = null, maxDate = null;
    let project = payload && payload.project ? String(payload.project) : '';
    const affectedRows = [];
    noNotaList.forEach(no => {
      const rec = mapByNo.get(String(no));
      if (!rec) { invalid.push(no + ' (tidak ditemukan)'); return; }
      const inv = String(rec.row[idxInvoiceID] || '').trim();
      if (inv) { invalid.push(no + ' (sudah ditagihkan: ' + inv + ')'); return; }
      const tgl = rec.row[iTanggal] instanceof Date ? rec.row[iTanggal] : (rec.row[iTanggal] ? new Date(rec.row[iTanggal]) : null);
      const ttl = parseFloat(rec.row[iTotal]) || 0;
      total += ttl;
      if (tgl) {
        if (!minDate || tgl < minDate) minDate = tgl;
        if (!maxDate || tgl > maxDate) maxDate = tgl;
      }
      if (!project) project = rec.row[iProject] || '';
      affectedRows.push(rec.index);
    });
    if (invalid.length) {
      return { success: false, message: 'Sebagian transaksi tidak valid/eligible', detail: invalid };
    }
    if (!project) project = (payload && payload.project) || '';

    const invoiceId = billing_generateInvoiceNo_(ss);
    const today = new Date();
    const periodStart = (minDate || billing_parseDateInput(payload && payload.dateFrom) || today);
    const periodEnd = (maxDate || billing_parseDateInput(payload && payload.dateTo) || today);
    const dibayar = 0;
    const outstanding = total - dibayar;
    const status = 'Belum';

    invSheet.appendRow([
      invoiceId,
      today,
      project,
      periodStart,
      periodEnd,
      total,
      dibayar,
      outstanding,
      status
    ]);

    // Update InvoiceID untuk setiap transaksi
    affectedRows.forEach(rIdx => {
      salesSheet.getRange(rIdx, idxInvoiceID + 1).setValue(invoiceId);
    });

    return { success: true, invoiceId: invoiceId, total: total, count: affectedRows.length };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function billing_listInvoices(filter) {
  billing_require('penagihan_read');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return [];
    const vals = sh.getRange(2, 1, lastRow - 1, 9).getValues();
    const project = filter && filter.project ? String(filter.project) : '';
    // Permintaan: Daftar Invoice berdasarkan filter proyek saja
    // Abaikan filter tanggal agar perubahan tanggal tidak mempengaruhi daftar invoice
    const from = null; // billing_parseDateInput(filter && filter.dateFrom);
    const to = null;   // billing_parseDateInput(filter && filter.dateTo);

    // Recompute payments and status inline
    const paySheet = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN, ['InvoiceID','TanggalBayar','JumlahBayar','NoPembayaran','ProyekPembayaran','Keterangan']);
    const lastPay = paySheet.getLastRow();
    const payMap = new Map();
    if (lastPay > 1) {
      const lastPayCol = paySheet.getLastColumn();
      const headersPay = paySheet.getRange(1, 1, 1, lastPayCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
      const idxId = headersPay.indexOf('invoiceid');
      const idxAmt = headersPay.indexOf('jumlahbayar');
      const pvals = paySheet.getRange(2, 1, lastPay - 1, lastPayCol).getValues();
      pvals.forEach(r => {
        const id = String(idxId >= 0 ? r[idxId] : r[0] || '');
        const amt = parseFloat(idxAmt >= 0 ? r[idxAmt] : r[2]) || 0;
        if (id) payMap.set(id, (payMap.get(id) || 0) + amt);
      });
    }

    const out = [];
    vals.forEach((r, i) => {
      const id = String(r[0]);
      const tgl = r[1] instanceof Date ? r[1] : (r[1] ? new Date(r[1]) : null);
      const proj = r[2] || '';
      const pStart = r[3];
      const pEnd = r[4];
      const total = parseFloat(r[5]) || 0;
      const dibayar = payMap.has(id) ? payMap.get(id) : (parseFloat(r[6]) || 0);
      let outstanding = Math.max(0, total - dibayar);
      let status = dibayar <= 0 ? 'Belum' : (outstanding <= 0 ? 'Lunas' : 'Parsial');

      // Update sheet if differs
      const rowIndex = i + 2;
      const needUpdate = ((parseFloat(r[6]) || 0) !== dibayar) || ((parseFloat(r[7]) || 0) !== outstanding) || (String(r[8] || '') !== status);
      if (needUpdate) {
        sh.getRange(rowIndex, 7, 1, 3).setValues([[dibayar, outstanding, status]]);
      }

      const inProject = !project || normalizeProject_(String(proj||'')) === normalizeProject_(String(project||''));
      if (inProject) {
          out.push({
            invoiceId: id,
            tanggalInvoice: billing_formatDate(tgl),
            periode:  `${billing_formatDate(pStart)} - ${billing_formatDate(pEnd)}`, 
            total: total,
            dibayar: dibayar,
            outstanding: outstanding,
            status: status,
            // Return project display with spaces for UI convenience
            proyek: String(proj||'').replace(/_/g,' ')
          });
      }
    });
    return out;
  } catch (e) {
    return [];
  }
}

function billing_getSummaryByProject_(project) {
  try {
    const list = billing_listInvoices({ project: project });
    const total = list.reduce((a, x) => a + (x.total || 0), 0);
    const dibayar = list.reduce((a, x) => a + (x.dibayar || 0), 0);
    const outstanding = Math.max(0, total - dibayar);
    return { total, dibayar, outstanding };
  } catch (e) {
    return { total: 0, dibayar: 0, outstanding: 0 };
  }
}

// Server-side paging for eligible transactions
function billing_listEligiblePage(payload) {
  billing_require('penagihan_read');
  try {
    const page = Math.max(1, parseInt(payload && payload.page, 10) || 1);
    const pageSize = Math.max(1, parseInt(payload && payload.pageSize, 10) || 50);
    // We'll iterate once and only collect the slice
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sh = ss.getSheetByName(BILLING_SHEET_SALES);
    if (!sh) return { success: true, rows: [], total: 0, page: page, pageSize: pageSize };
    const idxInvoiceID = billing_ensureColumn(sh, 'InvoiceID');
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    if (lastRow <= 1) return { success: true, rows: [], total: 0, page, pageSize };

    const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const targets = Array.isArray(names) ? names.map(n => n.toLowerCase()) : [String(names).toLowerCase()];
      for (let i = 0; i < headers.length; i++) { if (targets.includes(headers[i])) return i; }
      return fallback;
    };
    const iNoNota = findIdx(['nonota','no nota','no_nota'], 0);
    const iJenis = findIdx(['jenispasir','jenis pasir','jenis_pasir'], 1);
    const iTanggal = findIdx(['tanggal'], 2);
    const iVolume = findIdx(['volume'], 7);
    const iHarga = findIdx(['harga'], 8);
    const iTotal = findIdx(['total'], 9);
    const iProject = findIdx(['project','proyek'], 17);

    let from = billing_parseDateInput(payload && payload.dateFrom);
    let to = billing_parseDateInput(payload && payload.dateTo);
    if (to) to = new Date(to.getFullYear(), to.getMonth(), to.getDate(), 23, 59, 59, 999);
    const project = (payload && payload.project) ? String(payload.project).trim() : '';
    const jenisFilter = (payload && payload.jenisPasir) ? String(payload.jenisPasir).trim().toLowerCase() : '';

    const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    let total = 0;
    const startIdx = (page - 1) * pageSize;
    const endIdx = startIdx + pageSize;
    const rows = [];
    for (let idx0 = 0; idx0 < values.length; idx0++) {
      const r = values[idx0];
      const inv = String(r[idxInvoiceID] || '').trim();
      const tgl = r[iTanggal] instanceof Date ? r[iTanggal] : (r[iTanggal] ? new Date(r[iTanggal]) : null);
      const jenis = r[iJenis];
      const proj = r[iProject] || '';
      const okDate = (!from || (tgl && tgl >= from)) && (!to || (tgl && tgl <= to));
      const okProject = !project || normalizeProject_(String(proj||'')) === normalizeProject_(String(project||''));
      const okJenis = !jenisFilter || String(jenis || '').toLowerCase() === jenisFilter;
      const eligible = !inv && okDate && okProject && okJenis;
      if (eligible) {
        if (total >= startIdx && total < endIdx) {
          rows.push({
            _rowIndex: idx0 + 2,
            noNota: r[iNoNota],
            tanggal: billing_formatDate(tgl),
            jenisPasir: jenis,
            volume: parseFloat(r[iVolume]) || 0,
            harga: parseFloat(r[iHarga]) || 0,
            total: parseFloat(r[iTotal]) || (parseFloat(r[iVolume])||0) * (parseFloat(r[iHarga])||0),
            invoiceId: '',
            project: proj,
            statusInvoice: 'Belum Ditagihkan',
            selectable: true
          });
        }
        total++;
      }
    }
    return { success: true, rows: rows, total: total, page: page, pageSize: pageSize };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Server-side paging for invoices list
function billing_listInvoicesPage(payload) {
  billing_require('penagihan_read');
  try {
    const page = Math.max(1, parseInt(payload && payload.page, 10) || 1);
    const pageSize = Math.max(1, parseInt(payload && payload.pageSize, 10) || 50);
    const project = payload && payload.project ? String(payload.project) : '';
    // Permintaan: halaman daftar invoice dipengaruhi proyek saja (abaikan tanggal)
    const from = null;
    const to = null;

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: true, rows: [], total: 0, page, pageSize };

    // Build payment map once
    const paySheet = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN, ['InvoiceID','TanggalBayar','JumlahBayar','NoPembayaran','ProyekPembayaran','Keterangan']);
    const lastPay = paySheet.getLastRow();
    const payMap = new Map();
    if (lastPay > 1) {
      const lastPayCol = paySheet.getLastColumn();
      const headersPay = paySheet.getRange(1, 1, 1, lastPayCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
      const idxId = headersPay.indexOf('invoiceid');
      const idxAmt = headersPay.indexOf('jumlahbayar');
      const pvals = paySheet.getRange(2, 1, lastPay - 1, lastPayCol).getValues();
      pvals.forEach(r => {
        const id = String(idxId >= 0 ? r[idxId] : r[0] || '');
        const amt = parseFloat(idxAmt >= 0 ? r[idxAmt] : r[2]) || 0;
        if (id) payMap.set(id, (payMap.get(id) || 0) + amt);
      });
    }

    const vals = sh.getRange(2, 1, lastRow - 1, 9).getValues();
    let total = 0;
    const startIdx = (page - 1) * pageSize;
    const endIdx = startIdx + pageSize;
    const out = [];
    for (let i=0;i<vals.length;i++){
      const r = vals[i];
      const id = String(r[0]);
      const tgl = r[1] instanceof Date ? r[1] : (r[1] ? new Date(r[1]) : null);
      const proj = r[2] || '';
      const pStart = r[3];
      const pEnd = r[4];
      const totalAmt = parseFloat(r[5]) || 0;
      const dibayar = payMap.has(id) ? payMap.get(id) : (parseFloat(r[6]) || 0);
      const outstanding = Math.max(0, totalAmt - dibayar);
      const status = dibayar <= 0 ? 'Belum' : (outstanding <= 0 ? 'Lunas' : 'Parsial');
      const inProject = !project || normalizeProject_(String(proj||'')) === normalizeProject_(String(project||''));
      if (inProject) {
        if (total >= startIdx && total < endIdx) {
          out.push({
            invoiceId: id,
            tanggalInvoice: billing_formatDate(tgl),
            periode: `${billing_formatDate(pStart)} - ${billing_formatDate(pEnd)}`,
            total: totalAmt,
            dibayar: dibayar,
            outstanding: outstanding,
            status: status,
            proyek: String(proj||'').replace(/_/g,' ')
          });
        }
        total++;
      }
    }
    return { success: true, rows: out, total: total, page: page, pageSize: pageSize };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Lightweight initial metadata to avoid listing large datasets
function billing_getInitialMeta(project, dateFrom, dateTo, jenisPasir) {
  billing_require('penagihan_read');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const projList = (typeof sales_listProjects === 'function') ? sales_listProjects() : ['PT_ADP_YOGYAKARTA'];
    // Default to PT_ADP_YOGYAKARTA if available
    const DEFAULT_PROJ = 'PT_ADP_YOGYAKARTA';
    const proj = project || (projList.find(p => normalizeProject_(p) === DEFAULT_PROJ) || projList[0]);
    const jenisList = billing_getJenisPasirList_(proj);
    const summary = billing_getSummaryByProject_(proj);
    return { success: true, projects: projList, project: proj, jenisPasirList: jenisList, jenisPasir: jenisPasir || '', summary };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function billing_addPayment(payload) {
  billing_require('penagihan_add');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN, ['InvoiceID','TanggalBayar','JumlahBayar','NoPembayaran','ProyekPembayaran','Keterangan']);
    const id = String(payload && payload.invoiceId || '').trim();
    const tanggal = billing_parseDateInput(payload && payload.tanggalBayar) || new Date();
    const amount = parseFloat(payload && payload.jumlahBayar) || 0;
    const noPembayaran = (payload && payload.noPembayaran) ? String(payload.noPembayaran) : '';
    const proyekPembayaran = (payload && payload.proyekPembayaran) ? String(payload.proyekPembayaran) : '';
    const ket = (payload && payload.keterangan) ? String(payload.keterangan) : '';
    if (!id) return { success: false, message: 'InvoiceID wajib diisi.' };
    if (!(amount > 0)) return { success: false, message: 'Jumlah bayar harus > 0.' };
    sh.appendRow([id, tanggal, amount, noPembayaran, proyekPembayaran, ket]);

    // Simpan detail yang dipilih (penandaan No Nota terbayar)
    try {
      const detailSelected = Array.isArray(payload && payload.noNotaList) ? payload.noNotaList : [];
      if (detailSelected.length) {
        const sales = ss.getSheetByName(BILLING_SHEET_SALES);
        if (sales) {
          const lastRow = sales.getLastRow();
          const lastCol = sales.getLastColumn();
          const headers = lastCol>0 ? sales.getRange(1,1,1,lastCol).getValues()[0].map(h => (h||'').toString().trim().toLowerCase()) : [];
          const iNoNota = headers.indexOf('nonota') !== -1 ? headers.indexOf('nonota') : 0;
          const iTotal = headers.indexOf('total') !== -1 ? headers.indexOf('total') : 9;
          const vals = lastRow>1 ? sales.getRange(2,1,lastRow-1,lastCol).getValues() : [];
          const mapByNo = new Map();
          vals.forEach(r => mapByNo.set(String(r[iNoNota]), r));
          const det = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN_DETAIL, ['InvoiceID','NoNota','TanggalBayar','JumlahLine','NoPembayaran','ProyekPembayaran']);
          // Kumpulan no nota yang sudah pernah ditandai untuk invoice ini (hindari duplikasi)
          const detLast = det.getLastRow();
          let paidSet = new Set();
          if (detLast > 1) {
            const exists = det.getRange(2,1,detLast-1,2).getValues();
            exists.forEach(row => { if (String(row[0]) === id) paidSet.add(String(row[1])); });
          }
          const rows = [];
          detailSelected.forEach(no => {
            const rec = mapByNo.get(String(no));
            const lineTotal = rec ? (parseFloat(rec[iTotal]) || 0) : 0;
            if (!paidSet.has(String(no))) {
              rows.push([id, String(no), tanggal, lineTotal, noPembayaran, proyekPembayaran]);
            }
          });
          if (rows.length) det.getRange(det.getLastRow()+1,1,rows.length, rows[0].length).setValues(rows);
        }
      }
    } catch (e) { /* ignore errors in detail writing */ }
    // Trigger re-list to update status
    const list = billing_listInvoices({ project: payload && payload.project });
    return { success: true, message: 'Pembayaran dicatat.', invoices: list };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function billing_getInvoiceDetail(invoiceId) {
  billing_require('penagihan_read');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(BILLING_SHEET_SALES);
    if (!sh) return [];
    const idxInvoice = billing_ensureColumn(sh, 'InvoiceID');
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    if (lastRow <= 1) return [];
    const vals = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    // Kumpulan NoNota yang sudah pernah ditandai dibayarkan pada invoice ini
    let paidSet = new Set();
    try {
      const det = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN_DETAIL, ['InvoiceID','NoNota','TanggalBayar','JumlahLine','NoPembayaran','ProyekPembayaran']);
      const dr = det.getLastRow();
      if (dr > 1) {
        const dvals = det.getRange(2,1,dr-1,2).getValues();
        dvals.forEach(row => { if (String(row[0]) === String(invoiceId)) paidSet.add(String(row[1])); });
      }
    } catch (e) { /* abaikan */ }
    const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const arr = Array.isArray(names) ? names.map(n => n.toLowerCase()) : [String(names).toLowerCase()];
      for (let i = 0; i < headers.length; i++) if (arr.includes(headers[i])) return i;
      return fallback;
    };
    const iNoNota = findIdx(['nonota','no nota','no_nota'], 0);
    const iTanggal = findIdx(['tanggal'], 2);
    const iNamaDriver = findIdx(['namadriver','driver','nama driver'], 3);
    const iNoPol = findIdx(['nopol','no pol','no_pol'], 4);
    const iJamMuat = findIdx(['jammuat','jam muat','jam_muat'], 5);
    const iTujuan = findIdx(['tujuan'], 6);
    const iJenis = findIdx(['jenispasir','jenis pasir','jenis_pasir'], 1);
    const iVolume = findIdx(['volume'], 7);
    const iHarga = findIdx(['harga'], 8);
    const iTotal = findIdx(['total'], 9);

    const out = [];
    vals.forEach(r => {
      if (String(r[idxInvoice]) === String(invoiceId)) {
        const tgl = r[iTanggal] instanceof Date ? r[iTanggal] : (r[iTanggal] ? new Date(r[iTanggal]) : null);
        out.push({
          no: '',
          tanggal: billing_formatDate(tgl),
          namaDriver: r[iNamaDriver],
          noPol: r[iNoPol],
          jamMuat: (r[iJamMuat] instanceof Date) ? Utilities.formatDate(r[iJamMuat], Session.getScriptTimeZone(), 'HH:mm') : (r[iJamMuat] || ''),
          tujuan: r[iTujuan],
          noNota: r[iNoNota],
          jenisPasir: r[iJenis],
          volume: parseFloat(r[iVolume]) || 0,
          harga: parseFloat(r[iHarga]) || 0,
          total: parseFloat(r[iTotal]) || 0,
          paid: paidSet.has(String(r[iNoNota]))
        });
      }
    });
    return out;
  } catch (e) {
    return [];
  }
}

// Tambah/hapus No Nota dari sebuah invoice dan hitung ulang total + periode
function billing_updateInvoiceItems(payload) {
  billing_require('penagihan_add');
  try {
    const id = String(payload && payload.invoiceId || '').trim();
    if (!id) return { success: false, message: 'InvoiceID wajib diisi.' };
    const addList = Array.isArray(payload && payload.addNoNotaList) ? payload.addNoNotaList.map(String) : [];
    const removeList = Array.isArray(payload && payload.removeNoNotaList) ? payload.removeNoNotaList.map(String) : [];

    if (!addList.length && !removeList.length) return { success: false, message: 'Tidak ada perubahan item.' };

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const inv = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const pay = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN, ['InvoiceID','TanggalBayar','JumlahBayar','NoPembayaran','ProyekPembayaran','Keterangan']);

    // Tolak perubahan jika sudah ada pembayaran pada invoice ini
    const lastPay = pay.getLastRow();
    if (lastPay > 1) {
      const ids = pay.getRange(2,1,lastPay-1,1).getValues().flat();
      if (ids.some(x => String(x) === id)) {
        return { success: false, message: 'Tidak dapat mengubah item: sudah ada pembayaran pada invoice ini.' };
      }
    }

    // Cari baris invoice + proyek
    const lastInv = inv.getLastRow();
    if (lastInv <= 1) return { success: false, message: 'Invoice tidak ditemukan.' };
    const invVals = inv.getRange(2,1,lastInv-1,9).getValues();
    const headersInv = inv.getRange(1,1,1,9).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
    const iId = headersInv.indexOf('invoiceid');
    const iProj = headersInv.indexOf('proyek');
    const iTglInv = headersInv.indexOf('tanggalinvoice');
    const iPAwal = headersInv.indexOf('periodeawal');
    const iPAkhir = headersInv.indexOf('periodeakhir');
    const iTotal = headersInv.indexOf('total');
    let invRowIndex = -1; let invProject = '';
    for (let i=0;i<invVals.length;i++){
      if (String(invVals[i][iId]).trim() === id) { invRowIndex = i + 2; invProject = String(invVals[i][iProj]||''); break; }
    }
    if (invRowIndex === -1) return { success: false, message: 'Invoice tidak ditemukan.' };

    // Siapkan sheet penjualan
    const sales = ss.getSheetByName(BILLING_SHEET_SALES);
    if (!sales) return { success: false, message: 'Sheet penjualan tidak ditemukan.' };
    const lastSalesRow = sales.getLastRow();
    const lastSalesCol = sales.getLastColumn();
    if (lastSalesRow <= 1) return { success: false, message: 'Tidak ada data penjualan.' };
    const salesHeaders = sales.getRange(1,1,1,lastSalesCol).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
    const idxInvCol = billing_ensureColumn(sales, 'InvoiceID');
    const iNoNota = salesHeaders.indexOf('nonota') !== -1 ? salesHeaders.indexOf('nonota') : 0;
    const iTanggal = salesHeaders.indexOf('tanggal') !== -1 ? salesHeaders.indexOf('tanggal') : 2;
    const iTotalSales = salesHeaders.indexOf('total') !== -1 ? salesHeaders.indexOf('total') : 9;
    const iProjectSales = (salesHeaders.indexOf('project') !== -1) ? salesHeaders.indexOf('project') : (salesHeaders.indexOf('proyek') !== -1 ? salesHeaders.indexOf('proyek') : 17);
    const salesVals = sales.getRange(2,1,lastSalesRow-1,lastSalesCol).getValues();

    // Map NoNota -> index + row
    const mapByNo = new Map();
    salesVals.forEach((r, idx0) => mapByNo.set(String(r[iNoNota]), { row: r, idx: idx0 + 2 }));

    const errors = [];
    // Proses removal
    removeList.forEach(no => {
      const rec = mapByNo.get(String(no));
      if (!rec) { errors.push(no + ' tidak ditemukan'); return; }
      const curInv = String(rec.row[idxInvCol] || '').trim();
      if (curInv !== id) { errors.push(no + ' bukan bagian dari invoice'); return; }
      sales.getRange(rec.idx, idxInvCol+1).setValue('');
    });

    // Proses addition
    addList.forEach(no => {
      const rec = mapByNo.get(String(no));
      if (!rec) { errors.push(no + ' tidak ditemukan'); return; }
      const curInv = String(rec.row[idxInvCol] || '').trim();
      if (curInv) { errors.push(no + ' sudah terikat dengan invoice ' + curInv); return; }
      const proj = String(rec.row[iProjectSales] || '');
      if (invProject && proj && invProject !== proj) { errors.push(no + ' beda proyek ('+proj+')'); return; }
      sales.getRange(rec.idx, idxInvCol+1).setValue(id);
    });

    if (errors.length) return { success: false, message: 'Validasi gagal', detail: errors };

    // Hitung ulang total dan periode dari semua baris dengan InvoiceID = id
    const afterVals = sales.getRange(2,1,lastSalesRow-1,lastSalesCol).getValues();
    let total = 0; let minDate = null; let maxDate = null;
    afterVals.forEach(r => {
      if (String(r[idxInvCol]).trim() === id) {
        const tgl = r[iTanggal] instanceof Date ? r[iTanggal] : (r[iTanggal] ? new Date(r[iTanggal]) : null);
        const ttl = parseFloat(r[iTotalSales]) || 0;
        total += ttl;
        if (tgl) {
          if (!minDate || tgl < minDate) minDate = tgl;
          if (!maxDate || tgl > maxDate) maxDate = tgl;
        }
      }
    });

    // Update invoice: total, periode; tanggal invoice tetap
    if (iTotal >= 0) inv.getRange(invRowIndex, iTotal+1).setValue(total);
    if (iPAwal >= 0) inv.getRange(invRowIndex, iPAwal+1).setValue(minDate || '');
    if (iPAkhir >= 0) inv.getRange(invRowIndex, iPAkhir+1).setValue(maxDate || '');

    // Recompute Dibayar dan Outstanding berdasarkan sheet pembayaran
    let dibayar = 0;
    if (lastPay > 1) {
      const payHeaders = pay.getRange(1,1,1,pay.getLastColumn()).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
      const idxAmt = payHeaders.indexOf('jumlahbayar');
      const pvals = pay.getRange(2,1,lastPay-1,pay.getLastColumn()).getValues();
      pvals.forEach(r => { if (String(r[0]) === id) dibayar += parseFloat(idxAmt>=0?r[idxAmt]:r[2]) || 0; });
    }
    const outstanding = Math.max(0, total - dibayar);
    if (dibayar || outstanding || dibayar === 0) {
      const idxDibayar = headersInv.indexOf('dibayar');
      const idxOut = headersInv.indexOf('outstanding');
      const idxStatus = headersInv.indexOf('status');
      if (idxDibayar >= 0) inv.getRange(invRowIndex, idxDibayar+1).setValue(dibayar);
      if (idxOut >= 0) inv.getRange(invRowIndex, idxOut+1).setValue(outstanding);
      if (idxStatus >= 0) inv.getRange(invRowIndex, idxStatus+1).setValue(dibayar <= 0 ? 'Belum' : (outstanding <= 0 ? 'Lunas' : 'Parsial'));
    }

    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}


// Ambil header invoice untuk keperluan edit (tanpa detail transaksi)
function billing_getInvoiceHeader(invoiceId) {
  billing_require('penagihan_read');
  try {
    if (invoiceId && typeof invoiceId === 'object') {
      invoiceId = invoiceId.invoiceId || '';
    }
    const idTrim = String(invoiceId || '').trim();
    const idNorm = billing_normalizeId_(idTrim);
    try { console.log('[billing_getInvoiceHeader] start', { idTrim, idNorm }); } catch(e) {}
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) {
      try { console.warn('[billing_getInvoiceHeader] empty invoice sheet'); } catch(e) {}
      return { success: false, message: 'Invoice tidak ditemukan (sheet kosong).' };
    }
    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const arr = Array.isArray(names) ? names.map(n => String(n).toLowerCase()) : [String(names).toLowerCase()];
      for (let i=0;i<headers.length;i++){ if (arr.includes(headers[i])) return i; }
      return fallback;
    };
    const iId = findIdx(['invoiceid','invoice id'], 0);
    const iTgl = findIdx(['tanggalinvoice','tanggal invoice'], 1);
    const iProj = findIdx(['proyek','project'], 2);
    const iPAwal = findIdx(['periodeawal','periode awal','start'], 3);
    const iPAkhir = findIdx(['periodeakhir','periode akhir','end'], 4);
    const iTotal = findIdx(['total'], 5);
    const iDibayar = findIdx(['dibayar','bayar'], 6);
    const iOut = findIdx(['outstanding','sisa'], 7);
    const iStatus = findIdx(['status'], 8);
    if (iId < 0) {
      try { console.error('[billing_getInvoiceHeader] Missing InvoiceID header', { headers }); } catch(e) {}
      return { success: false, message: 'Kolom InvoiceID tidak ditemukan.', debug: { headers } };
    }
    const vals = sh.getRange(2,1,lastRow-1,lastCol).getValues();
    let idxRow = vals.findIndex(r => String(r[iId] || '').trim() === idTrim);
    if (idxRow === -1) {
      // Coba dengan normalisasi dash/spasi
      idxRow = vals.findIndex(r => billing_normalizeId_(r[iId]) === idNorm);
    }
    if (idxRow === -1) {
      const sampleIds = vals.slice(0, Math.min(10, vals.length)).map(r => r[iId]);
      try { console.warn('[billing_getInvoiceHeader] not found', { idTrim, idNorm, sampleIdsCount: sampleIds.length, sampleIds }); } catch(e) {}
      return { success: false, message: 'Invoice tidak ditemukan.', debug: { idTrim, idNorm, sampleIds } };
    }
    const r = vals[idxRow];
    try { console.log('[billing_getInvoiceHeader] found at row', idxRow + 2); } catch(e) {}
    return {
      success: true,
      invoiceId: r[iId],
      tanggalInvoice: r[iTgl],
      proyek: String(r[iProj] || '').replace(/_/g,' '),
      periodeAwal: r[iPAwal],
      periodeAkhir: r[iPAkhir],
      total: r[iTotal],
      dibayar: r[iDibayar],
      outstanding: r[iOut],
      status: r[iStatus]
    };
  } catch (e) {
    try { console.error('[billing_getInvoiceHeader] exception', e); } catch(_) {}
    return { success: false, message: e.toString ? e.toString() : String(e) };
  }
}

// Update header invoice (tanggal dan periode). Proyek tidak bisa diedit.
function billing_updateInvoice(payload) {
  billing_require('penagihan_add');
  try {
    const id = String(payload && payload.invoiceId || '').trim();
    const idNorm = billing_normalizeId_(id);
    if (!id) return { success: false, message: 'InvoiceID wajib diisi.' };
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return { success: false, message: 'Invoice tidak ditemukan.' };
    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const arr = Array.isArray(names) ? names.map(n => String(n).toLowerCase()) : [String(names).toLowerCase()];
      for (let i=0; i<headers.length; i++){ if (arr.includes(headers[i])) return i; }
      return fallback;
    };
    const iId = findIdx(['invoiceid','invoice id','invoice no','invoice no.','no invoice','inv'], 0);
    const iTgl = findIdx(['tanggalinvoice','tanggal invoice','tanggal'], 1);
    const iProj = findIdx(['proyek','project'], 2);
    const iPAwal = findIdx(['periodeawal','periode awal','start'], 3);
    const iPAkhir = findIdx(['periodeakhir','periode akhir','end'], 4);
    const iPeriodeSingle = findIdx(['periode'], -1);
    const vals = sh.getRange(2,1,lastRow-1,lastCol).getValues();

    let rowIndex = -1;
    for (let i=0; i<vals.length; i++) {
      const valId = String(vals[i][iId] || '').trim();
      if (valId === id || billing_normalizeId_(valId) === idNorm) { rowIndex = i + 2; break; }
    }
    if (rowIndex === -1) return { success: false, message: 'Invoice tidak ditemukan.' };

    const rowArr = vals[rowIndex-2];
    const tgl = billing_parseDateInput(payload && payload.tanggalInvoice) || rowArr[iTgl] || new Date();
    const pAwal = billing_parseDateInput(payload && payload.periodeAwal);
    const pAkhir = billing_parseDateInput(payload && payload.periodeAkhir);

    if (iPeriodeSingle >= 0) {
      // Jika hanya ada satu kolom 'Periode', simpan sebagai string gabungan
      const fmt = (d) => (d instanceof Date) ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy') : (d || '');
      const curPeriode = String(rowArr[iPeriodeSingle] || '');
      const curAwal = curPeriode.split('-')[0] ? curPeriode.split('-')[0].trim() : '';
      const curAkhir = curPeriode.split('-')[1] ? curPeriode.split('-')[1].trim() : '';
      const newAwal = pAwal ? fmt(pAwal) : curAwal;
      const newAkhir = pAkhir ? fmt(pAkhir) : curAkhir;
      const combined = (newAwal && newAkhir) ? `${newAwal} - ${newAkhir}` : (newAwal || newAkhir);
      if (iTgl >= 0) sh.getRange(rowIndex, iTgl+1).setValue(tgl);
      sh.getRange(rowIndex, iPeriodeSingle+1).setValue(combined);
    } else {
      // Ada kolom PeriodeAwal/PeriodeAkhir
      const newAwal = pAwal || rowArr[iPAwal] || tgl;
      const newAkhir = pAkhir || rowArr[iPAkhir] || tgl;
      if (iTgl >= 0) sh.getRange(rowIndex, iTgl+1).setValue(tgl);
      if (iPAwal >= 0) sh.getRange(rowIndex, iPAwal+1).setValue(newAwal);
      if (iPAkhir >= 0) sh.getRange(rowIndex, iPAkhir+1).setValue(newAkhir);
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Debug helper: echo back the argument to inspect parameter passing
function billing_debugEcho(arg) {
  try {
    let info = {};
    info.type = typeof arg;
    if (info.type === 'object' && arg !== null) {
      info.keys = Object.keys(arg);
      info.value = arg;
      info.invoiceId = arg && arg.invoiceId;
    } else {
      info.value = arg;
    }
    info.stringValue = String((arg && arg.invoiceId) || arg || '');
    console.log('[billing_debugEcho]', info);
    return { success: true, echo: info };
  } catch (e) {
    try { console.error('[billing_debugEcho] exception', e); } catch(_) {}
    return { success: false, message: e.toString ? e.toString() : String(e) };
  }
}

// Hapus invoice: tolak jika sudah ada pembayaran; jika belum, hapus dan kosongkan InvoiceID pada transaksi terkait
function billing_deleteInvoice(invoiceId) {
  billing_require('penagihan_add');
  try {
    const id = String(invoiceId || '').trim();
    const idNorm = billing_normalizeId_(id);
    if (!id) return { success: false, message: 'InvoiceID wajib diisi.' };
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const inv = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const pay = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_PEMBAYARAN, ['InvoiceID','TanggalBayar','JumlahBayar','NoPembayaran','ProyekPembayaran','Keterangan']);
    // Cek pembayaran
    const lastPay = pay.getLastRow();
    if (lastPay > 1) {
      const ids = pay.getRange(2,1,lastPay-1,1).getValues().flat();
      if (ids.some(x => String(x) === id)) {
        return { success: false, message: 'Tidak dapat menghapus: sudah ada pembayaran.' };
      }
    }
    // Cari baris invoice
    const lastInv = inv.getLastRow();
    if (lastInv <= 1) return { success: false, message: 'Invoice tidak ditemukan.' };
    const invVals = inv.getRange(2,1,lastInv-1,1).getValues().flat();
    let idx = invVals.findIndex(x => String(x).trim() === id);
    if (idx === -1) idx = invVals.findIndex(x => billing_normalizeId_(x) === idNorm);
    if (idx === -1) return { success: false, message: 'Invoice tidak ditemukan.' };
    inv.deleteRow(idx + 2);

    // Kosongkan InvoiceID di transaksi penjualan
    const sales = ss.getSheetByName(BILLING_SHEET_SALES);
    if (sales) {
      const idxInvCol = billing_ensureColumn(sales, 'InvoiceID');
      const lastRow = sales.getLastRow();
      const lastCol = sales.getLastColumn();
      if (lastRow > 1) {
        const vals = sales.getRange(2,1,lastRow-1,lastCol).getValues();
        for (let i=0;i<vals.length;i++){
          if (String(vals[i][idxInvCol]) === id) {
            sales.getRange(i+2, idxInvCol+1).setValue('');
          }
        }
// (dipindahkan ke atas agar tersedia global)
      }
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// Versi baru: cari header invoice dengan argumen fleksibel dan semua error ditangkap (tak pernah return null)
function billing_getInvoiceHeader2(arg) {
  try {
    billing_require('penagihan_read');
    let invoiceId = '';
    try {
      if (typeof arg === 'string') {
        if (/^\s*\{/.test(arg)) { // JSON string
          const obj = JSON.parse(arg);
          invoiceId = String(obj && obj.invoiceId || '').trim();
        } else {
          invoiceId = String(arg || '').trim();
        }
      } else if (arg && typeof arg === 'object') {
        invoiceId = String(arg.invoiceId || '').trim();
      } else {
        invoiceId = String(arg || '').trim();
      }
    } catch (e) {
      invoiceId = String((arg && arg.invoiceId) || arg || '').trim();
    }
    const idTrim = invoiceId;
    const idNorm = billing_normalizeId_(idTrim);
    try { console.log('[billing_getInvoiceHeader2] start', { idTrim, idNorm }); } catch(e) {}

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = billing_ensureSheetWithHeaders(ss, BILLING_SHEET_INVOICE, ['InvoiceID','TanggalInvoice','Proyek','PeriodeAwal','PeriodeAkhir','Total','Dibayar','Outstanding','Status']);
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) {
      try { console.warn('[billing_getInvoiceHeader2] empty invoice sheet'); } catch(e) {}
      return { success: false, message: 'Invoice tidak ditemukan (sheet kosong).' };
    }
    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1,1,1,lastCol).getValues()[0].map(h => (h||'').toString().trim().toLowerCase());
    const findIdx = (names, fallback) => {
      const arr = Array.isArray(names) ? names.map(n => String(n).toLowerCase()) : [String(names).toLowerCase()];
      for (let i=0;i<headers.length;i++){ if (arr.includes(headers[i])) return i; }
      return fallback;
    };
    const iId = findIdx(['invoiceid','invoice id'], 0);
    const iTgl = findIdx(['tanggalinvoice','tanggal invoice'], 1);
    const iProj = findIdx(['proyek','project'], 2);
    const iPAwal = findIdx(['periodeawal','periode awal','start'], 3);
    const iPAkhir = findIdx(['periodeakhir','periode akhir','end'], 4);
    const iTotal = findIdx(['total'], 5);
    const iDibayar = findIdx(['dibayar','bayar'], 6);
    const iOut = findIdx(['outstanding','sisa'], 7);
    const iStatus = findIdx(['status'], 8);
    if (iId < 0) {
      try { console.error('[billing_getInvoiceHeader2] Missing InvoiceID header', { headers }); } catch(e) {}
      return { success: false, message: 'Kolom InvoiceID tidak ditemukan.', debug: { headers } };
    }
    const vals = sh.getRange(2,1,lastRow-1,lastCol).getValues();
    let idxRow = vals.findIndex(r => String(r[iId] || '').trim() === idTrim);
    if (idxRow === -1) {
      idxRow = vals.findIndex(r => billing_normalizeId_(r[iId]) === idNorm);
    }
    if (idxRow === -1) {
      const sampleIds = vals.slice(0, Math.min(10, vals.length)).map(r => r[iId]);
      try { console.warn('[billing_getInvoiceHeader2] not found', { idTrim, idNorm, sampleIdsCount: sampleIds.length, sampleIds }); } catch(e) {}
      return { success: false, message: 'Invoice tidak ditemukan.', debug: { idTrim, idNorm, sampleIds } };
    }
    const r = vals[idxRow];
    try { console.log('[billing_getInvoiceHeader2] found at row', idxRow + 2); } catch(e) {}
    return {
      success: true,
      invoiceId: r[iId],
      tanggalInvoice: r[iTgl],
      proyek: String(r[iProj] || '').replace(/_/g,' '),
      periodeAwal: r[iPAwal],
      periodeAkhir: r[iPAkhir],
      total: r[iTotal],
      dibayar: r[iDibayar],
      outstanding: r[iOut],
      status: r[iStatus]
    };
  } catch (e) {
    try { console.error('[billing_getInvoiceHeader2] exception', e); } catch(_) {}
    return { success: false, message: e.toString ? e.toString() : String(e) };
  }
}

// Follows the mapping from the Penagihan page.
function billing_exportInvoiceExcel(payload) {
  try {
    const invoiceId = String(payload && payload.invoiceId || '').trim();
    if (!invoiceId) return { success: false, message: 'InvoiceID wajib diisi.' };

    const header = billing_getInvoiceHeader2(invoiceId);
    if (!header || header.success === false) {
      return { success: false, message: (header && header.message) || 'Header invoice tidak ditemukan.' };
    }
    const details = Array.isArray(billing_getInvoiceDetail(invoiceId)) ? billing_getInvoiceDetail(invoiceId) : [];

    const tz = Session.getScriptTimeZone();
    const fmtFullDate = (d) => {
      if (d instanceof Date) return Utilities.formatDate(d, tz, 'dd MMMM yyyy');
      try {
        const dd = billing_parseDateInput(d);
        return dd ? Utilities.formatDate(dd, tz, 'dd MMMM yyyy') : (d || '');
      } catch (_) { return String(d || ''); }
    };

    const periodeStr = (() => {
      const a = header.periodeAwal, b = header.periodeAkhir;
      const fa = fmtFullDate(a), fb = fmtFullDate(b);
      return (fa && fb) ? (fa + ' - ' + fb) : (fa || fb || '');
    })();

    const namaPenerima = header.proyek || (payload && payload.namaPenerima) || '';
    const perihal = (payload && payload.perihal) || ('Tagihan Pasir ' + (header.proyek || ''));
    const logoUrl = (payload && payload.logoUrl) || 'https://drive.google.com/uc?export=view&id=1d1jbWNMHIoiEgDgufnvX07E6HSKur8du';
    const ttdUrl  = (payload && payload.ttdUrl)  || 'https://drive.google.com/uc?export=view&id=1RhLBYz2345hQJ4ZTSvLpNVaJs29VfVqo';

    let logoBlob = null, ttdBlob = null;
    try { logoBlob = UrlFetchApp.fetch(logoUrl).getBlob(); } catch (e) {}
    try { ttdBlob  = UrlFetchApp.fetch(ttdUrl ).getBlob(); } catch (e) {}

    // Dapatkan jenis pasir untuk nama file
    const groupMap = new Map();
    details.forEach(d => {
      const key = String((d && (d.jenisPasir || d.material)) || 'Lainnya');
      const vol = parseFloat(d && d.volume) || 0;
      const harga = parseFloat(d && d.harga) || 0;
      if (!groupMap.has(key)) groupMap.set(key, { material: key, volume: 0, harga: harga });
      const g = groupMap.get(key);
      g.volume += vol;
      if (!g.harga && harga) g.harga = harga;
    });
    const summaryRows = Array.from(groupMap.values()).map((g, idx) => [
      idx + 1,
      g.material,
      g.volume,
      g.harga,
      Math.round(g.volume * g.harga)
    ]);
    const matTitle = (Array.from(groupMap.keys())[0] || 'Lain-lain');
    
    // Membuat spreadsheet dan memindahkannya ke folder yang ditentukan
    const fileName = `Tagihan - ${periodeStr} ${namaPenerima} - ${matTitle}`;
    const ss = SpreadsheetApp.create(fileName);
    const folderId = '1hqB9U29anybwFt5nINAllrgDTjq83UOW';
    
    try {
      const file = DriveApp.getFileById(ss.getId());
      const destinationFolder = DriveApp.getFolderById(folderId);
      file.moveTo(destinationFolder);
    } catch (e) {
      Logger.log('Gagal memindahkan file ke folder: ' + e.message);
      // Lanjutkan tanpa memindahkan file jika terjadi kesalahan
    }

    // === SHEET1: Summary ===
    const sh1 = ss.getActiveSheet();
    sh1.setName('Summary');
    sh1.setHiddenGridlines(true); // Sembunyikan gridlines
    if (logoBlob) sh1.insertImage(logoBlob, 4, 1).setWidth(329).setHeight(156);

    sh1.getRange('A9').setValue('Kepada Yth:').setFontWeight('bold');
    sh1.getRange('A10').setValue(namaPenerima).setFontWeight('bold');

    sh1.getRange('A12').setValue('Perihal').setFontWeight('bold');
    sh1.getRange('B12').setValue(': ' + perihal);
    sh1.getRange('A13').setValue('Periode').setFontWeight('bold');
    sh1.getRange('B13').setValue(': ' + periodeStr);

    sh1.getRange('E12').setValue('No. Invoice').setFontWeight('bold');
    sh1.getRange('F12').setValue(': ' + (header.invoiceId || invoiceId));
    sh1.getRange('E13').setValue('Tanggal').setFontWeight('bold');
    sh1.getRange('F13').setValue(': ' + fmtFullDate(header.tanggalInvoice));

    const headers1 = ['NO','JENIS MATERIAL','VOL M3','HARGA /M3','TOTAL'];

    // Atur header dan data
    const headerRange1 = sh1.getRange(15, 2, 1, headers1.length);
    headerRange1
      .setValues([headers1])
      .setFontWeight('bold').setHorizontalAlignment('center')
      .setBackground('#f2f2f2');

    let totalRow1 = 16;
    if (summaryRows.length) {
      const dataRange1 = sh1.getRange(16, 2, summaryRows.length, headers1.length);
      dataRange1
        .setValues(summaryRows);

      totalRow1 = 16 + summaryRows.length;

      sh1.getRange(16, 4, summaryRows.length, 1).setNumberFormat('#,##0.0');
      sh1.getRange(16, 5, summaryRows.length, 2).setNumberFormat('_("Rp"* #,##0_);_("Rp"* (#,##0);_("Rp"* "-"_);_(@_)');
      sh1.getRange(16, 2, summaryRows.length, 1).setHorizontalAlignment('center');
    }

    // Atur baris kosong sebelum total
    const emptyRow1 = sh1.getRange(totalRow1, 2, 1, headers1.length);
    emptyRow1.setValue('');

    // Atur total
    const totalRowRange1 = sh1.getRange(totalRow1 + 1, 2, 1, headers1.length);
    totalRowRange1
      .setBackground('#f2f2f2');

    if (summaryRows.length) {
      sh1.getRange('B' + (totalRow1 + 1) + ':E' + (totalRow1 + 1)).merge().setValue('TOTAL')
        .setFontWeight('bold').setHorizontalAlignment('center');
      sh1.getRange('F' + (totalRow1 + 1))
        .setFormula('=SUM(F16:F' + totalRow1 + ')')
        .setFontWeight('bold').setNumberFormat('_("Rp"* #,##0_);_("Rp"* (#,##0);_("Rp"* "-"_);_(@_)').setHorizontalAlignment('right');
    }

    // === Terapkan Border untuk Tabel Summary ===
    const summaryTableRange = sh1.getRange(15, 2, totalRow1 - 15 + 2, headers1.length);
    
    // Terapkan border standar pada seluruh tabel
    summaryTableRange.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
    
    // Atur lebar kolom Sheet1
    sh1.setColumnWidth(1, 80);
    sh1.setColumnWidth(2, 25);
    sh1.setColumnWidth(3, 250);
    sh1.setColumnWidth(4, 80);
    sh1.setColumnWidth(5, 120);
    sh1.setColumnWidth(6, 150);

    // Info Pembayaran
    let payRow1 = totalRow1 + 4;
    sh1.getRange('A' + payRow1).setValue('Pembayaran via Transfer ke :').setFontWeight('bold');
    sh1.getRange('A' + (payRow1 + 1)).setValue('Bank').setFontWeight('bold');
    sh1.getRange('B' + (payRow1 + 1)).setValue(': BRI').setFontWeight('bold');
    sh1.getRange('A' + (payRow1 + 2)).setValue('Rekening').setFontWeight('bold');
    sh1.getRange('B' + (payRow1 + 2)).setValue(': 3022 0101 1352 506').setFontWeight('bold');
    sh1.getRange('A' + (payRow1 + 3)).setValue('Atas Nama').setFontWeight('bold');
    sh1.getRange('B' + (payRow1 + 3)).setValue(': Heri Haryanto').setFontWeight('bold');

    // Footer
    sh1.getRange('E' + payRow1).setValue('Magelang, ' + fmtFullDate(header.tanggalInvoice)).setFontWeight('bold');
    sh1.getRange('E' + (payRow1 + 1)).setValue('Hormat Kami,');
    if (ttdBlob) sh1.insertImage(ttdBlob, 5, payRow1 + 2).setWidth(80).setHeight(80);
    sh1.getRange('E' + (payRow1 + 6)).setValue('Heri Haryanto').setFontWeight('bold');

    // === SHEET2: Detail ===
    const sh2 = ss.insertSheet('Detail');
    sh2.setHiddenGridlines(true); // Sembunyikan gridlines
    if (logoBlob) sh2.insertImage(logoBlob, 8, 1).setWidth(329).setHeight(156);

    sh2.getRange('A9').setValue('Kepada Yth:').setFontWeight('bold');
    sh2.getRange('A10').setValue(namaPenerima).setFontWeight('bold');

    sh2.getRange('A12').setValue('Perihal').setFontWeight('bold');
    sh2.getRange('C12').setValue(': ' + perihal);
    sh2.getRange('A13').setValue('Periode').setFontWeight('bold');
    sh2.getRange('C13').setValue(': ' + periodeStr);

    sh2.getRange('H12').setValue('No. Invoice').setFontWeight('bold');
    sh2.getRange('I12').setValue(': ' + (header.invoiceId || invoiceId));
    sh2.getRange('H13').setValue('Tanggal').setFontWeight('bold');
    sh2.getRange('I13').setValue(': ' + fmtFullDate(header.tanggalInvoice));

    // Judul
    const titleText = (matTitle.toString()).toUpperCase() + (header.proyek ? ' - ' + header.proyek : '');
    sh2.getRange('A15').setValue(titleText);
    sh2.getRange('A15:J15').merge().setFontWeight('bold').setHorizontalAlignment('center');

    const headers2 = ['NO','TANGGAL','NAMA DRIVER','NOPOL','JAM MUAT','TUJUAN','NO NOTA','VOL (m3)','HARGA/m3','TOTAL'];

    // Atur header dan data
    const headerRange2 = sh2.getRange(16, 1, 1, headers2.length);
    headerRange2
      .setValues([headers2])
      .setFontWeight('bold').setHorizontalAlignment('center')
      .setBackground('#f2f2f2');

    const detailRows = details.map((d, idx) => [
      idx + 1,
      d && d.tanggal || '',
      d && d.namaDriver || '',
      d && d.noPol || '',
      d && d.jamMuat || '',
      d && d.tujuan || '',
      d && d.noNota || '',
      parseFloat(d && d.volume) || 0,
      parseFloat(d && d.harga) || 0,
      parseFloat(d && d.total) || 0
    ]);

    let totalRow2 = 17;
    if (detailRows.length) {
      const dataRange2 = sh2.getRange(17, 1, detailRows.length, headers2.length);
      dataRange2
        .setValues(detailRows);

      totalRow2 = 17 + detailRows.length;

      sh2.getRange(17, 8, detailRows.length, 1).setNumberFormat('#,##0.0');
      sh2.getRange(17, 9, detailRows.length, 2).setNumberFormat('_("Rp"* #,##0_);_("Rp"* (#,##0);_("Rp"* "-"_);_(@_)');
      sh2.getRange(17, 1, detailRows.length, 1).setHorizontalAlignment('center');
      sh2.getRange(17, 4, detailRows.length, 4).setHorizontalAlignment('center');
      sh2.getRange(17, 8, detailRows.length, 1).setHorizontalAlignment('center');
    }

    // Atur baris kosong sebelum total
    const emptyRow2 = sh2.getRange(totalRow2, 1, 1, headers2.length);
    emptyRow2.setValue('');

    // Atur total
    const totalRowRange2 = sh2.getRange(totalRow2 + 1, 1, 1, headers2.length);
    totalRowRange2
      .setBackground('#f2f2f2');

    sh2.getRange('A' + (totalRow2 + 1) + ':G' + (totalRow2 + 1))
      .merge().setValue('TOTAL').setFontWeight('bold').setHorizontalAlignment('center');
    sh2.getRange('H' + (totalRow2 + 1))
      .setFormula('=SUM(H17:H' + totalRow2 + ')')
      .setFontWeight('bold').setNumberFormat('#,##0.0').setHorizontalAlignment('center');
    sh2.getRange('J' + (totalRow2 + 1))
      .setFormula('=SUM(J17:J' + totalRow2 + ')')
      .setFontWeight('bold').setNumberFormat('_("Rp"* #,##0_);_("Rp"* (#,##0);_("Rp"* "-"_);_(@_)').setHorizontalAlignment('right');

    // === Terapkan Border untuk Tabel Detail ===
    const detailTableRange = sh2.getRange(16, 1, totalRow2 - 16 + 2, headers2.length);
    
    // Terapkan border standar pada seluruh tabel
    detailTableRange.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
    
    // Atur lebar kolom Sheet2
    sh2.setColumnWidth(1, 30);
    sh2.setColumnWidth(2, 100);
    sh2.setColumnWidth(3, 150);
    sh2.setColumnWidth(4, 100);
    sh2.setColumnWidth(5, 80);
    sh2.setColumnWidth(6, 150);
    sh2.setColumnWidth(7, 120);
    sh2.setColumnWidth(8, 90);
    sh2.setColumnWidth(9, 110);
    sh2.setColumnWidth(10, 130);

    // Info pembayaran
    let payRow2 = totalRow2 + 4;
    sh2.getRange('A' + payRow2).setValue('Pembayaran via Transfer ke :').setFontWeight('bold');
    sh2.getRange('A' + (payRow2 + 1)).setValue('Bank').setFontWeight('bold');
    sh2.getRange('C' + (payRow2 + 1)).setValue(': BRI').setFontWeight('bold');
    sh2.getRange('A' + (payRow2 + 2)).setValue('Rekening').setFontWeight('bold');
    sh2.getRange('C' + (payRow2 + 2)).setValue(': 3022 0101 1352 506').setFontWeight('bold');
    sh2.getRange('A' + (payRow2 + 3)).setValue('Atas Nama').setFontWeight('bold');
    sh2.getRange('C' + (payRow2 + 3)).setValue(': Heri Haryanto').setFontWeight('bold');

    // Footer
    sh2.getRange('I' + payRow2).setValue('Magelang, ' + fmtFullDate(header.tanggalInvoice)).setFontWeight('bold');
    sh2.getRange('I' + (payRow2 + 1)).setValue('Hormat Kami,');
    if (ttdBlob) sh2.insertImage(ttdBlob, 9, payRow2 + 2).setWidth(80).setHeight(80);
    sh2.getRange('I' + (payRow2 + 6)).setValue('Heri Haryanto').setFontWeight('bold');

    SpreadsheetApp.flush();
    return { success: true, spreadsheetUrl: ss.getUrl() };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}
