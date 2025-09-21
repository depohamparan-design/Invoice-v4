/**
 * Backend untuk Restan
 */

function restan_getInitialData(startISO, endISO) {
  const session = getActiveUserSession();
  try {
    const hasRestanRead = isAuthorized(session.role, 'restan_read');
    const hasPembelianRead = isAuthorized(session.role, 'pembelian_read');
    const hasPenjualanRead = isAuthorized(session.role, 'penjualan_read');
    Logger.log('[restan_getInitialData] role=%s, restan_read=%s, pembelian_read=%s, penjualan_read=%s, start=%s, end=%s', String(session.role), hasRestanRead, hasPembelianRead, hasPenjualanRead, startISO, endISO);
    if (!(hasRestanRead || hasPembelianRead || hasPenjualanRead)) {
      Logger.log('[restan_getInitialData] access denied');
      return { success: false, message: 'Akses ditolak. Anda tidak memiliki izin untuk melihat data restan.' };
    }
  } catch (e) {
    Logger.log('[restan_getInitialData] permission check error: %s', e && e.toString());
  }
  try {
    Logger.log('[restan_getInitialData] SPREADSHEET_ID=%s', typeof SPREADSHEET_ID !== 'undefined' ? SPREADSHEET_ID : '(undefined)');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Restan_Adjustments');
    Logger.log('[restan_getInitialData] Restan_Adjustments exists=%s', !!sh);
    // Coba cache cepat berdasarkan last timestamp baris terakhir
    let lastTsIso = null;
    if (sh && sh.getLastRow() > 1) {
      const ts = sh.getRange(sh.getLastRow(), 1).getValue();
      if (ts && ts instanceof Date) lastTsIso = ts.toISOString();
    }
    try {
      const _cache = CacheService.getScriptCache();
      const _cb = _cache.get('restan_cb') || '0';
      const _key = 'restan:v1:' + (startISO || '') + ':' + (endISO || '') + ':' + (lastTsIso || '0') + ':' + _cb;
      const _hit = _cache.get(_key);
      if (_hit) { Logger.log('[restan_getInitialData] HIT cache %s', _key); return JSON.parse(_hit); }
    } catch (e) { Logger.log('[restan_getInitialData] cache read error: %s', e && e.toString()); }
    const movements = [];
    if (sh && sh.getLastRow() > 1) {
      const lastCol = sh.getLastColumn();
      const lastRow = sh.getLastRow();
      Logger.log('[restan_getInitialData] sheet size rows=%s cols=%s', lastRow, lastCol);
      const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
      values.forEach(row => {
        // Cek apakah format lengkap (Arah di kolom 5)
        const arah = (row[4] || '').toString().toUpperCase();
        if (arah === 'IN' || arah === 'OUT') {
          movements.push({
            timestamp: row[0] || null,
            tanggal: row[1] || null,
            ref: row[2] || '',
            sumber: row[3] || '',
            arah: arah,
            jenisPasir: row[5] || '',
            supplier: row[6] || '',
            volume: parseFloat(row[7]) || 0,
            catatan: row[8] || '',
            user: row[9] || ''
          });
        } else {
          // Legacy ringkas: [Tanggal, Jenis, Volume, Keterangan]
          const jenis = (row[1] || '').toString();
          const vol = parseFloat(row[2]) || 0;
          if (jenis && vol) {
            movements.push({
              timestamp: null,
              tanggal: row[0] || null,
              ref: '',
              sumber: 'Manual',
              arah: 'OUT',
              jenisPasir: jenis,
              supplier: '',
              volume: vol,
              catatan: row[3] || '',
              user: ''
            });
          }
        }
      });
    }

    // Filter by date range if provided
    let filtered = movements;
    if (startISO || endISO) {
      const start = startISO ? new Date(startISO) : null;
      const end = endISO ? new Date(endISO) : null;
      if (end) end.setHours(23,59,59,999);
      filtered = movements.filter(mv => {
        const dt = mv.tanggal ? new Date(mv.tanggal) : null;
        if (!dt) return false;
        if (start && dt < start) return false;
        if (end && dt > end) return false;
        return true;
      });
      Logger.log('[restan_getInitialData] movements total=%s filtered=%s', movements.length, filtered.length);
    }

    // Fungsi normalisasi jenis pasir: hanya 2 jenis (Kering/Kombor)
    const canonJenis = (s) => {
      const t = (s || '').toString().toLowerCase();
      if (t.includes('kering')) return 'Pasir Kering';
      if (t.includes('kombor')) return 'Pasir Kombor';
      return null; // selain dua jenis diabaikan dari ringkasan
    };

    // Hitung ringkasan
    const summaryByJenis = {};
    let totalIn = 0, totalOut = 0;
    filtered.forEach(mv => {
      const jenis = canonJenis(mv.jenisPasir);
      if (!jenis) return;
      if (!summaryByJenis[jenis]) summaryByJenis[jenis] = { in: 0, out: 0, net: 0 };
      if (mv.arah === 'IN') { summaryByJenis[jenis].in += mv.volume; totalIn += mv.volume; }
      else { summaryByJenis[jenis].out += mv.volume; totalOut += mv.volume; }
      summaryByJenis[jenis].net = summaryByJenis[jenis].in - summaryByJenis[jenis].out;
    });
    const totalNet = totalIn - totalOut;

    // Kumpulan jenis untuk pilihan form (gabungkan dari konfigurasi harga)
    let jenisOptions = [];
    try {
      const hb = purchase_getHargaBeliData();
      const hd = purchase_getHargaDOData();
      const set = new Set([].concat(hb.map(x => x.jenisPasir || ''), hd.map(x => x.jenisPasir || '')));
      jenisOptions = Array.from(set).filter(Boolean).sort();
    } catch (e) {}

    // Urutkan movements terbaru di atas
    const sortedMovements = filtered.sort((a, b) => {
      const da = a.tanggal ? new Date(a.tanggal).getTime() : 0;
      const db = b.tanggal ? new Date(b.tanggal).getTime() : 0;
      return db - da;
    });

    // Sanitize movements to plain JSON (avoid Date objects in response)
    const safeMovements = sortedMovements.map(m => ({
      ts: m.timestamp ? new Date(m.timestamp).toISOString() : null,
      tanggal: m.tanggal ? new Date(m.tanggal).toISOString() : null,
      ref: m.ref || '',
      sumber: m.sumber || '',
      arah: m.arah || '',
      jenisPasir: (function(){ const c = canonJenis(m.jenisPasir); return c || (m.jenisPasir || ''); })(),
      supplier: m.supplier || '',
      volume: parseFloat(m.volume) || 0,
      catatan: m.catatan || '',
      user: m.user || ''
    }));
    Logger.log('[restan_getInitialData] summary: IN=%s OUT=%s NET=%s, jenisCount=%s, movementsReturned=%s', totalIn, totalOut, totalNet, Object.keys(summaryByJenis).length, safeMovements.length);
    const canUpdate = isAuthorized(session.role, 'restan_update');
    const payload = {
      success: true,
      summary: { totalIn, totalOut, totalNet, byJenis: summaryByJenis },
      movements: safeMovements,
      jenisOptions: ['Pasir Kering','Pasir Kombor'],
      latestTs: lastTsIso,
      permissions: { update: !!canUpdate }
    };
    try {
      const _cache = CacheService.getScriptCache();
      const _cb = _cache.get('restan_cb') || '0';
      const _key = 'restan:v1:' + (startISO || '') + ':' + (endISO || '') + ':' + (lastTsIso || '0') + ':' + _cb;
      _cache.put(_key, JSON.stringify(payload), 120);
    } catch (e) { Logger.log('[restan_getInitialData] cache write error: %s', e && e.toString()); }
    return payload;
  } catch (e) {
    Logger.log('[restan_getInitialData] ERROR: %s\n%s', e && e.toString(), e && e.stack);
    return { success: false, message: e.toString() };
  }
}

/**
 * Hapus penyesuaian restan dengan membuat reversal (IN<->OUT) berdasarkan timestamp baris.
 * Tidak menghapus baris lama untuk menjaga audit trail.
 */
function restan_deleteAdjustment(tsISO) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'restan_update')) {
    return { success: false, message: 'Akses ditolak. Tidak memiliki izin mengubah restan.' };
  }
  try {
    if (!tsISO) throw new Error('Parameter tidak valid');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Restan_Adjustments');
    if (!sh) throw new Error('Sheet Restan_Adjustments tidak ditemukan');
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) throw new Error('Data kosong');
    const values = sh.getRange(2, 1, lastRow - 1, Math.max(10, sh.getLastColumn())).getValues();
    const targetTime = new Date(tsISO).getTime();
    let found = null;
    for (let i = 0; i < values.length; i++) {
      const ts = values[i][0];
      if (ts && (ts instanceof Date) && ts.getTime() === targetTime) { found = values[i]; break; }
    }
    if (!found) throw new Error('Baris penyesuaian tidak ditemukan');
    const sumber = String(found[3] || '');
    if (sumber.indexOf('Penyesuaian') === -1) throw new Error('Hanya penyesuaian manual yang dapat dihapus');
    const arah = String(found[4] || '').toUpperCase() === 'IN' ? 'OUT' : 'IN';
    const jenis = found[5] || '';
    const supplier = found[6] || '';
    const volume = parseFloat(found[7]) || 0;
    const catatan = 'Reversal penghapusan penyesuaian ' + tsISO;
    purchase_logRestanMovement({
      tanggal: new Date(),
      noNota: '',
      sumber: 'Penyesuaian (Reversal)',
      arah: arah,
      jenisPasir: jenis,
      supplier: supplier,
      volume: volume,
      catatan: catatan
    });
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Edit penyesuaian: lakukan reversal atas entri lama (berdasar timestamp), lalu simpan penyesuaian baru.
 */
function restan_editAdjustment(oldTsISO, adjustment) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'restan_update')) {
    return { success: false, message: 'Akses ditolak. Tidak memiliki izin mengubah restan.' };
  }
  try {
    const rev = restan_deleteAdjustment(oldTsISO);
    if (!(rev && rev.success)) return rev;
    // simpan penyesuaian baru
    return restan_saveAdjustment(adjustment);
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Edit penyesuaian secara permanen (hard edit) tanpa membuat reversal.
 * Mencari baris berdasarkan Timestamp dan memperbarui kolom terkait.
 */
function restan_hardEditAdjustment(oldTsISO, adjustment) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'restan_update')) {
    return { success: false, message: 'Akses ditolak. Tidak memiliki izin mengubah restan.' };
  }
  try {
    if (!oldTsISO) throw new Error('Parameter timestamp tidak valid');
    const arah = (adjustment.arah || 'OUT').toString().toUpperCase();
    const vol = parseFloat(adjustment.volume);
    if (!(arah === 'IN' || arah === 'OUT')) throw new Error('Arah harus IN/OUT');
    if (!(isFinite(vol) && vol > 0)) throw new Error('Volume harus > 0');

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Restan_Adjustments');
    if (!sh) throw new Error('Sheet Restan_Adjustments tidak ditemukan');
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) throw new Error('Data kosong');
    const values = sh.getRange(2, 1, lastRow - 1, Math.max(10, sh.getLastColumn())).getValues();
    const targetTime = new Date(oldTsISO).getTime();
    let rowIdx = -1;
    for (let i = 0; i < values.length; i++) {
      const ts = values[i][0];
      if (ts && (ts instanceof Date) && ts.getTime() === targetTime) { rowIdx = i + 2; break; }
    }
    if (rowIdx === -1) throw new Error('Baris penyesuaian tidak ditemukan');

    // Hanya perbolehkan edit baris Penyesuaian manual
    const sumberCell = sh.getRange(rowIdx, 4).getValue();
    if (String(sumberCell).toLowerCase().indexOf('penyesuaian') === -1) {
      throw new Error('Hanya penyesuaian manual yang dapat diedit');
    }

    // Update kolom: Tanggal(2), Ref(3), Sumber(4), Arah(5), Jenis(6), Supplier(7), Volume(8), Catatan(9), User(10)
    const tanggal = adjustment.tanggal ? new Date(adjustment.tanggal) : new Date();
    const catatan = adjustment.catatan || '';
    const jenisPasir = adjustment.jenisPasir || '';
    const userName = (typeof getActiveUserSession === 'function' && getActiveUserSession() && getActiveUserSession().fullName) ? getActiveUserSession().fullName : '';
    sh.getRange(rowIdx, 2).setValue(tanggal);
    sh.getRange(rowIdx, 3).setValue(''); // Ref kosong untuk penyesuaian manual
    sh.getRange(rowIdx, 4).setValue('Penyesuaian');
    sh.getRange(rowIdx, 5).setValue(arah);
    sh.getRange(rowIdx, 6).setValue(jenisPasir);
    // Supplier biarkan apa adanya (kolom 7) agar tidak merusak data lain; bisa diisi kosong jika perlu
    sh.getRange(rowIdx, 8).setValue(vol);
    sh.getRange(rowIdx, 9).setValue(catatan);
    if (userName) sh.getRange(rowIdx, 10).setValue(userName);

    // Invalidate cache restan
    try { const _c = CacheService.getScriptCache(); _c.put('restan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Hapus permanen satu baris penyesuaian berdasarkan Timestamp (kolom pertama).
 * Tidak menulis reversal. Gunakan dengan hati-hati (audit trail hilang untuk baris ini).
 */
function restan_hardDeleteAdjustment(tsISO) {
  const session = getActiveUserSession();
  if (!isAuthorized(session.role, 'restan_update')) {
    return { success: false, message: 'Akses ditolak. Tidak memiliki izin menghapus restan.' };
  }
  try {
    if (!tsISO) throw new Error('Parameter tidak valid');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName('Restan_Adjustments');
    if (!sh) throw new Error('Sheet Restan_Adjustments tidak ditemukan');
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) throw new Error('Data kosong');
    const values = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
    const target = new Date(tsISO).getTime();
    let rowIdx = -1;
    for (let i = 0; i < values.length; i++) {
      const ts = values[i][0];
      if (ts && ts instanceof Date && ts.getTime() === target) { rowIdx = i + 2; break; }
    }
    if (rowIdx === -1) throw new Error('Baris tidak ditemukan');
    sh.deleteRow(rowIdx);
    try { const _c = CacheService.getScriptCache(); _c.put('restan_cb', String(Date.now()), 21600); } catch (e) {}
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function restan_saveAdjustment(adjustment) {
  const session = getActiveUserSession();
  try {
    const canUpdate = isAuthorized(session.role, 'restan_update');
    Logger.log('[restan_saveAdjustment] role=%s, canUpdate=%s, payload=%s', String(session.role), canUpdate, JSON.stringify(adjustment));
    if (!canUpdate) {
      return { success: false, message: 'Akses ditolak. Anda tidak memiliki izin untuk mengubah restan (membutuhkan "restan_update").' };
    }
  } catch (e) { Logger.log('[restan_saveAdjustment] permission check error: %s', e && e.toString()); }
  try {
    const arah = (adjustment.arah || 'OUT').toString().toUpperCase();
    const vol = parseFloat(adjustment.volume);
    if (!(arah === 'IN' || arah === 'OUT')) throw new Error('Arah harus IN/OUT');
    if (!(isFinite(vol) && vol > 0)) throw new Error('Volume harus > 0');

    // Gunakan logger terpusat
    const payload = {
      tanggal: adjustment.tanggal ? new Date(adjustment.tanggal) : new Date(),
      noNota: adjustment.ref || '',
      sumber: 'Penyesuaian',
      arah: arah,
      jenisPasir: adjustment.jenisPasir || '',
      supplier: '',
      volume: vol,
      catatan: adjustment.catatan || 'Penyesuaian manual'
    };
    Logger.log('[restan_saveAdjustment] append payload=%s', JSON.stringify(payload));
    purchase_logRestanMovement(payload);
    try { const _c = CacheService.getScriptCache(); _c.put('restan_cb', String(Date.now()), 21600); } catch (e) {}

    return { success: true };
  } catch (e) {
    Logger.log('[restan_saveAdjustment] ERROR: %s\n%s', e && e.toString(), e && e.stack);
    return { success: false, message: e.toString() };
  }
}
