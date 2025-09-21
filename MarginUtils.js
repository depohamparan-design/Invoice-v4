/**
 * Utilities for resolving margin per unit using history with effective dates.
 * Provides shared helpers for Penjualan and LabaRugi flows.
 */

const MARGIN_HISTORY_CACHE_KEY = 'margin_history_cfg_v1';
const MARGIN_LEGACY_CACHE_KEY = 'margin_legacy_cfg_v1';

function margin_clearCache() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache) {
      cache.remove(MARGIN_HISTORY_CACHE_KEY);
      cache.remove(MARGIN_LEGACY_CACHE_KEY);
      cache.remove('lr_margin_cfg_v2');
      cache.remove('lr_margin_cfg');
    }
  } catch (err) {
    console.error('Margin cache clear error: ' + err);
  }
}

function margin_normalizeProjectKey(project) {
  return (project || '').toString().trim().toLowerCase();
}

function margin_resolveProjectKey(project) {
  const key = margin_normalizeProjectKey(project);
  if (!key) return '__global__';
  if (key === 'default' || key === '*' || key === 'semua' || key === 'all') return '__global__';
  return key;
}

function margin_prettifyProjectName(name) {
  if (!name) return '-';
  return String(name).replace(/_/g, ' ').replace(/\s+/g, ' ').trim();
}

function margin_normalizeSandType(name) {
  const raw = (name || '').toString().trim();
  if (!raw) return '';
  const lower = raw.toLowerCase();
  if (lower.includes('kering')) return 'Pasir Kering';
  if (lower.includes('kombor')) return 'Pasir Kombor';
  if (lower.includes('cuci')) return 'Pasir Cuci';
  try {
    return raw.toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
  } catch (err) {
    return raw;
  }
}

function margin_coerceNumber(value) {
  if (value === null || value === undefined) return null;
  if (typeof value === 'number') {
    return isFinite(value) ? value : null;
  }
  const text = value.toString().trim();
  if (!text) return null;
  let cleaned = text.replace(/[^0-9,.-]/g, '');
  if (!cleaned) return null;
  const isNegative = cleaned.startsWith('-');
  cleaned = cleaned.replace(/-/g, '');
  const lastComma = cleaned.lastIndexOf(',');
  const lastDot = cleaned.lastIndexOf('.');
  if (lastComma > -1 && lastDot > -1) {
    if (lastComma > lastDot) {
      cleaned = cleaned.replace('.', '').replace(',', '.');
    } else {
      cleaned = cleaned.replace(',', '');
    }
  } else if (lastComma > -1) {
    cleaned = cleaned.replace(',', '.');
  }
  if (isNegative && cleaned[0] !== '-') cleaned = '-' + cleaned;
  const num = parseFloat(cleaned);
  return isNaN(num) ? null : num;
}

function margin_coerceDateValue(value) {
  if (value instanceof Date && !isNaN(value.valueOf())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }
  if (typeof value === 'number' && isFinite(value)) {
    const d = new Date(value);
    if (!isNaN(d.valueOf())) return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }
  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (!trimmed) return null;
    const d = new Date(trimmed);
    if (!isNaN(d.valueOf())) return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }
  return null;
}

function margin_loadHistoryConfig() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache) {
      const cached = cache.get(MARGIN_HISTORY_CACHE_KEY);
      if (cached) {
        try { return JSON.parse(cached); } catch (err) {}
      }
    }
  } catch (err) {}

  const cfg = { byProject: {}, projectLabels: {}, raw: [] };
  try {
    const sheetName = (typeof SHEET_MARGIN_HISTORY !== 'undefined') ? SHEET_MARGIN_HISTORY : 'Margin_Proyek_History';
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return cfg;
    }
    const values = sheet.getDataRange().getValues();
    if (!values || values.length < 2) {
      return cfg;
    }
    const headers = values[0].map(h => String(h || '').trim().toLowerCase());
    const idxProject = headers.findIndex(h => h === 'project' || h === 'proyek' || h === 'projek');
    const idxJenis = headers.findIndex(h => h === 'jenis' || h === 'produk' || h === 'material' || h === 'jenis pasir');
    const idxStart = headers.findIndex(h => h === 'tanggal efektif' || h === 'tanggalmulai' || h === 'mulai' || h === 'tanggal');
    const idxMargin = headers.findIndex(h => h === 'margin' || h === 'margin (rp)' || h === 'nilai' || h === 'value');
    if (idxProject === -1 || idxJenis === -1 || idxStart === -1 || idxMargin === -1) {
      return cfg;
    }
    values.slice(1).forEach(row => {
      const projectLabel = String(row[idxProject] || '').trim();
      const jenisRaw = String(row[idxJenis] || '').trim();
      const startDate = margin_coerceDateValue(row[idxStart]);
      const marginValue = margin_coerceNumber(row[idxMargin]);
      if (!projectLabel || !jenisRaw || !startDate) return;
      if (marginValue === null) return;
      const projectKeyRaw = margin_resolveProjectKey(projectLabel);
      const jenisLabel = jenisRaw === '*' ? '*' : margin_normalizeSandType(jenisRaw);
      const jenisKey = jenisLabel === '*' ? '*' : jenisLabel.toLowerCase();
      const projectKey = projectKeyRaw || '__global__';
      if (!cfg.byProject[projectKey]) cfg.byProject[projectKey] = {};
      cfg.projectLabels[projectKey] = projectLabel;
      if (!cfg.byProject[projectKey][jenisKey]) cfg.byProject[projectKey][jenisKey] = [];
      const item = {
        projectKey: projectKey,
        projectLabel: projectLabel,
        jenisKey: jenisKey,
        jenisLabel: jenisLabel === '*' ? '*' : jenisLabel,
        startTimestamp: startDate.getTime(),
        margin: Math.round(marginValue)
      };
      cfg.byProject[projectKey][jenisKey].push(item);
      cfg.raw.push(item);
    });
    Object.keys(cfg.byProject).forEach(pk => {
      const jenisMap = cfg.byProject[pk];
      Object.keys(jenisMap).forEach(jk => {
        jenisMap[jk].sort((a, b) => b.startTimestamp - a.startTimestamp);
      });
    });
  } catch (err) {
    console.error('Margin history config error: ' + err);
  }
  try {
    const cache = CacheService.getScriptCache();
    if (cache) cache.put(MARGIN_HISTORY_CACHE_KEY, JSON.stringify(cfg), 300);
  } catch (err) {}
  return cfg;
}

function margin_loadLegacyConfig() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache) {
      const cached = cache.get(MARGIN_LEGACY_CACHE_KEY);
      if (cached) {
        try { return JSON.parse(cached); } catch (err) {}
      }
    }
  } catch (err) {}

  const cfg = { byProject: {}, projectLabels: {} };
  try {
    const sheetName = (typeof SHEET_MARGIN_LABARUGI !== 'undefined') ? SHEET_MARGIN_LABARUGI : 'Margin_Proyek';
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return cfg;
    }
    const values = sheet.getDataRange().getValues();
    if (!values || values.length < 2) {
      return cfg;
    }
    const headers = values[0].map(h => String(h || '').trim().toLowerCase());
    const idxProject = headers.findIndex(h => h === 'project' || h === 'proyek');
    const idxJenis = headers.findIndex(h => h === 'jenis' || h === 'jenispasir' || h === 'jenis pasir' || h === 'produk' || h === 'item');
    const idxMargin = headers.findIndex(h => h === 'margin' || h === 'marginprofit' || h === 'margin rp' || h === 'margin_rp' || h === 'nilai' || h === 'value');
    if (idxProject === -1 || idxJenis === -1 || idxMargin === -1) {
      return cfg;
    }
    values.slice(1).forEach(row => {
      const projectLabel = String(row[idxProject] || '').trim();
      const jenisRaw = String(row[idxJenis] || '').trim();
      const marginValue = margin_coerceNumber(row[idxMargin]);
      if (!projectLabel || !jenisRaw) return;
      if (marginValue === null) return;
      const projectKey = margin_resolveProjectKey(projectLabel);
      const jenisLabel = jenisRaw === '*' ? '*' : margin_normalizeSandType(jenisRaw);
      const jenisKey = jenisLabel === '*' ? '*' : jenisLabel.toLowerCase();
      if (!cfg.byProject[projectKey]) cfg.byProject[projectKey] = { jenis: {} };
      cfg.projectLabels[projectKey] = projectLabel;
      cfg.byProject[projectKey].jenis[jenisKey] = Math.round(marginValue);
    });
  } catch (err) {
    console.error('Margin legacy config error: ' + err);
  }
  try {
    const cache = CacheService.getScriptCache();
    if (cache) cache.put(MARGIN_LEGACY_CACHE_KEY, JSON.stringify(cfg), 300);
  } catch (err) {}
  return cfg;
}

function margin_lookupHistoryValue(cfg, projectKey, jenisKey, timestamp) {
  if (!cfg || !cfg.byProject) return null;
  const ts = typeof timestamp === 'number' ? timestamp : null;
  if (ts === null) return null;
  const projectCandidates = [];
  if (projectKey && cfg.byProject[projectKey]) projectCandidates.push(projectKey);
  if (projectKey !== '__global__' && cfg.byProject['__global__']) projectCandidates.push('__global__');
  if (!projectKey && cfg.byProject['__global__']) projectCandidates.push('__global__');
  if (!projectCandidates.length && cfg.byProject['__global__']) projectCandidates.push('__global__');

  const jenisCandidates = [];
  if (jenisKey && jenisKey !== '*') jenisCandidates.push(jenisKey);
  jenisCandidates.push('*');

  for (let i = 0; i < projectCandidates.length; i++) {
    const pk = projectCandidates[i];
    const jenisMap = cfg.byProject[pk];
    if (!jenisMap) continue;
    for (let j = 0; j < jenisCandidates.length; j++) {
      const jk = jenisCandidates[j];
      const bucket = jenisMap[jk];
      if (!bucket || !bucket.length) continue;
      for (let k = 0; k < bucket.length; k++) {
        const item = bucket[k];
        if (ts >= item.startTimestamp) return item.margin;
      }
      const last = bucket[bucket.length - 1];
      if (last) return last.margin;
    }
  }
  return null;
}

function margin_lookupLegacyValue(cfg, projectKey, jenisKey) {
  if (!cfg || !cfg.byProject) return null;

  function pick(entry) {
    if (!entry || !entry.jenis) return null;
    if (jenisKey && Object.prototype.hasOwnProperty.call(entry.jenis, jenisKey)) {
      return entry.jenis[jenisKey];
    }
    if (Object.prototype.hasOwnProperty.call(entry.jenis, '*')) {
      return entry.jenis['*'];
    }
    return null;
  }

  let value = null;
  if (projectKey && cfg.byProject[projectKey]) {
    value = pick(cfg.byProject[projectKey]);
  }
  if (value === null && projectKey !== '__global__' && cfg.byProject['__global__']) {
    value = pick(cfg.byProject['__global__']);
  }
  return value;
}

function margin_createResolver(options) {
  const historyCfg = margin_loadHistoryConfig();
  const legacyCfg = margin_loadLegacyConfig();
  const defaultPerUnit = options && typeof options.defaultPerUnit === 'number' && isFinite(options.defaultPerUnit) ? options.defaultPerUnit : 0;

  function lookupPerUnit(project, jenis, tanggal) {
    const projectKey = margin_resolveProjectKey(project);
    const jenisLabel = jenis === '*' ? '*' : margin_normalizeSandType(jenis);
    const jenisKey = jenisLabel === '*' ? '*' : (jenisLabel ? jenisLabel.toLowerCase() : '');
    const dateObj = margin_coerceDateValue(tanggal);
    const ts = dateObj ? dateObj.getTime() : null;

    let value = null;
    if (ts !== null) {
      value = margin_lookupHistoryValue(historyCfg, projectKey, jenisKey, ts);
      if (value === null && jenisKey) {
        value = margin_lookupHistoryValue(historyCfg, projectKey, '*', ts);
      }
    }
    if (value === null) {
      value = margin_lookupLegacyValue(legacyCfg, projectKey, jenisKey);
      if (value === null && jenisKey) value = margin_lookupLegacyValue(legacyCfg, projectKey, '*');
    }
    if (value === null) value = defaultPerUnit;
    if (typeof value === 'number' && isFinite(value)) return Math.round(value);
    return defaultPerUnit;
  }

  function computeSnapshot(project, jenis, tanggal, volume) {
    const perUnit = lookupPerUnit(project, jenis, tanggal);
    const vol = parseFloat(volume);
    const safeVolume = isNaN(vol) ? 0 : vol;
    const total = Math.round(perUnit * safeVolume);
    return { perUnit: perUnit, total: total };
  }

  return {
    lookupPerUnit: lookupPerUnit,
    computeSnapshot: computeSnapshot,
    historyConfig: historyCfg,
    legacyConfig: legacyCfg
  };
}


