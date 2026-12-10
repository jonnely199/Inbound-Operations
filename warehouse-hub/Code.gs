/**
 * UNIFIED WAREHOUSE OPERATIONS HUB - BACKEND (SHOPEE ACCOUNT) - OPTIMIZED
 * Combines:
 * 1. Inbound Operations (ASN/SKU Dashboard + Date-Filtered Bot Support)
 * 2. Staff Headcount (SCANNING Raw Data)
 * 3. MT Forecast (MTI Update)
 * 4. PO Forecast (Raw Data)
 * 5. Pallet Monitoring (Inbound)
 * 6. Total Orders (Fresh ASN SKU, MT ASN SKU, MTI Productivity, Putaway Accuracy)
 * 7. SeaTalk Bot (@Inbound Update) + Operations Fresh & MTI + Putaway + Staff Headcount
 *
 * Key Performance Optimizations:
 * - Multi-chunk ScriptCache support for Inbound, Staff Headcount, MTI, Pallet, and Total Orders
 * - Instant initial payload helper (getInitialDashboardBundle) for fast first-paint rendering
 * - Memoized sheet lookups and cached header-row detection in MTI
 * - Faster row filtering and reduced redundant sheet reads
 */

// ============================================================================
// CACHE & PERFORMANCE HELPERS
// ============================================================================
const HUB_CACHE_CHUNK_SIZE = 82000;
const HUB_CACHE_MAX_CHUNKS = 24;
const HUB_DEFAULT_TTL = 300;

function hub_writeChunkedCache_(prefix, obj, ttlSeconds) {
  try {
    const cache = CacheService.getScriptCache();
    hub_clearChunkedCache_(prefix);
    const json = JSON.stringify(obj);
    if (!json) return;
    const chunks = [];
    for (let i = 0; i < json.length; i += HUB_CACHE_CHUNK_SIZE) {
      chunks.push(json.substring(i, i + HUB_CACHE_CHUNK_SIZE));
    }
    if (chunks.length > HUB_CACHE_MAX_CHUNKS) return;
    const ttl = ttlSeconds || HUB_DEFAULT_TTL;
    const entries = {};
    for (let i = 0; i < chunks.length; i++) {
      entries[prefix + '_p_' + i] = chunks[i];
    }
    entries[prefix + '_manifest'] = String(chunks.length);
    cache.putAll(entries, ttl);
  } catch (e) {
    Logger.log('Cache Write Warning (' + prefix + '): ' + e.message);
  }
}

function hub_readChunkedCache_(prefix) {
  try {
    const cache = CacheService.getScriptCache();
    const manifest = cache.get(prefix + '_manifest');
    if (!manifest) return null;
    const count = Number(manifest);
    if (!count || count < 1 || count > HUB_CACHE_MAX_CHUNKS) return null;
    const keys = [];
    for (let i = 0; i < count; i++) {
      keys.push(prefix + '_p_' + i);
    }
    const map = cache.getAll(keys);
    let json = '';
    for (let i = 0; i < count; i++) {
      const part = map[prefix + '_p_' + i];
      if (part === undefined || part === null) return null;
      json += part;
    }
    return JSON.parse(json);
  } catch (e) {
    hub_clearChunkedCache_(prefix);
    return null;
  }
}

function hub_clearChunkedCache_(prefix) {
  try {
    const cache = CacheService.getScriptCache();
    const manifest = cache.get(prefix + '_manifest');
    const keys = [prefix + '_manifest'];
    if (manifest) {
      const count = Number(manifest);
      for (let i = 0; i < count && i <= HUB_CACHE_MAX_CHUNKS; i++) {
        keys.push(prefix + '_p_' + i);
      }
    }
    cache.removeAll(keys);
  } catch (e) {
    // Ignore cache clear issues
  }
}

// Memoized spreadsheet opener within single execution
const HUB_SS_MEMO = {};
function hub_openSpreadsheet_(id) {
  if (!HUB_SS_MEMO[id]) {
    HUB_SS_MEMO[id] = SpreadsheetApp.openById(id);
  }
  return HUB_SS_MEMO[id];
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Warehouse Operations Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Single entry-point for fast initial load: returns Inbound Operations right away
 * and optionally warms/returns other modules if needed.
 */
function getInitialDashboardBundle(forceRefresh) {
  return {
    inbound: getInboundDashboardData(Boolean(forceRefresh))
  };
}

// ============================================================================
// SHARED DATE & TABLE HELPERS FOR TOTAL ORDERS MODULE
// ============================================================================
function hub_toIsoDate_(raw, tz) {
  if (raw === null || raw === undefined || raw === '') return '';
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, tz, 'yyyy-MM-dd');
  }
  const s = String(raw).trim();
  if (!s) return '';
  const iso = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (iso) {
    return iso[1] + '-' + String(iso[2]).padStart(2, '0') + '-' + String(iso[3]).padStart(2, '0');
  }
  const mdy = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (mdy) {
    return mdy[3] + '-' + String(mdy[1]).padStart(2, '0') + '-' + String(mdy[2]).padStart(2, '0');
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  }
  return '';
}

function hub_buildYmdMeta_(isoDate) {
  if (!isoDate || isoDate.length < 10) {
    return { dateIso: '', year: '', month: '', day: '' };
  }
  return {
    dateIso: isoDate,
    year: isoDate.slice(0, 4),
    month: isoDate.slice(0, 7),
    day: isoDate.slice(8, 10)
  };
}

function hub_collectYmdOptions_(isoList) {
  const yearSet = new Set();
  const monthSet = new Set();
  const dateSet = new Set();
  (isoList || []).forEach(iso => {
    if (!iso || iso.length < 10) return;
    dateSet.add(iso);
    monthSet.add(iso.slice(0, 7));
    yearSet.add(iso.slice(0, 4));
  });
  return {
    years: Array.from(yearSet).sort((a, b) => b.localeCompare(a)),
    months: Array.from(monthSet).sort((a, b) => b.localeCompare(a)),
    dates: Array.from(dateSet).sort((a, b) => b.localeCompare(a))
  };
}

function inb_findDateHeaderIdx_(headers, preferredHeader) {
  const candidates = [];
  if (preferredHeader) candidates.push(inb_norm_(preferredHeader));
  candidates.push('actual arrival time', 'received time', 'putaway time', 'arrival time', 'date', 'timestamp', 'completed time');
  for (let i = 0; i < candidates.length; i++) {
    const idx = headers.indexOf(candidates[i]);
    if (idx >= 0) return idx;
  }
  return -1;
}

// ============================================================================
// MODULE 1: INBOUND OPERATIONS (ASN/SKU Dashboard)
// ============================================================================
const INBOUND_SPREADSHEET_ID = '16hbhKt0bxEAw3aqy5wycyaSHBJ_XABRaeuoNCLiSkOk';
const FRESH_GID = 523794460, MT_GID = 183483542, MT_PROD_GID = 1876845956, PUTAWAY_GID = 1982100066;
const INBOUND_CACHE_PREFIX = 'inbound_ops_dashboard_v5';
const INBOUND_CACHE_TTL = 300;

function inb_loadRawSheets_() {
  const ss = hub_openSpreadsheet_(INBOUND_SPREADSHEET_ID);
  const sheets = ss.getSheets();
  const byGid = new Map();
  sheets.forEach(s => byGid.set(s.getSheetId(), s));

  const getByGidOrThrow = (gid, label) => {
    const s = byGid.get(gid);
    if (!s) throw new Error(label + ' tab not found. Check GID ' + gid);
    return s;
  };

  const freshSheet = getByGidOrThrow(FRESH_GID, 'Fresh Items');
  const mtSheet = getByGidOrThrow(MT_GID, 'MT Items');
  const mtProdSheet = getByGidOrThrow(MT_PROD_GID, 'Productivity MT');
  const putawaySheet = getByGidOrThrow(PUTAWAY_GID, 'Putaway Productivity');
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Manila';

  return {
    tz: tz,
    fv: inb_read_(freshSheet),
    mv: inb_read_(mtSheet),
    mpv: inb_read_(mtProdSheet),
    pv: inb_read_(putawaySheet)
  };
}

function getInboundDashboardData(forceRefresh) {
  if (forceRefresh !== true) {
    const cached = hub_readChunkedCache_(INBOUND_CACHE_PREFIX);
    if (cached) return cached;
  } else {
    hub_clearChunkedCache_(INBOUND_CACHE_PREFIX);
  }

  const raw = inb_loadRawSheets_();
  const tz = raw.tz;
  const result = {
    fresh: inb_asnSummary_(raw.fv, 'Fresh Items', tz),
    mt: inb_asnSummary_(raw.mv, 'MT Items', tz),
    freshProductivity: inb_productivity_(raw.fv, 'Received by', 'Received Quantity', 'Fresh Items', tz),
    mtProductivity: inb_productivity_(raw.mpv, 'Operator', 'Quantity', 'Productivity MT', tz),
    putawayProductivity: inb_putawayProductivity_(raw.pv, tz),
    refreshedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
  };

  hub_writeChunkedCache_(INBOUND_CACHE_PREFIX, result, INBOUND_CACHE_TTL);
  return result;
}

// Date-filtered Inbound Operations helper for SeaTalk Bot (@Inbound Update Operations [Fresh/MTI] [Date])
function getInboundOperationsByDate_(targetDateIso) {
  const cacheKey = 'inbound_by_date_v1_' + targetDateIso;
  const cached = hub_readChunkedCache_(cacheKey);
  if (cached) return cached;

  const raw = inb_loadRawSheets_();
  const tz = raw.tz;

  const filterRowsByDate = (rows, dateColCandidates) => {
    if (!rows || rows.length <= 1) return rows || [];
    const headers = rows[0].map(inb_norm_);
    let dateIdx = -1;
    for (let k = 0; k < dateColCandidates.length; k++) {
      const idx = headers.indexOf(inb_norm_(dateColCandidates[k]));
      if (idx >= 0) { dateIdx = idx; break; }
    }
    if (dateIdx < 0) return [rows[0]];
    const out = [rows[0]];
    for (let i = 1; i < rows.length; i++) {
      const dStr = bot_normalizeDateStr_(rows[i][dateIdx], tz);
      if (dStr === targetDateIso) out.push(rows[i]);
    }
    return out;
  };

  const fvFiltered = filterRowsByDate(raw.fv, ['Actual Arrival Time', 'Arrival Time', 'Date', 'Received Time']);
  const mvFiltered = filterRowsByDate(raw.mv, ['Actual Arrival Time', 'Arrival Time', 'Date', 'Received Time']);
  const mpvFiltered = filterRowsByDate(raw.mpv, ['Date', 'Timestamp', 'Completed Time', 'Actual Arrival Time', 'Arrival Time']);
  const pvFiltered = filterRowsByDate(raw.pv, ['Date', 'Putaway Time', 'Completed Time', 'Timestamp', 'Actual Arrival Time']);

  const result = {
    fresh: inb_asnSummary_(fvFiltered, 'Fresh Items', tz),
    mt: inb_asnSummary_(mvFiltered, 'MT Items', tz),
    freshProductivity: inb_productivity_(fvFiltered, 'Received by', 'Received Quantity', 'Fresh Items', tz),
    mtProductivity: inb_productivity_(mpvFiltered, 'Operator', 'Quantity', 'Productivity MT', tz),
    putawayProductivity: inb_putawayProductivity_(pvFiltered, tz),
    refreshedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
  };

  hub_writeChunkedCache_(cacheKey, result, 120);
  return result;
}

function inb_read_(s) {
  const r = s.getLastRow(), c = s.getLastColumn();
  return r && c ? s.getRange(1, 1, r, c).getValues() : [];
}

function inb_norm_(x) {
  return String(x == null ? '' : x).trim().toLowerCase().replace(/\s+/g, ' ');
}

function inb_headers_(v, names, label) {
  if (!v.length) throw new Error(label + ' tab is empty.');
  const h = v[0].map(inb_norm_), m = {};
  names.forEach(n => {
    m[n] = h.indexOf(inb_norm_(n));
    if (m[n] < 0) throw new Error('Missing header "' + n + '" in ' + label + '.');
  });
  return m;
}

function inb_num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  if (v === '' || v == null) return 0;
  const n = Number(String(v).replace(/,/g, '').trim());
  return isFinite(n) ? n : 0;
}

function inb_dateOnly_(v, tz) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, tz, 'MMM dd, yyyy');
  if (v === null || v === '') return '';
  const s = String(v).trim();
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    const d = new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    return Utilities.formatDate(d, tz, 'MMM dd, yyyy');
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'MMM dd, yyyy');
}

function inb_asnSummary_(v, label, tz) {
  if (!v || v.length <= 1) {
    return { records: [], statusCounts: {}, totals: { asnCount: 0, expected: 0, received: 0, putaway: 0 } };
  }
  const names = ['ASN ID', 'Expected Quantity', 'Received Quantity', 'Putaway Quantity', 'ASN Status', 'Actual Arrival Time'];
  const m = inb_headers_(v, names, label), groups = new Map();
  const expIdx = m['Expected Quantity'], recIdx = m['Received Quantity'], putIdx = m['Putaway Quantity'];
  const stIdx = m['ASN Status'], arrIdx = m['Actual Arrival Time'], idIdx = m['ASN ID'];

  for (let i = 1; i < v.length; i++) {
    const r = v[i], id = String(r[idIdx] || '').trim();
    if (!id) continue;
    let x = groups.get(id);
    if (!x) {
      x = { asn: id, expected: 0, received: 0, putaway: 0, statuses: {}, arrivalDate: '' };
      groups.set(id, x);
    }
    x.expected += inb_num_(r[expIdx]);
    x.received += inb_num_(r[recIdx]);
    x.putaway += inb_num_(r[putIdx]);
    const st = String(r[stIdx] || '').trim();
    if (st) x.statuses[st] = (x.statuses[st] || 0) + 1;
    if (!x.arrivalDate) x.arrivalDate = inb_dateOnly_(r[arrIdx], tz);
  }

  let totExp = 0, totRec = 0, totPut = 0;
  const statusCounts = {};
  const records = [];

  groups.forEach(x => {
    const status = Object.keys(x.statuses).sort((a, b) => x.statuses[b] - x.statuses[a])[0] || '—';
    const pct = x.expected > 0 ? (x.putaway / x.expected) * 100 : 0;
    totExp += x.expected;
    totRec += x.received;
    totPut += x.putaway;
    const bucket = inb_bucket_(status);
    if (bucket) statusCounts[bucket] = (statusCounts[bucket] || 0) + 1;
    records.push({
      asn: x.asn,
      arrivalDate: x.arrivalDate,
      expected: x.expected,
      received: x.received,
      putaway: x.putaway,
      status: status,
      percentage: pct
    });
  });

  records.sort((a, b) => b.percentage - a.percentage || b.putaway - a.putaway || a.asn.localeCompare(b.asn));
  return {
    records: records,
    statusCounts: statusCounts,
    totals: { asnCount: records.length, expected: totExp, received: totRec, putaway: totPut }
  };
}

function inb_bucket_(s) {
  const x = String(s || '').toLowerCase();
  if (x.startsWith('pending')) return 'Pending';
  if (x.startsWith('arrived')) return 'Arrived';
  if (x.startsWith('arriving')) return 'Arriving';
  if (x.startsWith('scanning') || x.startsWith('scan')) return 'Scanning';
  if (x.startsWith('putting') || x.startsWith('putaway')) return 'Putting';
  if (x.startsWith('done') || x.startsWith('complete')) return 'Done';
  if (x.startsWith('reject')) return 'Rejected';
  if (x.startsWith('checking')) return 'Checking';
  return s;
}

function inb_productivity_(v, operatorHeader, qtyHeader, label, tz, preferredDateHeader) {
  if (!v || v.length <= 1) return { records: [], total: 0 };
  const m = inb_headers_(v, [operatorHeader, qtyHeader], label);
  const hNorm = v[0].map(inb_norm_);
  const dateColIdx = inb_findDateHeaderIdx_(hNorm, preferredDateHeader);
  const opIdx = m[operatorHeader], qtyIdx = m[qtyHeader];
  const t = new Map();

  for (let i = 1; i < v.length; i++) {
    const r = v[i], op = String(r[opIdx] || '').trim();
    if (!op) continue;
    const isoDate = (tz && dateColIdx >= 0) ? hub_toIsoDate_(r[dateColIdx], tz) : '';
    const key = op + '||' + isoDate;
    let entry = t.get(key);
    if (!entry) {
      const ymd = hub_buildYmdMeta_(isoDate);
      entry = {
        operator: op,
        prod: 0,
        dateIso: ymd.dateIso,
        year: ymd.year,
        month: ymd.month
      };
      t.set(key, entry);
    }
    entry.prod += inb_num_(r[qtyIdx]);
  }

  let total = 0;
  const records = Array.from(t.values());
  records.forEach(item => { total += item.prod; });
  records.sort((a, b) => b.prod - a.prod || a.operator.localeCompare(b.operator));
  return { records: records, total: total };
}

function inb_isTrue_(v) { return v === true || String(v).trim().toLowerCase() === 'true'; }
function inb_isFalse_(v) { return v === false || String(v).trim().toLowerCase() === 'false'; }

function inb_putawayProductivity_(v, tz, preferredDateHeader) {
  if (!v || v.length <= 1) return { records: [], totalTrue: 0, totalFalse: 0 };
  const allowedTaskTypes = new Set(['move transfer inbound', 'po inbound']);
  const m = inb_headers_(v, ['Task Type', 'Operator', 'Remarks'], 'Putaway Productivity');
  const hNorm = v[0].map(inb_norm_);
  const dateColIdx = inb_findDateHeaderIdx_(hNorm, preferredDateHeader);
  const ttIdx = m['Task Type'], opIdx = m['Operator'], remIdx = m['Remarks'];
  const t = new Map();

  for (let i = 1; i < v.length; i++) {
    const r = v[i], taskType = inb_norm_(r[ttIdx]);
    if (!allowedTaskTypes.has(taskType)) continue;
    const op = String(r[opIdx] || '').trim();
    if (!op) continue;
    const isoDate = (tz && dateColIdx >= 0) ? hub_toIsoDate_(r[dateColIdx], tz) : '';
    const key = op + '||' + isoDate;
    let x = t.get(key);
    if (!x) {
      const ymd = hub_buildYmdMeta_(isoDate);
      x = {
        operator: op,
        trueCount: 0,
        falseCount: 0,
        dateIso: ymd.dateIso,
        year: ymd.year,
        month: ymd.month
      };
      t.set(key, x);
    }
    if (inb_isTrue_(r[remIdx])) x.trueCount++;
    else if (inb_isFalse_(r[remIdx])) x.falseCount++;
  }

  let totalTrue = 0, totalFalse = 0;
  const records = Array.from(t.values());
  records.forEach(item => {
    totalTrue += item.trueCount;
    totalFalse += item.falseCount;
  });
  records.sort((a, b) => b.trueCount - a.trueCount || a.operator.localeCompare(b.operator));
  return {
    records: records,
    totalTrue: totalTrue,
    totalFalse: totalFalse
  };
}

// ============================================================================
// MODULE 2: STAFF HEADCOUNT (SCANNING Raw Data)
// ============================================================================
function getStaffHeadcountData() {
  const sheetId = '1OgghOhlurT81ebT3gZ7MrL-aQpJTjxiisz3ER5YZE8U';
  const order = ['Inbound', 'Return Inbound', 'Inventory', 'Move Transfer', 'Outbound', 'Others'];
  try {
    const ss = SpreadsheetApp.openById(sheetId);
    const sheet = ss.getSheetByName('SCANNING Raw Data') || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { order: order, records: [] };

    const headers = data[0].map(h => String(h || '').trim());
    const staffNameIdx = headers.indexOf('Staff Name');
    const teamIdx = headers.indexOf('Reporting Team');
    const typeIdx = headers.indexOf('Attendance Type');
    const dateIdx = headers.indexOf('Date Scanned');

    if (staffNameIdx < 0 || teamIdx < 0 || typeIdx < 0 || dateIdx < 0) {
      return { error: 'Missing required headers (Staff Name, Reporting Team, Attendance Type, Date Scanned).' };
    }

    const timeZone = ss.getSpreadsheetTimeZone() || 'Asia/Manila';
    const grouped = {};

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const staffName = row[staffNameIdx] ? String(row[staffNameIdx]).replace(/\s+/g, ' ').trim() : '';
      const rawTeam = row[teamIdx] ? String(row[teamIdx]).trim() : '';
      const attType = row[typeIdx] ? String(row[typeIdx]).trim().toUpperCase() : '';
      const rawDate = row[dateIdx];

      if (!staffName || !rawDate || (attType !== 'SCAN_IN' && attType !== 'SCAN_OUT')) continue;

      const dateStr = bot_normalizeDateStr_(rawDate, timeZone);
      if (!dateStr || dateStr.length < 10) continue;
      const monthStr = dateStr.substring(0, 7);

      const team = order.includes(rawTeam) ? rawTeam : 'Others';
      if (!grouped[dateStr]) grouped[dateStr] = {};
      if (!grouped[dateStr][team]) grouped[dateStr][team] = { in: new Set(), out: new Set() };

      if (attType === 'SCAN_IN') grouped[dateStr][team].in.add(staffName);
      else if (attType === 'SCAN_OUT') grouped[dateStr][team].out.add(staffName);
    }

    const records = [];
    Object.keys(grouped).sort((a, b) => b.localeCompare(a)).forEach(dateStr => {
      const monthStr = dateStr.substring(0, 7);
      order.forEach(teamName => {
        if (grouped[dateStr][teamName]) {
          records.push({
            date: dateStr,
            month: monthStr,
            team: teamName,
            inNames: Array.from(grouped[dateStr][teamName].in),
            outNames: Array.from(grouped[dateStr][teamName].out)
          });
        }
      });
    });

    return { order: order, records: records };
  } catch (error) {
    return { error: error.message };
  }
}

// ============================================================================
// MODULE 3: MT FORECAST (MTI Update)
// ============================================================================
const MTI_SPREADSHEET_ID = '1tR9SH6sZQzVaakj7ffkfeD4uPPZwM-G2pL0-NTKA_SU';
const MTI_SHEET_NAME = 'Sheet1';
const MTI_CACHE_PREFIX = 'mti_forecast_v3';
const MTI_CACHE_TTL = 240;

function mt_findHeaderRow_(values) {
  const limit = Math.min(values.length, 30);
  for (let i = 0; i < limit; i++) {
    const rowLower = values[i].map(c => String(c || '').replace(/\s+/g, ' ').trim().toLowerCase());
    const hasSku = rowLower.includes('mt sku id');
    const hasDate = rowLower.includes('booking date') || rowLower.includes('date') || rowLower.includes('idate');
    if (hasSku && hasDate) {
      return i;
    }
  }
  return -1;
}

function getMtiData(forceRefresh) {
  if (forceRefresh !== true) {
    const cached = hub_readChunkedCache_(MTI_CACHE_PREFIX);
    if (cached) return cached;
  } else {
    hub_clearChunkedCache_(MTI_CACHE_PREFIX);
  }

  const ss = hub_openSpreadsheet_(MTI_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MTI_SHEET_NAME) || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    return { rows: [], colMap: {}, lastUpdated: new Date().toLocaleString() };
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headerRowIdx = mt_findHeaderRow_(values);
  if (headerRowIdx === -1) {
    throw new Error('Could not find header row containing "Booking Date" (or "Date") and "mt sku id".');
  }

  const headers = values[headerRowIdx].map(h => String(h || '').replace(/\s+/g, ' ').trim());
  const lowerHeaders = headers.map(h => h.toLowerCase());
  const findCol = (candidates) => {
    for (let i = 0; i < candidates.length; i++) {
      const idx = lowerHeaders.indexOf(String(candidates[i]).toLowerCase());
      if (idx >= 0) return idx;
    }
    return -1;
  };

  const colIdx = {
    bookingDate: findCol(['Booking Date', 'Date', 'IDate']),
    skuId: findCol(['mt sku id']),
    skuName: findCol(['sku name']),
    qty: findCol(['Expected QTY', 'QTY']),
    shopId: findCol(['shopid']),
    shopName: findCol(['shop_name']),
    supplierId: findCol(['Supplier ID']),
    supplierName: findCol(['Supplier Name']),
    whsId: findCol(['WHS ID']),
    adis: findCol(['ADIS']),
    ado: findCol(['ADO']),
    localCb: findCol(['Local/CB']),
    type: findCol(['Type']),
    cbm: headers.findIndex(h => h.toLowerCase().includes('cbm')),
    actualArrivedDate: findCol(['Actual Arrived Date']),
    qtyReceived: findCol(['QTY Received'])
  };

  const rows = [];
  for (let r = headerRowIdx + 1; r < values.length; r++) {
    const row = values[r];
    const skuId = colIdx.skuId >= 0 ? String(row[colIdx.skuId] || '').trim() : '';
    const skuName = colIdx.skuName >= 0 ? String(row[colIdx.skuName] || '').trim() : '';
    if (!skuId && !skuName) continue;

    const bookingDateVal = colIdx.bookingDate >= 0 ? String(row[colIdx.bookingDate] || '').trim() : '';
    const actualArrivedVal = colIdx.actualArrivedDate >= 0 ? String(row[colIdx.actualArrivedDate] || '').trim() : '';
    const qtyRaw = colIdx.qty >= 0 ? String(row[colIdx.qty] || '0').replace(/,/g, '').trim() : '0';
    const qtyRecRaw = colIdx.qtyReceived >= 0 ? String(row[colIdx.qtyReceived] || '0').replace(/,/g, '').trim() : '0';
    const cbmRaw = colIdx.cbm >= 0 ? String(row[colIdx.cbm] || '0').replace(/,/g, '').trim() : '0';
    const expectedQty = parseFloat(qtyRaw) || 0;
    const receivedQty = parseFloat(qtyRecRaw) || 0;
    const expVsRecPct = expectedQty > 0 ? (receivedQty / expectedQty) * 100 : 0;

    rows.push({
      sheetRow: r + 1,
      Booking_Date: bookingDateVal,
      IDate: bookingDateVal,
      Actual_Arrived_Date: actualArrivedVal,
      mt_sku_id: skuId,
      sku_name: skuName,
      QTY: expectedQty,
      QTY_Received: receivedQty,
      Exp_Rec_Pct: Number(expVsRecPct.toFixed(2)),
      shopid: colIdx.shopId >= 0 ? String(row[colIdx.shopId] || '').trim() : '',
      shop_name: colIdx.shopName >= 0 ? String(row[colIdx.shopName] || '').trim() : '',
      Supplier_ID: colIdx.supplierId >= 0 ? String(row[colIdx.supplierId] || '').trim() : '',
      Supplier_Name: colIdx.supplierName >= 0 ? String(row[colIdx.supplierName] || '').trim() : '',
      WHS_ID: colIdx.whsId >= 0 ? String(row[colIdx.whsId] || '').trim() : '',
      ADIS: colIdx.adis >= 0 ? String(row[colIdx.adis] || '').trim() : '',
      ADO: colIdx.ado >= 0 ? String(row[colIdx.ado] || '').trim() : '',
      Local_CB: colIdx.localCb >= 0 ? String(row[colIdx.localCb] || '').trim() : '',
      Type: colIdx.type >= 0 ? String(row[colIdx.type] || '').trim() : '',
      Est_CBM: parseFloat(cbmRaw) || 0
    });
  }

  const payload = { rows: rows, colMap: colIdx, lastUpdated: new Date().toLocaleString() };
  hub_writeChunkedCache_(MTI_CACHE_PREFIX, payload, MTI_CACHE_TTL);
  return payload;
}

function updatePlannerField(sheetRow, fieldName, newValue) {
  const ss = hub_openSpreadsheet_(MTI_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MTI_SHEET_NAME) || ss.getSheets()[0];
  const lastCol = sheet.getLastColumn();
  const scanRows = Math.min(sheet.getLastRow(), 30);
  const values = sheet.getRange(1, 1, scanRows, lastCol).getDisplayValues();
  const headerRowIdx = mt_findHeaderRow_(values);
  if (headerRowIdx === -1) throw new Error('Header row not found.');

  const headers = values[headerRowIdx].map(h => String(h || '').replace(/\s+/g, ' ').trim().toLowerCase());
  const candidates = [String(fieldName || '').toLowerCase()];
  if (candidates[0] === 'idate') candidates.unshift('booking date');
  if (candidates[0] === 'qty') candidates.unshift('expected qty');

  let targetCol = -1;
  for (let i = 0; i < candidates.length; i++) {
    targetCol = headers.indexOf(candidates[i]);
    if (targetCol >= 0) break;
  }
  if (targetCol === -1) throw new Error('Column not found: ' + fieldName);

  sheet.getRange(sheetRow, targetCol + 1).setValue(newValue);
  hub_clearChunkedCache_(MTI_CACHE_PREFIX);
  return { success: true };
}

// ============================================================================
// MODULE 4: PO FORECAST (Raw Data)
// ============================================================================
const PO_SPREADSHEET_ID = '1qP5dypyQaPw0kwGvveaETrWAF3PbjfMD_UrfX9Irbj8';
const PO_SHEET_NAME = 'Raw Data';
const PO_CACHE_TTL_SECONDS = 300;
const PO_CACHE_PREFIX = 'warehouse_forecast_v4';

function getPoForecastData(forceRefresh) {
  if (forceRefresh !== true) {
    const cached = hub_readChunkedCache_(PO_CACHE_PREFIX);
    if (cached) return cached;
  } else {
    hub_clearChunkedCache_(PO_CACHE_PREFIX);
  }

  const ss = hub_openSpreadsheet_(PO_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(PO_SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + PO_SHEET_NAME + '" was not found.');

  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Manila';
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    const empty = {
      warehouses: [],
      months: [],
      records: [],
      generatedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
    };
    hub_writeChunkedCache_(PO_CACHE_PREFIX, empty, PO_CACHE_TTL_SECONDS);
    return empty;
  }

  const values = sheet.getRange(1, 1, lastRow, 9).getValues();
  const expectedHeaders = ['whs_id', 'expected_delivery_date', 'actual_arrival_date', 'asn_inbound_id', 'order_no', 'inbound_type', 'sku_size', 'total_expected_qty', 'total_expected_cbm'];
  const headers = values[0].map(h => String(h).trim());
  const idx = {};
  expectedHeaders.forEach(name => {
    idx[name] = headers.indexOf(name);
    if (idx[name] === -1) throw new Error('Missing column header: "' + name + '". Check row 1 of the Raw Data sheet.');
  });

  const warehouseSet = new Set(), monthSet = new Set(), records = [];
  const whIdx = idx.whs_id, expDateIdx = idx.expected_delivery_date, asnIdx = idx.asn_inbound_id;
  const ordIdx = idx.order_no, typeIdx = idx.inbound_type, sizeIdx = idx.sku_size;
  const qtyIdx = idx.total_expected_qty, cbmIdx = idx.total_expected_cbm;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const warehouse = String(row[whIdx] || '').trim();
    if (!warehouse) continue;
    const expectedDate = po_parseDate_(row[expDateIdx], tz);
    if (!expectedDate) continue;

    records.push({
      warehouse: warehouse,
      expectedDate: expectedDate,
      asn: String(row[asnIdx] || '').trim(),
      order: String(row[ordIdx] || '').trim(),
      type: String(row[typeIdx] || '').trim().toUpperCase(),
      skuSize: String(row[sizeIdx] || '').trim(),
      qty: po_toNum_(row[qtyIdx]),
      cbm: po_toNum_(row[cbmIdx])
    });
    warehouseSet.add(warehouse);
    monthSet.add(expectedDate.slice(0, 7));
  }

  const result = {
    warehouses: Array.from(warehouseSet).sort(),
    months: Array.from(monthSet).sort((a, b) => b.localeCompare(a)),
    records: records,
    generatedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
  };

  hub_writeChunkedCache_(PO_CACHE_PREFIX, result, PO_CACHE_TTL_SECONDS);
  return result;
}

function po_toNum_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : 0;
  if (value === '' || value === null || value === undefined) return 0;
  const n = Number(String(value).replace(/,/g, '').trim());
  return isFinite(n) ? n : 0;
}

function po_parseDate_(value, tz) {
  if (value === '' || value === null || value === undefined) return '';
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  if (typeof value === 'string' && value.trim()) {
    const s = value.trim();
    const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return m[1] + '-' + String(m[2]).padStart(2, '0') + '-' + String(m[3]).padStart(2, '0');
    const d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  }
  return '';
}

// ============================================================================
// MODULE 5: PALLET MONITORING (INBOUND)
// ============================================================================
const PALLET_SPREADSHEET_ID = '1J1hJ0Qlpz92qMD1Crscr24XyrfZv0nB0H5zzRdidODk';
const PALLET_SHEET_NAME = 'Pallet Monitoring';
const PALLET_CACHE_PREFIX = 'pallet_monitoring_v2';
const PALLET_CACHE_TTL = 240;

function getPalletData(forceRefresh) {
  if (forceRefresh !== true) {
    const cached = hub_readChunkedCache_(PALLET_CACHE_PREFIX);
    if (cached) return cached;
  } else {
    hub_clearChunkedCache_(PALLET_CACHE_PREFIX);
  }

  const ss = hub_openSpreadsheet_(PALLET_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(PALLET_SHEET_NAME);
  if (!sheet) {
    throw new Error('Sheet "' + PALLET_SHEET_NAME + '" not found.');
  }

  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Manila';
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) {
    const empty = { records: [], lastUpdated: Utilities.formatDate(new Date(), tz, 'MMM dd, yyyy hh:mm:ss a') };
    hub_writeChunkedCache_(PALLET_CACHE_PREFIX, empty, PALLET_CACHE_TTL);
    return empty;
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h).trim());
  const idx = {
    ref: headers.indexOf('Ref #'),
    originWh: headers.indexOf('Origin WH'),
    truckType: headers.indexOf('Truck Type'),
    plate: headers.indexOf('Plate #'),
    shippingId: headers.indexOf('Shipping ID'),
    asn: headers.indexOf('ASN'),
    arrivalDate: headers.indexOf('Date of Arrival'),
    status: headers.indexOf('Status'),
    palletCount: headers.indexOf('Pallet Count'),
    asnQty: headers.indexOf('ASN QTY'),
    remarks: headers.indexOf('Pallet Remarks')
  };

  const records = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(cell => cell === '' || cell === null)) continue;

    const rawWh = idx.originWh >= 0 ? String(row[idx.originWh] || '').trim() : '';
    const originWh = rawWh || 'Unassigned';
    const rawPallets = idx.palletCount >= 0 ? row[idx.palletCount] : 0;
    const palletCount = Number(String(rawPallets).replace(/,/g, '')) || 0;
    const rawRemarks = idx.remarks >= 0 ? String(row[idx.remarks] || '').trim() : '';

    let monthKey = 'UNDATED';
    let monthLabel = 'Undated';
    let formattedDate = '';
    if (idx.arrivalDate >= 0 && row[idx.arrivalDate] !== '' && row[idx.arrivalDate] !== null) {
      const cellVal = row[idx.arrivalDate];
      let parsedDate = null;
      if (cellVal instanceof Date && !isNaN(cellVal.getTime())) {
        parsedDate = cellVal;
      } else {
        const tryDate = new Date(String(cellVal).trim());
        if (!isNaN(tryDate.getTime())) {
          parsedDate = tryDate;
        }
      }
      if (parsedDate) {
        monthKey = Utilities.formatDate(parsedDate, tz, 'yyyy-MM');
        monthLabel = Utilities.formatDate(parsedDate, tz, 'MMMM yyyy');
        formattedDate = Utilities.formatDate(parsedDate, tz, 'MMM dd, yyyy');
      } else {
        formattedDate = String(cellVal).trim();
      }
    }

    records.push({
      ref: idx.ref >= 0 ? String(row[idx.ref] || '').trim() : '',
      originWh: originWh,
      truckType: idx.truckType >= 0 ? String(row[idx.truckType] || '').trim() : '',
      plate: idx.plate >= 0 ? String(row[idx.plate] || '').trim() : '',
      shippingId: idx.shippingId >= 0 ? String(row[idx.shippingId] || '').trim() : '',
      asn: idx.asn >= 0 ? String(row[idx.asn] || '').trim() : '',
      dateOfArrival: formattedDate,
      monthKey: monthKey,
      monthLabel: monthLabel,
      status: idx.status >= 0 ? String(row[idx.status] || '').trim() : '',
      palletCount: palletCount,
      asnQty: idx.asnQty >= 0 ? Number(String(row[idx.asnQty] || 0).replace(/,/g, '')) || 0 : 0,
      remarks: rawRemarks
    });
  }

  const payload = {
    records: records,
    lastUpdated: Utilities.formatDate(new Date(), tz, 'MMM dd, yyyy hh:mm:ss a')
  };
  hub_writeChunkedCache_(PALLET_CACHE_PREFIX, payload, PALLET_CACHE_TTL);
  return payload;
}

// ============================================================================
// MODULE 6: TOTAL ORDERS (Fresh ASN SKU, MT ASN SKU, MTI Productivity, Putaway Accuracy)
// ============================================================================
const TOTAL_ORDERS_SPREADSHEET_ID = '1J1hJ0Qlpz92qMD1Crscr24XyrfZv0nB0H5zzRdidODk';
const TO_FRESH_SHEET_NAME = 'Fresh ASN SKU (RAW)';
const TO_MT_SHEET_NAME = 'MT ASN SKU (RAW)';
const TO_MTI_PROD_SHEET_NAME = 'MTI Productivity (RAW)';
const TO_PUTAWAY_SHEET_NAME = 'Putaway Accuracy';
const TO_CACHE_PREFIX = 'total_orders_hub_v2';
const TO_CACHE_TTL = 300;

function to_findHeaderIdx_(headersNorm, candidates) {
  for (let i = 0; i < candidates.length; i++) {
    const idx = headersNorm.indexOf(inb_norm_(candidates[i]));
    if (idx >= 0) return idx;
  }
  return -1;
}

function to_readRawSheet_(ss, sheetName, dateHeaderName, tz) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Sheet "' + sheetName + '" not found.');
  }
  const values = inb_read_(sheet);
  if (!values.length) {
    return { sheetName: sheetName, headers: [], rows: [] };
  }
  const rawHeaders = values[0].map(h => String(h == null ? '' : h).replace(/\s+/g, ' ').trim());
  const normHeaders = rawHeaders.map(inb_norm_);
  const dateColIdx = to_findHeaderIdx_(normHeaders, [dateHeaderName, 'Actual Arrival Time', 'Received Time', 'Putaway Time', 'Date']);
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r.every(cell => cell === '' || cell === null || cell === undefined)) continue;
    const rawDateVal = dateColIdx >= 0 ? r[dateColIdx] : '';
    const dateIso = hub_toIsoDate_(rawDateVal, tz);
    const ymd = hub_buildYmdMeta_(dateIso);
    const cells = rawHeaders.map((h, cIdx) => {
      const val = r[cIdx];
      if (val instanceof Date && !isNaN(val.getTime())) {
        return Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
      }
      return val == null ? '' : String(val);
    });
    rows.push({
      rowNumber: i + 1,
      dateIso: ymd.dateIso,
      year: ymd.year,
      month: ymd.month,
      cells: cells
    });
  }

  return {
    sheetName: sheetName,
    dateHeader: dateHeaderName,
    headers: rawHeaders,
    rows: rows
  };
}

function getTotalOrdersData(forceRefresh) {
  if (forceRefresh !== true) {
    const cached = hub_readChunkedCache_(TO_CACHE_PREFIX);
    if (cached) return cached;
  } else {
    hub_clearChunkedCache_(TO_CACHE_PREFIX);
  }

  const ss = hub_openSpreadsheet_(TOTAL_ORDERS_SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Manila';

  const freshRaw = to_readRawSheet_(ss, TO_FRESH_SHEET_NAME, 'Actual Arrival Time', tz);
  const mtRaw = to_readRawSheet_(ss, TO_MT_SHEET_NAME, 'Actual Arrival Time', tz);
  const mtiProdRaw = to_readRawSheet_(ss, TO_MTI_PROD_SHEET_NAME, 'Received Time', tz);
  const putawayRaw = to_readRawSheet_(ss, TO_PUTAWAY_SHEET_NAME, 'Putaway Time', tz);

  const freshSheetValues = [freshRaw.headers].concat(freshRaw.rows.map(r => r.cells));
  const mtSheetValues = [mtRaw.headers].concat(mtRaw.rows.map(r => r.cells));
  const mtiProdValues = [mtiProdRaw.headers].concat(mtiProdRaw.rows.map(r => r.cells));
  const putawayValues = [putawayRaw.headers].concat(putawayRaw.rows.map(r => r.cells));

  const freshSummary = inb_asnSummary_(freshSheetValues, TO_FRESH_SHEET_NAME, tz);
  const mtSummary = inb_asnSummary_(mtSheetValues, TO_MT_SHEET_NAME, tz);
  const mtiProductivity = inb_productivity_(mtiProdValues, 'Operator', 'Quantity', TO_MTI_PROD_SHEET_NAME, tz, 'Received Time');
  const putawaySummary = inb_putawayProductivity_(putawayValues, tz, 'Putaway Time');

  const freshDateMap = new Map();
  const freshAsnColIdx = freshRaw.headers.map(inb_norm_).indexOf('asn id');
  if (freshAsnColIdx >= 0) {
    freshRaw.rows.forEach(r => {
      const asnVal = String(r.cells[freshAsnColIdx] || '').trim();
      if (asnVal && r.dateIso && !freshDateMap.has(asnVal)) freshDateMap.set(asnVal, r.dateIso);
    });
  }
  freshSummary.records = (freshSummary.records || []).map(rec => {
    const iso = rec.arrivalDateIso || freshDateMap.get(rec.asn) || '';
    const ymd = hub_buildYmdMeta_(iso);
    return { ...rec, arrivalDateIso: ymd.dateIso, year: ymd.year, month: ymd.month };
  });

  const mtDateMap = new Map();
  const mtAsnColIdx = mtRaw.headers.map(inb_norm_).indexOf('asn id');
  if (mtAsnColIdx >= 0) {
    mtRaw.rows.forEach(r => {
      const asnVal = String(r.cells[mtAsnColIdx] || '').trim();
      if (asnVal && r.dateIso && !mtDateMap.has(asnVal)) mtDateMap.set(asnVal, r.dateIso);
    });
  }
  mtSummary.records = (mtSummary.records || []).map(rec => {
    const iso = rec.arrivalDateIso || mtDateMap.get(rec.asn) || '';
    const ymd = hub_buildYmdMeta_(iso);
    return { ...rec, arrivalDateIso: ymd.dateIso, year: ymd.year, month: ymd.month };
  });

  const freshTotalMetric = Number(freshSummary.totals.received || 0) || Number(freshSummary.totals.expected || 0) || freshRaw.rows.length;
  const mtTotalMetric = Number(mtSummary.totals.received || 0) || Number(mtSummary.totals.expected || 0) || mtRaw.rows.length;
  const combinedMetric = freshTotalMetric + mtTotalMetric;
  const freshSharePct = combinedMetric > 0 ? Number(((freshTotalMetric / combinedMetric) * 100).toFixed(2)) : 0;
  const mtSharePct = combinedMetric > 0 ? Number(((mtTotalMetric / combinedMetric) * 100).toFixed(2)) : 0;

  const allIsos = [];
  [freshRaw, mtRaw, mtiProdRaw, putawayRaw].forEach(rawObj => {
    (rawObj.rows || []).forEach(r => {
      if (r.dateIso) allIsos.push(r.dateIso);
    });
  });

  const result = {
    fresh: freshSummary,
    mt: mtSummary,
    mtiProductivity: mtiProductivity,
    putawaySummary: putawaySummary,
    rawSheets: {
      freshAsnSku: freshRaw,
      mtAsnSku: mtRaw,
      mtiProductivity: mtiProdRaw,
      putawayAccuracy: putawayRaw
    },
    whSharing: {
      freshValue: freshTotalMetric,
      mtValue: mtTotalMetric,
      totalValue: combinedMetric,
      freshPct: freshSharePct,
      mtPct: mtSharePct
    },
    dateOptions: hub_collectYmdOptions_(allIsos),
    refreshedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
  };

  hub_writeChunkedCache_(TO_CACHE_PREFIX, result, TO_CACHE_TTL);
  return result;
}

// ============================================================================
// MODULE 7: SEATALK BOT (@Inbound Update) + OPERATIONS FRESH & MTI + PUTAWAY
// ============================================================================
const SEATALK_WEBHOOK_URL = 'https://openapi.seatalk.io/webhook/group/TiKbN9jrST6oe8ceax_iTg';
const SEATALK_APP_ID = 'OTQ0NTE5ODYxMTcz';
const SEATALK_APP_SECRET = 'oXFWinsCVmyrTiVu0AV-i3c4payRi7ji';
const BRIDGE_SHEET_ID = '1FiVvN1-p5cUZjUc9qkZSavPsDWIEtKYrG-3eB2ow04g';
const PNG_CACHE_TTL = 300;

function bot_normalizeDateStr_(raw, tz) {
  if (!raw) return '';
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, tz, 'yyyy-MM-dd');
  }
  const s = String(raw).trim();
  const iso = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (iso) {
    return iso[1] + '-' + String(iso[2]).padStart(2, '0') + '-' + String(iso[3]).padStart(2, '0');
  }
  const mdy = s.match(/(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (mdy) {
    return mdy[3] + '-' + String(mdy[1]).padStart(2, '0') + '-' + String(mdy[2]).padStart(2, '0');
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  }
  return '';
}

function bot_extractDateFromCommand_(cleanText) {
  const iso = cleanText.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (iso) {
    return iso[1] + '-' + String(iso[2]).padStart(2, '0') + '-' + String(iso[3]).padStart(2, '0');
  }
  const mdy = cleanText.match(/(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (mdy) {
    return mdy[3] + '-' + String(mdy[1]).padStart(2, '0') + '-' + String(mdy[2]).padStart(2, '0');
  }
  return '';
}

function bot_formatDisplayDate_(isoDateStr) {
  if (!isoDateStr || isoDateStr.length < 10) return isoDateStr;
  return `${isoDateStr.slice(5, 7)}/${isoDateStr.slice(8, 10)}/${isoDateStr.slice(0, 4)}`;
}

function bot_formatHeader_(tz, now, reportDisplayDate) {
  const generatedAt = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  return [
    `📊 WAREHOUSE DAILY REPORT (${reportDisplayDate})`,
    `Generated: ${generatedAt}`,
    ``
  ];
}

function bot_formatPutawayTextLines_(putaway, isCustomDate, targetDisplay) {
  const p = putaway || { records: [], totalTrue: 0, totalFalse: 0 };
  const records = p.records || [];
  const totalTasks = p.totalTrue + p.totalFalse;
  const accuracyPct = totalTasks > 0 ? ((p.totalTrue / totalTasks) * 100).toFixed(1) : '0.0';
  const lines = [
    ``,
    `📋 PUTAWAY PRODUCTIVITY - REMARKS SUMMARY${isCustomDate ? ` (${targetDisplay})` : ''}`
  ];
  if (records.length === 0) {
    lines.push(
      isCustomDate
        ? `• No standard putaway records found for ${targetDisplay}.`
        : `• No standard putaway records found.`
    );
  } else {
    records.forEach((r, idx) => {
      const opTotal = r.trueCount + r.falseCount;
      const opAcc = opTotal > 0 ? ((r.trueCount / opTotal) * 100).toFixed(1) : '0.0';
      lines.push(`   ${idx + 1}. ${r.operator}: TRUE ${r.trueCount.toLocaleString()} | FALSE ${r.falseCount.toLocaleString()} (${opAcc}%)`);
    });
    lines.push(
      `• Putaway Total: Operators: ${records.length} | TRUE: ${p.totalTrue.toLocaleString()} | FALSE: ${p.totalFalse.toLocaleString()} | Accuracy: ${accuracyPct}%`
    );
  }
  return lines;
}

function bot_renderPutawaySlideImage_(data, isCustomDate, targetIso, todayStr) {
  const putaway = (data && data.putawayProductivity) || { records: [], totalTrue: 0, totalFalse: 0 };
  const records = putaway.records || [];
  const totalTasks = putaway.totalTrue + putaway.totalFalse;
  const accuracyPct = totalTasks > 0 ? ((putaway.totalTrue / totalTasks) * 100).toFixed(1) : '0.0';
  const tableRows = [['OPERATOR', 'TRUE', 'FALSE']];
  if (records.length === 0) {
    tableRows.push(['No standard putaway records found', '0', '0']);
  } else {
    records.slice(0, 10).forEach(r => {
      tableRows.push([r.operator, r.trueCount.toLocaleString(), r.falseCount.toLocaleString()]);
    });
  }
  tableRows.push(['TOTAL', putaway.totalTrue.toLocaleString(), putaway.totalFalse.toLocaleString()]);
  return renderDashboardSlideToPngBase64_({
    cacheKey: 'png_putaway_' + (isCustomDate ? targetIso : todayStr),
    title: 'STANDARD PUTAWAY - REMARKS SUMMARY',
    subtitle: `Standard putaway only • Operators sorted by TRUE Remarks count, highest to lowest • Synced: ${data.refreshedAt}`,
    bannerColor: '#130938',
    kpis: [
      { label: 'Active Putaway Operators', value: records.length, sub: 'Move Transfer & PO Inbound', color: '#2563eb' },
      { label: 'Total TRUE Remarks', value: putaway.totalTrue.toLocaleString(), valColor: '#15803d', sub: 'Compliant putaway tasks', color: '#10b981' },
      { label: 'Total FALSE Remarks', value: putaway.totalFalse.toLocaleString(), valColor: '#b91c1c', sub: 'Non-compliant tasks', color: '#ef4444' },
      { label: 'Overall Accuracy Rate', value: `${accuracyPct}%`, sub: `Out of ${totalTasks.toLocaleString()} total tasks`, color: '#f59e0b' }
    ],
    tableRows: tableRows,
    hasTotalRow: true,
    putawayStyle: true,
    chartUrl: null
  });
}

function readCachedPngBase64_(cacheKey) {
  return hub_readChunkedCache_(cacheKey);
}

function writeCachedPngBase64_(cacheKey, b64) {
  if (!b64) return;
  hub_writeChunkedCache_(cacheKey, b64, PNG_CACHE_TTL);
}

function renderDashboardSlideToPngBase64_(spec) {
  if (spec.cacheKey) {
    const cached = readCachedPngBase64_(spec.cacheKey);
    if (cached) return cached;
  }
  let presId = null;
  try {
    const pres = SlidesApp.create('Temp_WH_Dashboard_' + Date.now());
    presId = pres.getId();
    const slide = pres.getSlides()[0];
    slide.getShapes().forEach(s => s.remove());
    slide.getBackground().setSolidFill('#f1f5f9');
    const M = 12;
    const W = 720 - M * 2;
    if (spec.asnProdSplitLayout) {
      const titleShape = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, M, 8, W, 24);
      titleShape.getFill().setTransparent();
      titleShape.getBorder().setTransparent();
      const tRange = titleShape.getText();
      tRange.setText(spec.title);
      tRange.getTextStyle().setFontSize(13).setBold(true).setForegroundColor(spec.titleColor || '#d97706');
      const subShape = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, M, 28, W, 14);
      subShape.getFill().setTransparent();
      subShape.getBorder().setTransparent();
      const sRange = subShape.getText();
      sRange.setText(spec.subtitle);
      sRange.getTextStyle().setFontSize(6.8).setForegroundColor('#64748b');
      const leftW = 456;
      const gapX = 10;
      const rightX = M + leftW + gapX;
      const rightW = W - leftW - gapX;
      const statuses = spec.statusCards || [];
      const cardGapX = 6;
      const cardGapY = 6;
      const cardW = (leftW - cardGapX * 2) / 3;
      const cardH = 38;
      for (let idx = 0; idx < 6; idx++) {
        const st = statuses[idx] || { label: '', count: 0 };
        const col = idx % 3;
        const row = Math.floor(idx / 3);
        const cLeft = M + col * (cardW + cardGapX);
        const cTop = 46 + row * (cardH + cardGapY);
        const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, cLeft, cTop, cardW, cardH);
        card.getFill().setSolidFill('#ffffff');
        card.getBorder().getLineFill().setSolidFill('#e2e8f0');
        card.getBorder().setWeight(0.8);
        const tf = card.getText();
        const body = `${st.label}\n${st.count}`;
        tf.setText(body);
        tf.getRange(0, st.label.length).getTextStyle().setFontSize(6.5).setBold(false).setForegroundColor('#64748b');
        tf.getRange(st.label.length + 1, body.length).getTextStyle().setFontSize(11.5).setBold(true).setForegroundColor('#0f172a');
      }
      const prodBanner = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, rightX, 46, rightW, 24);
      prodBanner.getFill().setSolidFill('#fef3c7');
      prodBanner.getBorder().setTransparent();
      const pbText = prodBanner.getText();
      pbText.setText(spec.prodTitle || 'Productivity');
      pbText.getTextStyle().setFontSize(8.5).setBold(true).setForegroundColor(spec.titleColor || '#d97706');
      const prodRows = spec.prodRows || [];
      const prodTableRows = [['#', 'OPERATOR', 'PROD']];
      prodRows.slice(0, 6).forEach((p, i) => {
        prodTableRows.push([String(i + 1), p.operator, Number(p.prod || 0).toLocaleString()]);
      });
      const prodTable = slide.insertTable(prodTableRows.length, 3, rightX, 74, rightW, Math.min(185, prodTableRows.length * 24));
      for (let r = 0; r < prodTableRows.length; r++) {
        const isHdr = r === 0;
        for (let c = 0; c < 3; c++) {
          const cell = prodTable.getCell(r, c);
          cell.getFill().setSolidFill(isHdr ? '#f8fafc' : '#ffffff');
          const ct = cell.getText();
          ct.setText(String(prodTableRows[r][c] ?? ''));
          ct.getTextStyle()
            .setFontSize(6.6)
            .setBold(!isHdr && c === 2)
            .setForegroundColor(isHdr ? '#64748b' : '#0f172a');
        }
      }
      const asnRows = spec.asnRows || [];
      const asnTableRows = [['ASN ID', 'ARRIVAL DATE', 'EXPECTED', 'RECEIVED', 'PUTAWAY', 'STATUS', 'COMPLETION']];
      if (asnRows.length === 0) {
        asnTableRows.push(['No ASN records', '-', '0', '0', '0', '-', '0%']);
      } else {
        asnRows.slice(0, 6).forEach(a => {
          const pct = Number(a.percentage || 0);
          const barLen = Math.max(1, Math.min(8, Math.round((pct / 100) * 8)));
          const bar = '▮'.repeat(barLen) + '▯'.repeat(8 - barLen);
          asnTableRows.push([
            a.asn,
            a.arrivalDate || '-',
            Number(a.expected || 0).toLocaleString(),
            Number(a.received || 0).toLocaleString(),
            Number(a.putaway || 0).toLocaleString(),
            a.status || '—',
            `${bar} ${pct.toFixed(pct % 1 === 0 ? 0 : 2)}%`
          ]);
        });
      }
      const asnTable = slide.insertTable(asnTableRows.length, 7, M, 134, leftW, Math.min(258, asnTableRows.length * 34));
      for (let r = 0; r < asnTableRows.length; r++) {
        const isHdr = r === 0;
        for (let c = 0; c < 7; c++) {
          const cell = asnTable.getCell(r, c);
          cell.getFill().setSolidFill(isHdr ? '#f8fafc' : '#ffffff');
          const ct = cell.getText();
          ct.setText(String(asnTableRows[r][c] ?? ''));
          let fg = isHdr ? '#64748b' : '#0f172a';
          if (!isHdr && c === 5) {
            const stLow = String(asnTableRows[r][5]).toLowerCase();
            if (stLow.includes('done') || stLow.includes('complete')) fg = '#15803d';
            else if (stLow.includes('arriv') || stLow.includes('put')) fg = '#b45309';
          }
          ct.getTextStyle()
            .setFontSize(6.4)
            .setBold(isHdr || c === 0 || c === 6)
            .setForegroundColor(fg);
        }
      }
      const totalCard = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, rightX, 266, rightW, 40);
      totalCard.getFill().setSolidFill('#ffffff');
      totalCard.getBorder().getLineFill().setSolidFill('#e2e8f0');
      totalCard.getBorder().setWeight(0.8);
      const totText = totalCard.getText();
      totText.setText(`TOTAL\n${Number(spec.prodTotal || 0).toLocaleString()}`);
      const tLines = totText.asString().split('\n');
      totText.getRange(0, tLines[0].length).getTextStyle().setFontSize(6.5).setBold(true).setForegroundColor('#475569');
      if (tLines[1]) {
        totText.getRange(tLines[0].length + 1, totText.asString().length).getTextStyle().setFontSize(8.5).setBold(true).setForegroundColor('#0f172a');
      }
    } else {
      const banner = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, M, 10, W, 40);
      banner.getFill().setSolidFill(spec.bannerColor || '#1d4ed8');
      banner.getBorder().setTransparent();
      const bText = banner.getText();
      bText.setText(spec.title + '\n' + spec.subtitle);
      const lines = bText.asString().split('\n');
      bText.getRange(0, lines[0].length).getTextStyle().setFontSize(12.5).setBold(true).setForegroundColor('#ffffff');
      if (lines[1]) {
        bText.getRange(lines[0].length + 1, bText.asString().length).getTextStyle().setFontSize(7.5).setForegroundColor('#dbeafe');
      }
      const kpis = spec.kpis || [];
      if (kpis.length > 0) {
        const gap = 8;
        const cardW = (W - gap * (kpis.length - 1)) / kpis.length;
        kpis.forEach((k, idx) => {
          const left = M + idx * (cardW + gap);
          const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, left, 56, cardW, 50);
          card.getFill().setSolidFill('#ffffff');
          card.getBorder().getLineFill().setSolidFill('#cbd5e1');
          card.getBorder().setWeight(1);
          const accent = slide.insertShape(SlidesApp.ShapeType.RECTANGLE, left + 2, 56, cardW - 4, 3);
          accent.getFill().setSolidFill(k.color || '#2563eb');
          accent.getBorder().setTransparent();
          const tf = card.getText();
          const bodyStr = `${k.label.toUpperCase()}\n${k.value}\n${k.sub || ''}`;
          tf.setText(bodyStr);
          const p1End = k.label.length;
          const p2End = p1End + 1 + String(k.value).length;
          tf.getRange(0, p1End).getTextStyle().setFontSize(6.5).setBold(true).setForegroundColor('#64748b');
          tf.getRange(p1End + 1, p2End).getTextStyle().setFontSize(13).setBold(true).setForegroundColor(k.valColor || '#0f172a');
          if (k.sub) {
            tf.getRange(p2End + 1, bodyStr.length).getTextStyle().setFontSize(6.2).setForegroundColor('#64748b');
          }
        });
      }
      const hasChart = Boolean(spec.chartUrl);
      const rowsData = spec.tableRows || [];
      if (spec.stackedLayout && hasChart && rowsData.length > 0) {
        const chartCard = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, M, 112, W, 126);
        chartCard.getFill().setSolidFill('#ffffff');
        chartCard.getBorder().getLineFill().setSolidFill('#cbd5e1');
        chartCard.getBorder().setWeight(1);
        const chartBlob = UrlFetchApp.fetch(spec.chartUrl).getBlob();
        slide.insertImage(chartBlob, M + 6, 115, W - 12, 120);
        const numRows = rowsData.length;
        const numCols = rowsData[0].length;
        const table = slide.insertTable(numRows, numCols, M, 244, W, 150);
        styleDashboardTable_(table, rowsData, spec.hasTotalRow, 7);
      } else {
        const tableWidth = hasChart ? 406 : W;
        if (rowsData.length > 0) {
          const numRows = rowsData.length;
          const numCols = rowsData[0].length;
          const tableTop = kpis.length > 0 ? 114 : 58;
          const maxTableHeight = kpis.length > 0 ? 280 : 335;
          const table = slide.insertTable(numRows, numCols, M, tableTop, tableWidth, Math.min(maxTableHeight, numRows * 26));
          if (spec.putawayStyle) {
            stylePutawaySummaryTable_(table, rowsData, spec.hasTotalRow, 7.8);
          } else {
            styleDashboardTable_(table, rowsData, spec.hasTotalRow, 7.2);
          }
        }
        if (hasChart) {
          const chartLeft = M + tableWidth + 10;
          const chartW = W - tableWidth - 10;
          const chartCard = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, chartLeft, 114, chartW, 280);
          chartCard.getFill().setSolidFill('#ffffff');
          chartCard.getBorder().getLineFill().setSolidFill('#cbd5e1');
          chartCard.getBorder().setWeight(1);
          const chartBlob = UrlFetchApp.fetch(spec.chartUrl).getBlob();
          slide.insertImage(chartBlob, chartLeft + 6, 122, chartW - 12, 264);
        }
      }
    }
    pres.saveAndClose();
    const slideId = slide.getObjectId();
    const exportUrl = `https://docs.google.com/presentation/d/${presId}/export/png?id=${presId}&pageid=${slideId}`;
    const res = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      Logger.log('Slide PNG export HTTP ' + res.getResponseCode() + ': ' + res.getContentText());
      return null;
    }
    const b64 = Utilities.base64Encode(res.getBlob().getBytes());
    if (spec.cacheKey && b64) {
      writeCachedPngBase64_(spec.cacheKey, b64);
    }
    return b64;
  } catch (err) {
    Logger.log('Slide Render Error: ' + err.message);
    return null;
  } finally {
    if (presId) {
      try { DriveApp.getFileById(presId).setTrashed(true); } catch (e) {}
    }
  }
}

function styleDashboardTable_(table, rowsData, hasTotalRow, fontSize) {
  const numRows = rowsData.length;
  const numCols = rowsData[0].length;
  for (let r = 0; r < numRows; r++) {
    const isHeader = r === 0;
    const isTotal = hasTotalRow && r === numRows - 1;
    for (let c = 0; c < numCols; c++) {
      const cell = table.getCell(r, c);
      cell.getFill().setSolidFill(isHeader ? '#1e3a8a' : (isTotal ? '#dbeafe' : (r % 2 === 0 ? '#f8fafc' : '#ffffff')));
      const cellText = cell.getText();
      cellText.setText(String(rowsData[r][c] ?? ''));
      cellText.getTextStyle()
        .setFontSize(fontSize)
        .setBold(isHeader || isTotal || c === 0)
        .setForegroundColor(isHeader ? '#ffffff' : '#0f172a');
    }
  }
}

function stylePutawaySummaryTable_(table, rowsData, hasTotalRow, fontSize) {
  const numRows = rowsData.length;
  const numCols = rowsData[0].length;
  for (let r = 0; r < numRows; r++) {
    const isHeader = r === 0;
    const isTotal = hasTotalRow && r === numRows - 1;
    for (let c = 0; c < numCols; c++) {
      const cell = table.getCell(r, c);
      let bg = '#ffffff';
      let fg = '#0f172a';
      if (isHeader) {
        if (c === 1) { bg = '#c6e9d5'; fg = '#14532d'; }
        else if (c === 2) { bg = '#f5d0ce'; fg = '#7f1d1d'; }
        else { bg = '#f1f5f9'; fg = '#475569'; }
      } else if (isTotal) {
        if (c === 0) { bg = '#f8fafc'; fg = '#0f172a'; }
        else { bg = '#f59e0b'; fg = '#0f172a'; }
      } else {
        if (c === 1) { bg = '#dcfce7'; fg = '#15803d'; }
        else if (c === 2) { bg = '#fee2e2'; fg = '#b91c1c'; }
        else { bg = r % 2 === 0 ? '#f8fafc' : '#ffffff'; fg = '#0f172a'; }
      }
      cell.getFill().setSolidFill(bg);
      const cellText = cell.getText();
      cellText.setText(String(rowsData[r][c] ?? ''));
      cellText.getTextStyle()
        .setFontSize(fontSize)
        .setBold(true)
        .setForegroundColor(fg);
    }
  }
}

function buildInboundFreshReport_(tz, now, todayStr, todayDisplay, requestedDateIso) {
  const isCustomDate = Boolean(requestedDateIso);
  const targetIso = requestedDateIso || todayStr;
  const targetDisplay = bot_formatDisplayDate_(targetIso);
  const inbound = isCustomDate
    ? getInboundOperationsByDate_(targetIso)
    : getInboundDashboardData(false);
  const fresh = inbound.fresh || { records: [], statusCounts: {}, totals: { asnCount: 0, expected: 0, received: 0, putaway: 0 } };
  const prod = inbound.freshProductivity || { records: [], total: 0 };
  const hasRecords = fresh.totals.asnCount > 0 || prod.records.length > 0;
  const lines = [
    ...bot_formatHeader_(tz, now, isCustomDate ? targetDisplay : todayDisplay),
    `🥬 INBOUND OPERATIONS - FRESH ITEMS${isCustomDate ? ` (${targetDisplay})` : ''}`,
    `• ASN Count: ${fresh.totals.asnCount.toLocaleString()} | Expected Qty: ${fresh.totals.expected.toLocaleString()} | Received Qty: ${fresh.totals.received.toLocaleString()} | Putaway Qty: ${fresh.totals.putaway.toLocaleString()}`
  ];
  if (!hasRecords) {
    lines.push(
      isCustomDate
        ? `• No Fresh Items receiving records found for ${targetDisplay}.`
        : `• No Fresh Items receiving activity recorded yet for today (${targetDisplay}).`
    );
  } else {
    if (fresh.records.length > 0) {
      lines.push(``, `📋 Fresh ASN Breakdown:`);
      fresh.records.slice(0, 8).forEach(r => {
        lines.push(`   - ${r.asn}: Exp ${r.expected.toLocaleString()} | Rec ${r.received.toLocaleString()} | Putaway ${r.putaway.toLocaleString()} (${r.status})`);
      });
    }
    lines.push(``, `⚡ PRODUCTIVITY FRESH ITEMS (Total Qty: ${prod.total.toLocaleString()})`);
    if (prod.records.length > 0) {
      prod.records.slice(0, 10).forEach((p, idx) => {
        lines.push(`   ${idx + 1}. ${p.operator}: ${p.prod.toLocaleString()}`);
      });
    } else {
      lines.push(`   - No Fresh Items productivity entries found.`);
    }
  }
  lines.push(...bot_formatPutawayTextLines_(inbound.putawayProductivity, isCustomDate, targetDisplay));
  const getImages = () => {
    const sc = fresh.statusCounts || {};
    const statusCards = [
      { label: 'Arrived', count: sc['Arrived'] || 0 },
      { label: 'Arriving', count: sc['Arriving'] || 0 },
      { label: 'Scanning', count: sc['Scanning'] || 0 },
      { label: 'Putting', count: sc['Putting'] || 0 },
      { label: 'Done', count: sc['Done'] || 0 },
      { label: 'Checking', count: sc['Checking'] || 0 }
    ];
    const freshImg = renderDashboardSlideToPngBase64_({
      cacheKey: 'png_ops_fresh_' + (isCustomDate ? targetIso : todayStr),
      asnProdSplitLayout: true,
      title: 'Fresh Items',
      titleColor: '#059669',
      subtitle: `ASN completion ranked highest to lowest • Actual Arrival Time displayed as date only${isCustomDate ? ` • Date: ${targetDisplay}` : ''}`,
      statusCards: statusCards,
      asnRows: fresh.records || [],
      prodTitle: 'Productivity · Fresh Items',
      prodRows: prod.records || [],
      prodTotal: prod.total || 0
    });
    const putawayImg = bot_renderPutawaySlideImage_(inbound, isCustomDate, targetIso, todayStr);
    return [freshImg, putawayImg].filter(Boolean);
  };
  return { text: lines.join('\n'), getImages };
}

function buildInboundMtiReport_(tz, now, todayStr, todayDisplay, requestedDateIso) {
  const isCustomDate = Boolean(requestedDateIso);
  const targetIso = requestedDateIso || todayStr;
  const targetDisplay = bot_formatDisplayDate_(targetIso);
  const inbound = isCustomDate
    ? getInboundOperationsByDate_(targetIso)
    : getInboundDashboardData(false);
  const mt = inbound.mt || { records: [], statusCounts: {}, totals: { asnCount: 0, expected: 0, received: 0, putaway: 0 } };
  const prod = inbound.mtProductivity || { records: [], total: 0 };
  const hasRecords = mt.totals.asnCount > 0 || prod.records.length > 0;
  const lines = [
    ...bot_formatHeader_(tz, now, isCustomDate ? targetDisplay : todayDisplay),
    `🏭 INBOUND OPERATIONS - MT ITEMS${isCustomDate ? ` (${targetDisplay})` : ''}`,
    `• ASN Count: ${mt.totals.asnCount.toLocaleString()} | Expected Qty: ${mt.totals.expected.toLocaleString()} | Received Qty: ${mt.totals.received.toLocaleString()} | Putaway Qty: ${mt.totals.putaway.toLocaleString()}`
  ];
  if (!hasRecords) {
    lines.push(
      isCustomDate
        ? `• No MT Items receiving records found for ${targetDisplay}.`
        : `• No MT Items receiving activity recorded yet for today (${targetDisplay}).`
    );
  } else {
    if (mt.records.length > 0) {
      lines.push(``, `📋 MT ASN Breakdown:`);
      mt.records.slice(0, 8).forEach(r => {
        lines.push(`   - ${r.asn}: Exp ${r.expected.toLocaleString()} | Rec ${r.received.toLocaleString()} | Putaway ${r.putaway.toLocaleString()} (${r.status})`);
      });
    }
    lines.push(``, `⚡ PRODUCTIVITY MT ITEMS (Total Qty: ${prod.total.toLocaleString()})`);
    if (prod.records.length > 0) {
      prod.records.slice(0, 10).forEach((p, idx) => {
        lines.push(`   ${idx + 1}. ${p.operator}: ${p.prod.toLocaleString()}`);
      });
    } else {
      lines.push(`   - No MT Items productivity entries found.`);
    }
  }
  lines.push(...bot_formatPutawayTextLines_(inbound.putawayProductivity, isCustomDate, targetDisplay));
  const getImages = () => {
    const sc = mt.statusCounts || {};
    const statusCards = [
      { label: 'Arrived', count: sc['Arrived'] || 0 },
      { label: 'Arriving', count: sc['Arriving'] || 0 },
      { label: 'Scanning', count: sc['Scanning'] || 0 },
      { label: 'Putting', count: sc['Putting'] || 0 },
      { label: 'Done', count: sc['Done'] || 0 },
      { label: 'Checking', count: sc['Checking'] || 0 }
    ];
    const mtiImg = renderDashboardSlideToPngBase64_({
      cacheKey: 'png_ops_mti_' + (isCustomDate ? targetIso : todayStr),
      asnProdSplitLayout: true,
      title: 'MT Items',
      titleColor: '#d97706',
      subtitle: `ASN completion ranked highest to lowest • Actual Arrival Time displayed as date only${isCustomDate ? ` • Date: ${targetDisplay}` : ''}`,
      statusCards: statusCards,
      asnRows: mt.records || [],
      prodTitle: 'Productivity · MT Items',
      prodRows: prod.records || [],
      prodTotal: prod.total || 0
    });
    const putawayImg = bot_renderPutawaySlideImage_(inbound, isCustomDate, targetIso, todayStr);
    return [mtiImg, putawayImg].filter(Boolean);
  };
  return { text: lines.join('\n'), getImages };
}

function buildPutawaySummaryReport_(tz, now, todayStr, todayDisplay, requestedDateIso) {
  const isCustomDate = Boolean(requestedDateIso);
  const targetIso = requestedDateIso || todayStr;
  const targetDisplay = bot_formatDisplayDate_(targetIso);
  const data = isCustomDate
    ? getInboundOperationsByDate_(targetIso)
    : getInboundDashboardData(false);
  const putaway = data.putawayProductivity || { records: [], totalTrue: 0, totalFalse: 0 };
  const records = putaway.records || [];
  const totalTasks = putaway.totalTrue + putaway.totalFalse;
  const accuracyPct = totalTasks > 0 ? ((putaway.totalTrue / totalTasks) * 100).toFixed(1) : '0.0';
  const lines = [
    ...bot_formatHeader_(tz, now, isCustomDate ? targetDisplay : todayDisplay),
    `📋 PUTAWAY PRODUCTIVITY - REMARKS SUMMARY${isCustomDate ? ` (${targetDisplay})` : ''}`,
    `Standard putaway only • Operators sorted by TRUE Remarks count, highest to lowest`,
    ``
  ];
  if (records.length === 0) {
    lines.push(
      isCustomDate
        ? `• No standard putaway records found for ${targetDisplay}.`
        : `• No standard putaway records found.`
    );
  } else {
    records.forEach((r, idx) => {
      const opTotal = r.trueCount + r.falseCount;
      const opAcc = opTotal > 0 ? ((r.trueCount / opTotal) * 100).toFixed(1) : '0.0';
      lines.push(`${idx + 1}. ${r.operator}`);
      lines.push(`   • TRUE: ${r.trueCount.toLocaleString()} | FALSE: ${r.falseCount.toLocaleString()} | Accuracy: ${opAcc}%`);
    });
    lines.push(
      ``,
      `📊 TOTAL PUTAWAY SUMMARY`,
      `• Operators: ${records.length} | Total TRUE: ${putaway.totalTrue.toLocaleString()} | Total FALSE: ${putaway.totalFalse.toLocaleString()} | Overall Accuracy: ${accuracyPct}%`
    );
  }
  const getImage = () => bot_renderPutawaySlideImage_(data, isCustomDate, targetIso, todayStr);
  return { text: lines.join('\n'), getImage };
}

function buildInboundOpsReport_(tz, now, todayStr, todayDisplay, requestedDateIso) {
  const targetIso = requestedDateIso || todayStr;
  const targetDisplay = bot_formatDisplayDate_(targetIso);
  const isCustomDate = Boolean(requestedDateIso && requestedDateIso !== todayStr);
  const inbound = getInboundOperationsByDate_(targetIso);
  const hasReceiving = (inbound.fresh.totals.asnCount > 0 || inbound.mt.totals.asnCount > 0);
  const lines = [
    ...bot_formatHeader_(tz, now, targetDisplay),
    `📦 INBOUND OPERATIONS (${targetDisplay})`
  ];
  if (!hasReceiving) {
    if (isCustomDate) {
      lines.push(`• No receiving records found for ${targetDisplay}.`);
    } else {
      lines.push(`• No receiving activity recorded yet for today (${targetDisplay}).`);
    }
  } else {
    lines.push(
      `• Fresh ASNs: ${inbound.fresh.totals.asnCount} (Received: ${inbound.fresh.totals.received.toLocaleString()} / ${inbound.fresh.totals.expected.toLocaleString()} | Putaway: ${inbound.fresh.totals.putaway.toLocaleString()})`,
      `• MT ASNs: ${inbound.mt.totals.asnCount} (Received: ${inbound.mt.totals.received.toLocaleString()} / ${inbound.mt.totals.expected.toLocaleString()} | Putaway: ${inbound.mt.totals.putaway.toLocaleString()})`,
      `• Putaway Remarks: ${inbound.putawayProductivity.totalTrue} TRUE | ${inbound.putawayProductivity.totalFalse} FALSE`
    );
    if (inbound.fresh.records.length > 0) {
      lines.push(``, `📋 Fresh Items Breakdown:`);
      inbound.fresh.records.slice(0, 8).forEach(r => {
        lines.push(`   - ${r.asn}: Rec ${r.received.toLocaleString()}/${r.expected.toLocaleString()} | Putaway ${r.putaway.toLocaleString()} (${r.status})`);
      });
    }
    if (inbound.mt.records.length > 0) {
      lines.push(``, `📋 MT Items Breakdown:`);
      inbound.mt.records.slice(0, 8).forEach(r => {
        lines.push(`   - ${r.asn}: Rec ${r.received.toLocaleString()}/${r.expected.toLocaleString()} | Putaway ${r.putaway.toLocaleString()} (${r.status})`);
      });
    }
  }
  lines.push(...bot_formatPutawayTextLines_(inbound.putawayProductivity, true, targetDisplay));
  const getImages = () => {
    const tableRows = [['Type / ASN ID', 'Expected', 'Received', 'Putaway', 'Status']];
    if (!hasReceiving) {
      tableRows.push(['No Receiving Data', '0', '0', '0', targetDisplay]);
    } else {
      (inbound.fresh.records || []).slice(0, 4).forEach(r => {
        tableRows.push([`[FRESH] ${r.asn}`, r.expected.toLocaleString(), r.received.toLocaleString(), r.putaway.toLocaleString(), r.status]);
      });
      (inbound.mt.records || []).slice(0, 5).forEach(r => {
        tableRows.push([`[MT] ${r.asn}`, r.expected.toLocaleString(), r.received.toLocaleString(), r.putaway.toLocaleString(), r.status]);
      });
    }
    const chartUrl = 'https://quickchart.io/chart?width=520&height=480&c=' + encodeURIComponent(JSON.stringify({
      type: 'bar',
      data: {
        labels: ['Fresh Rec.', 'Fresh Exp.', 'MT Putaway', 'MT Exp.'],
        datasets: [{
          label: 'Quantity',
          data: [inbound.fresh.totals.received, inbound.fresh.totals.expected, inbound.mt.totals.putaway, inbound.mt.totals.expected],
          backgroundColor: ['#10b981', '#93c5fd', '#8b5cf6', '#fcd34d']
        }]
      },
      options: { plugins: { legend: { display: false }, title: { display: true, text: `Inbound Volume (${targetDisplay})` } } }
    }));
    const opsImg = renderDashboardSlideToPngBase64_({
      cacheKey: 'png_ops_date_' + targetIso,
      title: 'WAREHOUSE INBOUND OPERATIONS DASHBOARD',
      subtitle: `Date: ${targetDisplay} • Synced: ${inbound.refreshedAt} • Remarks: ${inbound.putawayProductivity.totalTrue} TRUE / ${inbound.putawayProductivity.totalFalse} FALSE`,
      bannerColor: '#0f172a',
      kpis: [
        { label: 'Fresh ASN Records', value: inbound.fresh.totals.asnCount, sub: 'Unique ASN IDs', color: '#2563eb' },
        { label: 'Fresh Received Qty', value: inbound.fresh.totals.received.toLocaleString(), sub: `Of ${inbound.fresh.totals.expected.toLocaleString()} expected`, color: '#10b981' },
        { label: 'MT ASN Records', value: inbound.mt.totals.asnCount, sub: 'Unique ASN IDs', color: '#f59e0b' },
        { label: 'MT Putaway Qty', value: inbound.mt.totals.putaway.toLocaleString(), sub: `Of ${inbound.mt.totals.expected.toLocaleString()} expected`, color: '#8b5cf6' }
      ],
      tableRows: tableRows,
      chartUrl: chartUrl
    });
    const putawayImg = bot_renderPutawaySlideImage_(inbound, true, targetIso, todayStr);
    return [opsImg, putawayImg].filter(Boolean);
  };
  return { text: lines.join('\n'), getImages };
}

function buildStaffHeadcountReport_(tz, now, todayStr, todayDisplay, selectedTeam) {
  const staff = getStaffHeadcountData(false);
  const teamLabel = selectedTeam || 'Inbound';
  const isAllTeams = teamLabel === 'ALL';
  const order = staff.order || ['Inbound', 'Return Inbound', 'Inventory', 'Move Transfer', 'Outbound', 'Others'];
  let targetDate = todayStr;
  if (staff.records && staff.records.length > 0) {
    const hasToday = staff.records.some(r => r.date === todayStr);
    if (!hasToday) targetDate = staff.records[0].date;
  }
  const targetDisplay = bot_formatDisplayDate_(targetDate);
  if (isAllTeams) {
    const teamRows = [];
    let totalIn = 0, totalOut = 0;
    const lines = [
      ...bot_formatHeader_(tz, now, todayDisplay),
      `👷 STAFF HEADCOUNT - ALL REPORTING TEAMS (${targetDisplay})`
    ];
    if (staff.records && staff.records.length > 0) {
      order.forEach(tName => {
        const recs = staff.records.filter(r => r.date === targetDate && r.team === tName);
        const inSet = new Set(), outSet = new Set();
        recs.forEach(r => {
          r.inNames.forEach(n => inSet.add(n));
          r.outNames.forEach(n => outSet.add(n));
        });
        totalIn += inSet.size;
        totalOut += outSet.size;
        teamRows.push({ team: tName, inCount: inSet.size, outCount: outSet.size });
        lines.push(`• ${tName}: SCAN_IN: ${inSet.size} | SCAN_OUT: ${outSet.size} | Active: ${inSet.size - outSet.size}`);
      });
      lines.push(`• GRAND TOTAL: SCAN_IN: ${totalIn} | SCAN_OUT: ${totalOut} | Active: ${totalIn - totalOut}`);
    } else {
      lines.push(`• No attendance records found.`);
    }
    const getImage = () => {
      const tableRows = [['REPORTING TEAM', 'UNIQUE SCAN_IN', 'UNIQUE SCAN_OUT', 'VARIANCE (IN - OUT)']];
      teamRows.forEach(t => tableRows.push([t.team, t.inCount, t.outCount, t.inCount - t.outCount]));
      tableRows.push(['TOTAL (ALL TEAMS)', totalIn, totalOut, totalIn - totalOut]);
      const chartUrl = 'https://quickchart.io/chart?width=1100&height=210&c=' + encodeURIComponent(JSON.stringify({
        type: 'bar',
        data: {
          labels: teamRows.map(x => x.team),
          datasets: [
            { label: 'Unique SCAN_IN', data: teamRows.map(x => x.inCount), backgroundColor: '#3b82f6' },
            { label: 'Unique SCAN_OUT', data: teamRows.map(x => x.outCount), backgroundColor: '#10b981' }
          ]
        },
        options: {
          plugins: {
            legend: { position: 'top' },
            title: { display: true, text: `All Reporting Teams Attendance (${targetDate})` }
          },
          scales: { y: { beginAtZero: true } }
        }
      }));
      return renderDashboardSlideToPngBase64_({
        cacheKey: `png_staff_all_teams_${targetDate}`,
        title: 'Staff Headcount & Attendance Dashboard (All Reporting Teams)',
        subtitle: `Date: ${targetDate} • All Reporting Teams`,
        bannerColor: '#1d4ed8',
        stackedLayout: true,
        kpis: [
          { label: 'Total Unique SCAN_IN', value: totalIn, valColor: '#2563eb', color: '#2563eb' },
          { label: 'Total Unique SCAN_OUT', value: totalOut, valColor: '#10b981', color: '#10b981' },
          { label: 'Net Difference (In - Out)', value: totalIn - totalOut, valColor: '#d97706', color: '#f59e0b' }
        ],
        tableRows: tableRows,
        hasTotalRow: true,
        chartUrl: chartUrl
      });
    };
    return { text: lines.join('\n'), getImage };
  }
  const teamUpper = teamLabel.toUpperCase();
  const teamSlug = teamLabel.toLowerCase().replace(/\s+/g, '_');
  let teamIn = 0, teamOut = 0;
  const lines = [
    ...bot_formatHeader_(tz, now, todayDisplay),
    `👷 STAFF HEADCOUNT - ${teamUpper} (${targetDisplay})`
  ];
  if (staff.records && staff.records.length > 0) {
    const teamRecs = staff.records.filter(r => r.date === targetDate && r.team === teamLabel);
    const inSet = new Set(), outSet = new Set();
    teamRecs.forEach(r => {
      r.inNames.forEach(n => inSet.add(n));
      r.outNames.forEach(n => outSet.add(n));
    });
    teamIn = inSet.size;
    teamOut = outSet.size;
    lines.push(`• SCAN_IN: ${teamIn} | SCAN_OUT: ${teamOut} | Active: ${teamIn - teamOut}`);
  } else {
    lines.push(`• No ${teamLabel} attendance records found.`);
  }
  const getImage = () => {
    const teamActive = teamIn - teamOut;
    const tableRows = [
      ['REPORTING TEAM', 'UNIQUE SCAN_IN', 'UNIQUE SCAN_OUT', 'VARIANCE (IN - OUT)'],
      [teamLabel, teamIn, teamOut, teamActive],
      [`TOTAL (${teamUpper})`, teamIn, teamOut, teamActive]
    ];
    const chartUrl = 'https://quickchart.io/chart?width=1100&height=210&c=' + encodeURIComponent(JSON.stringify({
      type: 'bar',
      data: {
        labels: [teamLabel],
        datasets: [
          { label: 'Unique SCAN_IN', data: [teamIn], backgroundColor: '#3b82f6' },
          { label: 'Unique SCAN_OUT', data: [teamOut], backgroundColor: '#10b981' }
        ]
      },
      options: {
        plugins: {
          legend: { position: 'top' },
          title: { display: true, text: `${teamLabel} Attendance (${targetDate})` }
        },
        scales: { y: { beginAtZero: true } }
      }
    }));
    return renderDashboardSlideToPngBase64_({
      cacheKey: `png_staff_${teamSlug}_${targetDate}`,
      title: `Staff Headcount & Attendance Dashboard (${teamLabel})`,
      subtitle: `Date: ${targetDate} • Reporting Team: ${teamLabel}`,
      bannerColor: '#1d4ed8',
      stackedLayout: true,
      kpis: [
        { label: `${teamLabel} Unique SCAN_IN`, value: teamIn, valColor: '#2563eb', color: '#2563eb' },
        { label: `${teamLabel} Unique SCAN_OUT`, value: teamOut, valColor: '#10b981', color: '#10b981' },
        { label: 'Net Active (In - Out)', value: teamActive, valColor: '#d97706', color: '#f59e0b' }
      ],
      tableRows: tableRows,
      hasTotalRow: true,
      chartUrl: chartUrl
    });
  };
  return { text: lines.join('\n'), getImage };
}

function buildPalletMonitoringReport_(tz, now, todayStr, todayDisplay) {
  const pallets = getPalletData(false);
  const palletRecords = pallets.records || [];
  let totalPallets = 0, pulledOutPallets = 0, pendingPallets = 0, todayPallets = 0;
  const whMap = new Map();
  palletRecords.forEach(r => {
    const cnt = Number(r.palletCount) || 0;
    const rem = String(r.remarks || '').toLowerCase();
    const wh = r.originWh || 'Unassigned';
    if (!whMap.has(wh)) whMap.set(wh, { wh, total: 0, pulledOut: 0, pending: 0 });
    const entry = whMap.get(wh);
    totalPallets += cnt;
    entry.total += cnt;
    if (rem === 'pulled out') {
      pulledOutPallets += cnt;
      entry.pulledOut += cnt;
    } else if (rem === 'pending') {
      pendingPallets += cnt;
      entry.pending += cnt;
    }
    if (bot_normalizeDateStr_(r.dateOfArrival, tz) === todayStr) {
      todayPallets += cnt;
    }
  });
  const pullOutPct = totalPallets > 0 ? ((pulledOutPallets / totalPallets) * 100).toFixed(1) : '0.0';
  const whRows = Array.from(whMap.values()).sort((a, b) => b.total - a.total);
  const lines = [
    ...bot_formatHeader_(tz, now, todayDisplay),
    `🪵 PALLET MONITORING (INBOUND)`,
    `• Overall Pallets: ${totalPallets.toLocaleString()} Received | ${pulledOutPallets.toLocaleString()} Pulled Out (${pullOutPct}%) | ${pendingPallets.toLocaleString()} Unclaimed`,
    `• Arrived Today (${todayDisplay}): ${todayPallets.toLocaleString()} Pallets`
  ];
  const pendingRows = whRows.filter(x => x.pending > 0);
  if (pendingRows.length > 0) {
    lines.push(`• Unclaimed by Origin WH: ${pendingRows.map(x => `${x.wh}: ${x.pending.toLocaleString()}`).join(' | ')}`);
  }
  const getImage = () => {
    const tableRows = [['Origin WH', 'Received', 'Pulled Out', 'Unclaimed', 'Progress']];
    whRows.slice(0, 8).forEach(r => {
      const pct = r.total > 0 ? ((r.pulledOut / r.total) * 100).toFixed(1) : '0.0';
      tableRows.push([r.wh, r.total.toLocaleString(), r.pulledOut.toLocaleString(), r.pending.toLocaleString(), `${pct}%`]);
    });
    tableRows.push(['GRAND TOTAL', totalPallets.toLocaleString(), pulledOutPallets.toLocaleString(), pendingPallets.toLocaleString(), `${pullOutPct}%`]);
    const chartUrl = 'https://quickchart.io/chart?width=520&height=480&c=' + encodeURIComponent(JSON.stringify({
      type: 'bar',
      data: {
        labels: whRows.map(x => x.wh),
        datasets: [
          { label: 'Pulled Out', data: whRows.map(x => x.pulledOut), backgroundColor: '#2563eb' },
          { label: 'Unclaimed', data: whRows.map(x => x.pending), backgroundColor: '#10b981' }
        ]
      },
      options: { plugins: { title: { display: true, text: 'Pallets by Origin Warehouse' } } }
    }));
    return renderDashboardSlideToPngBase64_({
      cacheKey: 'png_pallet_' + todayStr,
      title: 'PALLET MONITORING DASHBOARD (INBOUND)',
      subtitle: `Date: ${todayDisplay} • Arrived Today: ${todayPallets.toLocaleString()} Pallets`,
      bannerColor: '#1d4ed8',
      kpis: [
        { label: 'Total Pallets Received', value: totalPallets.toLocaleString(), sub: 'All inbound entries', color: '#2563eb' },
        { label: 'Pulled Out Pallets', value: pulledOutPallets.toLocaleString(), sub: 'Remark: Pulled Out', color: '#10b981' },
        { label: 'Remaining Unclaimed', value: pendingPallets.toLocaleString(), sub: 'Remark: Pending', color: '#f59e0b' },
        { label: 'Pull-Out Completion', value: `${pullOutPct}%`, sub: 'Overall completion rate', color: '#8b5cf6' }
      ],
      tableRows: tableRows,
      hasTotalRow: true,
      chartUrl: chartUrl
    });
  };
  return { text: lines.join('\n'), getImage };
}

function buildMtForecastReport_(tz, now, todayStr, todayDisplay) {
  const mti = getMtiData(false);
  const mtRows = (mti.rows || []).map(r => ({
    ...r,
    normDate: bot_normalizeDateStr_(r.Booking_Date || r.IDate, tz)
  })).filter(r => r.normDate !== '');
  const mtTodayRows = mtRows.filter(r => r.normDate === todayStr);
  const mtFutureRows = mtRows.filter(r => r.normDate > todayStr);
  const lines = [
    ...bot_formatHeader_(tz, now, todayDisplay),
    `🚚 MT FORECAST (${todayDisplay})`
  ];
  if (mtTodayRows.length > 0) {
    const mtSkus = new Set(mtTodayRows.map(r => r.mt_sku_id).filter(Boolean)).size;
    const mtQty = mtTodayRows.reduce((s, r) => s + (Number(r.QTY) || 0), 0);
    const mtRec = mtTodayRows.reduce((s, r) => s + (Number(r.QTY_Received) || 0), 0);
    const mtCbm = mtTodayRows.reduce((s, r) => s + (Number(r.Est_CBM) || 0), 0);
    const mtPct = mtRec > 0 ? ((mtQty / mtRec) * 100).toFixed(1) : '0.0';
    lines.push(`• Booked Today: ${mtSkus.toLocaleString()} Unique SKUs | Expected QTY: ${mtQty.toLocaleString()} | QTY Received: ${mtRec.toLocaleString()} | Exp/Rec %: ${mtPct}% | Est. CBM: ${mtCbm.toFixed(2)}`);
  } else {
    lines.push(`• No MT forecast found for today (${todayDisplay}).`);
  }
  const byDate = new Map();
  mtRows.forEach(r => {
    if (!byDate.has(r.normDate)) byDate.set(r.normDate, { date: r.normDate, qty: 0, rec: 0, cbm: 0 });
    const d = byDate.get(r.normDate);
    d.qty += (Number(r.QTY) || 0);
    d.rec += (Number(r.QTY_Received) || 0);
    d.cbm += (Number(r.Est_CBM) || 0);
  });
  if (mtFutureRows.length > 0) {
    const sortedFuture = Array.from(byDate.values()).filter(x => x.date > todayStr).sort((a, b) => a.date.localeCompare(b.date));
    lines.push(`• Upcoming expected MT deliveries:`);
    sortedFuture.forEach(info => {
      const pct = info.rec > 0 ? ((info.qty / info.rec) * 100).toFixed(1) : '0.0';
      lines.push(`   - ${info.date}: Expected QTY: ${info.qty.toLocaleString()} | QTY Received: ${info.rec.toLocaleString()} | Exp/Rec %: ${pct}% | Est. CBM: ${info.cbm.toFixed(2)}`);
    });
  }
  const getImage = () => {
    const totalSkus = new Set(mtRows.map(r => r.mt_sku_id).filter(Boolean)).size;
    const totalQty = mtRows.reduce((s, r) => s + (Number(r.QTY) || 0), 0);
    const totalRec = mtRows.reduce((s, r) => s + (Number(r.QTY_Received) || 0), 0);
    const totalCbm = mtRows.reduce((s, r) => s + (Number(r.Est_CBM) || 0), 0);
    const overallPct = totalRec > 0 ? ((totalQty / totalRec) * 100).toFixed(1) : '0.0';
    const dateRows = Array.from(byDate.values()).sort((a, b) => a.date.localeCompare(b.date));
    const tableRows = [['Booking Date', 'Expected QTY', 'QTY Received', 'Exp/Rec %', 'Est. CBM']];
    dateRows.slice(0, 9).forEach(d => {
      const pct = d.rec > 0 ? ((d.qty / d.rec) * 100).toFixed(1) + '%' : '0.0%';
      tableRows.push([d.date, d.qty.toLocaleString(), d.rec.toLocaleString(), pct, d.cbm.toFixed(2)]);
    });
    if (tableRows.length === 1) tableRows.push([todayDisplay, '0', '0', '0.0%', '0.00']);
    const chartUrl = 'https://quickchart.io/chart?width=520&height=480&c=' + encodeURIComponent(JSON.stringify({
      type: 'bar',
      data: {
        labels: dateRows.slice(0, 8).map(x => x.date.slice(5)),
        datasets: [{ label: 'Expected QTY', data: dateRows.slice(0, 8).map(x => x.qty), backgroundColor: '#10b981' }]
      },
      options: { plugins: { legend: { display: false }, title: { display: true, text: 'Expected MT QTY by Booking Date' } } }
    }));
    return renderDashboardSlideToPngBase64_({
      cacheKey: 'png_mt_' + todayStr,
      title: 'MT FORECAST & TRACKING DASHBOARD',
      subtitle: `Report Date: ${todayDisplay} • Exp / Rec: ${overallPct}% • Move Transfer Inbound Schedule`,
      bannerColor: '#0f172a',
      kpis: [
        { label: 'Unique MT SKU ID', value: totalSkus.toLocaleString(), sub: `Across ${mtRows.length} records`, color: '#2563eb' },
        { label: 'Total Planned QTY', value: totalQty.toLocaleString(), sub: `Exp / Rec: ${overallPct}%`, color: '#10b981' },
        { label: 'Total QTY Received', value: totalRec.toLocaleString(), sub: 'Actual received volume', color: '#0ea5e9' },
        { label: 'Total Est. CBM', value: totalCbm.toFixed(2), sub: 'Cubic meters estimate', color: '#f59e0b' }
      ],
      tableRows: tableRows,
      chartUrl: chartUrl
    });
  };
  return { text: lines.join('\n'), getImage };
}

function buildPoForecastReport_(tz, now, todayStr, todayDisplay) {
  const po = getPoForecastData(false);
  const poRecords = (po.records || []).filter(r => String(r.type || '').trim().toUpperCase() === 'PO');
  const poTodayRows = poRecords.filter(r => r.expectedDate === todayStr);
  const poFutureRows = poRecords.filter(r => r.expectedDate > todayStr);
  const lines = [
    ...bot_formatHeader_(tz, now, todayDisplay),
    `📈 PO FORECAST (${todayDisplay})`
  ];
  if (poTodayRows.length > 0) {
    const poQty = poTodayRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const poItems = poTodayRows.length;
    const poOrders = new Set(poTodayRows.map(r => r.order).filter(Boolean)).size;
    const poCbm = poTodayRows.reduce((s, r) => s + (Number(r.cbm) || 0), 0);
    lines.push(`• Expected Today: PO Qty: ${poQty.toLocaleString()} | Items/Records: ${poItems.toLocaleString()} | Orders: ${poOrders.toLocaleString()} | Est. CBM: ${poCbm.toFixed(2)}`);
  } else {
    lines.push(`• No PO forecast found for today (${todayDisplay}).`);
  }
  if (poFutureRows.length > 0) {
    const futureMap = new Map();
    poFutureRows.forEach(r => {
      if (!futureMap.has(r.expectedDate)) {
        futureMap.set(r.expectedDate, { qty: 0, items: 0, orders: new Set(), cbm: 0 });
      }
      const item = futureMap.get(r.expectedDate);
      item.qty += (Number(r.qty) || 0);
      item.items += 1;
      if (r.order) item.orders.add(r.order);
      item.cbm += (Number(r.cbm) || 0);
    });
    lines.push(`• Upcoming expected PO deliveries:`);
    Array.from(futureMap.keys()).sort().forEach(dt => {
      const info = futureMap.get(dt);
      lines.push(`   - ${dt}: PO Qty: ${info.qty.toLocaleString()} | Items/Records: ${info.items.toLocaleString()} | Orders: ${info.orders.size.toLocaleString()} | Est. CBM: ${info.cbm.toFixed(2)}`);
    });
  }
  const getImage = () => {
    const byDate = new Map();
    const currentMonth = todayStr.slice(0, 7);
    const monthRows = poRecords.filter(r => r.expectedDate.startsWith(currentMonth));
    monthRows.forEach(r => {
      if (!byDate.has(r.expectedDate)) {
        byDate.set(r.expectedDate, { date: r.expectedDate, poQty: 0, poItems: 0, poCbm: 0 });
      }
      const d = byDate.get(r.expectedDate);
      d.poQty += (Number(r.qty) || 0);
      d.poItems += 1;
      d.poCbm += (Number(r.cbm) || 0);
    });
    const totalQty = monthRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const totalCbm = monthRows.reduce((s, r) => s + (Number(r.cbm) || 0), 0);
    const totalAsn = new Set(monthRows.map(r => r.asn).filter(Boolean)).size;
    const totalOrders = new Set(monthRows.map(r => r.order).filter(Boolean)).size;
    const dateRows = Array.from(byDate.values()).sort((a, b) => b.date.localeCompare(a.date));
    const tableRows = [['Date', 'PO Qty', 'PO Items', 'Total CBM']];
    dateRows.slice(0, 9).forEach(d => {
      tableRows.push([d.date, d.poQty.toLocaleString(), d.poItems.toLocaleString(), d.poCbm.toFixed(2)]);
    });
    if (tableRows.length === 1) tableRows.push([todayDisplay, '0', '0', '0.00']);
    const chartUrl = 'https://quickchart.io/chart?width=520&height=480&c=' + encodeURIComponent(JSON.stringify({
      type: 'bar',
      data: {
        labels: dateRows.slice(0, 10).map(x => x.date.slice(5)),
        datasets: [
          { label: 'PO Qty', data: dateRows.slice(0, 10).map(x => x.poQty), backgroundColor: '#2563eb' }
        ]
      },
      options: { plugins: { legend: { display: false }, title: { display: true, text: 'Expected PO Qty by Date' } } }
    }));
    return renderDashboardSlideToPngBase64_({
      cacheKey: 'png_po_v3_' + todayStr,
      title: 'WAREHOUSE MONTHLY PO FORECAST DASHBOARD',
      subtitle: `All Warehouses • PO Only • Month: ${currentMonth} • Report Date: ${todayDisplay}`,
      bannerColor: '#0f172a',
      kpis: [
        { label: 'Total PO Qty', value: totalQty.toLocaleString(), sub: 'Monthly PO forecast volume', color: '#2563eb' },
        { label: 'Total Expected CBM', value: totalCbm.toFixed(2), sub: 'Monthly PO cubic meters', color: '#10b981' },
        { label: 'Total ASN Records', value: totalAsn.toLocaleString(), sub: 'Unique PO inbound ASNs', color: '#f59e0b' },
        { label: 'Unique PO Orders', value: totalOrders.toLocaleString(), sub: 'Purchase orders only', color: '#8b5cf6' }
      ],
      tableRows: tableRows,
      chartUrl: chartUrl
    });
  };
  return { text: lines.join('\n'), getImage };
}

function buildFullDailyReportText_() {
  const tz = Session.getScriptTimeZone() || 'Asia/Manila';
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const todayDisplay = Utilities.formatDate(now, tz, 'MM/dd/yyyy');
  const inbound = getInboundOperationsByDate_(todayStr);
  const staff = getStaffHeadcountData(false);
  const mti = getMtiData(false);
  const po = getPoForecastData(false);
  const pallets = getPalletData(false);
  const reportLines = [
    `📊 WAREHOUSE DAILY REPORT (${todayDisplay})`,
    `Generated: ${inbound.refreshedAt}`,
    ``,
    `📦 INBOUND OPERATIONS (${todayDisplay})`
  ];
  if (inbound.fresh.totals.asnCount === 0 && inbound.mt.totals.asnCount === 0) {
    reportLines.push(`• No receiving activity recorded yet for today (${todayDisplay}).`);
  } else {
    reportLines.push(
      `• Fresh ASNs: ${inbound.fresh.totals.asnCount} (Received: ${inbound.fresh.totals.received.toLocaleString()} / ${inbound.fresh.totals.expected.toLocaleString()})`,
      `• MT ASNs: ${inbound.mt.totals.asnCount} (Putaway: ${inbound.mt.totals.putaway.toLocaleString()} / ${inbound.mt.totals.expected.toLocaleString()})`,
      `• Putaway Remarks: ${inbound.putawayProductivity.totalTrue} TRUE | ${inbound.putawayProductivity.totalFalse} FALSE`
    );
  }
  const palletRecords = pallets.records || [];
  let totalPallets = 0, pulledOutPallets = 0, pendingPallets = 0, todayPallets = 0;
  const pendingByWh = new Map();
  palletRecords.forEach(r => {
    const cnt = Number(r.palletCount) || 0;
    const rem = String(r.remarks || '').toLowerCase();
    totalPallets += cnt;
    if (rem === 'pulled out') pulledOutPallets += cnt;
    else if (rem === 'pending') {
      pendingPallets += cnt;
      pendingByWh.set(r.originWh, (pendingByWh.get(r.originWh) || 0) + cnt);
    }
    if (bot_normalizeDateStr_(r.dateOfArrival, tz) === todayStr) todayPallets += cnt;
  });
  const pullOutPct = totalPallets > 0 ? ((pulledOutPallets / totalPallets) * 100).toFixed(1) : '0.0';
  reportLines.push(
    ``,
    `🪵 PALLET MONITORING (INBOUND)`,
    `• Overall Pallets: ${totalPallets.toLocaleString()} Received | ${pulledOutPallets.toLocaleString()} Pulled Out (${pullOutPct}%) | ${pendingPallets.toLocaleString()} Unclaimed`,
    `• Arrived Today (${todayDisplay}): ${todayPallets.toLocaleString()} Pallets`
  );
  if (pendingByWh.size > 0) {
    const pendingBreakdown = Array.from(pendingByWh.entries())
      .sort((a, b) => b[1] - a[1])
      .map(([wh, count]) => `${wh}: ${count.toLocaleString()}`)
      .join(' | ');
    reportLines.push(`• Unclaimed by Origin WH: ${pendingBreakdown}`);
  }
  if (staff.records && staff.records.length > 0) {
    let targetDate = todayStr;
    if (!staff.records.some(r => r.date === todayStr)) {
      targetDate = staff.records[0].date;
    }
    const targetDisplay = bot_formatDisplayDate_(targetDate);
    const inboundToday = staff.records.filter(r => r.date === targetDate && r.team === 'Inbound');
    if (inboundToday.length > 0) {
      const inSet = new Set(), outSet = new Set();
      inboundToday.forEach(r => {
        r.inNames.forEach(n => inSet.add(n));
        r.outNames.forEach(n => outSet.add(n));
      });
      if (inSet.size > 0 || outSet.size > 0) {
        reportLines.push(
          ``,
          `👷 STAFF HEADCOUNT - INBOUND (${targetDisplay})`,
          `• SCAN_IN: ${inSet.size} | SCAN_OUT: ${outSet.size} | Active: ${inSet.size - outSet.size}`
        );
      }
    }
  }
  const mtRows = (mti.rows || []).map(r => ({
    ...r,
    normDate: bot_normalizeDateStr_(r.Booking_Date || r.IDate, tz)
  })).filter(r => r.normDate !== '');
  const mtTodayRows = mtRows.filter(r => r.normDate === todayStr);
  const mtFutureRows = mtRows.filter(r => r.normDate > todayStr);
  reportLines.push(``, `🚚 MT FORECAST (${todayDisplay})`);
  if (mtTodayRows.length > 0) {
    const mtSkus = new Set(mtTodayRows.map(r => r.mt_sku_id).filter(Boolean)).size;
    const mtQty = mtTodayRows.reduce((s, r) => s + (Number(r.QTY) || 0), 0);
    const mtCbm = mtTodayRows.reduce((s, r) => s + (Number(r.Est_CBM) || 0), 0);
    reportLines.push(`• Expected Today: ${mtSkus.toLocaleString()} Unique SKUs | QTY: ${mtQty.toLocaleString()} | Est. CBM: ${mtCbm.toFixed(2)}`);
  } else {
    reportLines.push(`• No MT forecast found for today (${todayDisplay}).`);
  }
  if (mtFutureRows.length > 0) {
    const futureByDate = new Map();
    mtFutureRows.forEach(r => {
      if (!futureByDate.has(r.normDate)) futureByDate.set(r.normDate, { qty: 0, cbm: 0 });
      const item = futureByDate.get(r.normDate);
      item.qty += (Number(r.QTY) || 0);
      item.cbm += (Number(r.Est_CBM) || 0);
    });
    reportLines.push(`• Upcoming expected MT deliveries:`);
    Array.from(futureByDate.keys()).sort().forEach(dt => {
      const info = futureByDate.get(dt);
      reportLines.push(`   - ${dt}: Expected QTY: ${info.qty.toLocaleString()} | Est. CBM: ${info.cbm.toFixed(2)}`);
    });
  }
  const allForecastRecords = po.records || [];
  const poRecords = allForecastRecords.filter(r => String(r.type || '').trim().toUpperCase() === 'PO');
  const poTodayRows = poRecords.filter(r => r.expectedDate === todayStr);
  const poFutureRows = poRecords.filter(r => r.expectedDate > todayStr);
  reportLines.push(``, `📈 PO FORECAST (${todayDisplay})`);
  if (poTodayRows.length > 0) {
    const poQty = poTodayRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const poItems = poTodayRows.length;
    const poOrders = new Set(poTodayRows.map(r => r.order).filter(Boolean)).size;
    const poCbm = poTodayRows.reduce((s, r) => s + (Number(r.cbm) || 0), 0);
    reportLines.push(`• Expected Today: PO Qty: ${poQty.toLocaleString()} | Items/Records: ${poItems.toLocaleString()} | Orders: ${poOrders.toLocaleString()} | Est. CBM: ${poCbm.toFixed(2)}`);
  } else {
    reportLines.push(`• No PO forecast found for today (${todayDisplay}).`);
  }
  if (poFutureRows.length > 0) {
    const futurePoByDate = new Map();
    poFutureRows.forEach(r => {
      if (!futurePoByDate.has(r.expectedDate)) {
        futurePoByDate.set(r.expectedDate, { qty: 0, items: 0, orders: new Set(), cbm: 0 });
      }
      const item = futurePoByDate.get(r.expectedDate);
      item.qty += (Number(r.qty) || 0);
      item.items += 1;
      if (r.order) item.orders.add(r.order);
      item.cbm += (Number(r.cbm) || 0);
    });
    reportLines.push(`• Upcoming expected PO deliveries:`);
    Array.from(futurePoByDate.keys()).sort().forEach(dt => {
      const info = futurePoByDate.get(dt);
      reportLines.push(`   - ${dt}: PO Qty: ${info.qty.toLocaleString()} | Items/Records: ${info.items.toLocaleString()} | Orders: ${info.orders.size.toLocaleString()} | Est. CBM: ${info.cbm.toFixed(2)}`);
    });
  }

  const miRecords = allForecastRecords.filter(r => String(r.type || '').trim().toUpperCase() === 'MI');
  const miTodayRows = miRecords.filter(r => r.expectedDate === todayStr);
  const miFutureRows = miRecords.filter(r => r.expectedDate > todayStr);
  reportLines.push(``, `📥 MI FORECAST (${todayDisplay})`);
  if (miTodayRows.length > 0) {
    const miQty = miTodayRows.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const miItems = miTodayRows.length;
    const miOrders = new Set(miTodayRows.map(r => r.order).filter(Boolean)).size;
    const miCbm = miTodayRows.reduce((s, r) => s + (Number(r.cbm) || 0), 0);
    reportLines.push(`• Expected Today: MI Qty: ${miQty.toLocaleString()} | Items/Records: ${miItems.toLocaleString()} | Orders: ${miOrders.toLocaleString()} | Est. CBM: ${miCbm.toFixed(2)}`);
  } else {
    reportLines.push(`• No MI forecast found for today (${todayDisplay}).`);
  }
  if (miFutureRows.length > 0) {
    const futureMiByDate = new Map();
    miFutureRows.forEach(r => {
      if (!futureMiByDate.has(r.expectedDate)) {
        futureMiByDate.set(r.expectedDate, { qty: 0, items: 0, orders: new Set(), cbm: 0 });
      }
      const item = futureMiByDate.get(r.expectedDate);
      item.qty += (Number(r.qty) || 0);
      item.items += 1;
      if (r.order) item.orders.add(r.order);
      item.cbm += (Number(r.cbm) || 0);
    });
    reportLines.push(`• Upcoming expected MI deliveries:`);
    Array.from(futureMiByDate.keys()).sort().forEach(dt => {
      const info = futureMiByDate.get(dt);
      reportLines.push(`   - ${dt}: MI Qty: ${info.qty.toLocaleString()} | Items/Records: ${info.items.toLocaleString()} | Orders: ${info.orders.size.toLocaleString()} | Est. CBM: ${info.cbm.toFixed(2)}`);
    });
  }
  return reportLines.join('\n');
}

function routeBotMentionCommand_(rawText) {
  const cleanText = String(rawText || '')
    .replace(/<[^>]*>/g, ' ')
    .replace(/@inbound\s*update/gi, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  const tz = Session.getScriptTimeZone() || 'Asia/Manila';
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const todayDisplay = Utilities.formatDate(now, tz, 'MM/dd/yyyy');
  if (cleanText.includes('staff') || cleanText.includes('headcount') || cleanText.includes('attendance')) {
    let selectedTeam = 'Inbound';
    if (cleanText.includes('all')) {
      selectedTeam = 'ALL';
    } else if (cleanText.includes('return inbound') || cleanText.includes('return')) {
      selectedTeam = 'Return Inbound';
    } else if (cleanText.includes('inventory')) {
      selectedTeam = 'Inventory';
    } else if (cleanText.includes('move transfer') || cleanText.includes('transfer')) {
      selectedTeam = 'Move Transfer';
    } else if (cleanText.includes('outbound')) {
      selectedTeam = 'Outbound';
    } else if (cleanText.includes('others') || cleanText.includes('other')) {
      selectedTeam = 'Others';
    } else if (cleanText.includes('inbound')) {
      selectedTeam = 'Inbound';
    }
    return buildStaffHeadcountReport_(tz, now, todayStr, todayDisplay, selectedTeam);
  }
  if (cleanText.includes('putaway')) {
    const requestedDateIso = bot_extractDateFromCommand_(cleanText);
    return buildPutawaySummaryReport_(tz, now, todayStr, todayDisplay, requestedDateIso);
  }
  if (cleanText.includes('fresh')) {
    const requestedDateIso = bot_extractDateFromCommand_(cleanText);
    return buildInboundFreshReport_(tz, now, todayStr, todayDisplay, requestedDateIso);
  }
  if (cleanText.includes('mti') || /\bmt\b/.test(cleanText)) {
    const requestedDateIso = bot_extractDateFromCommand_(cleanText);
    return buildInboundMtiReport_(tz, now, todayStr, todayDisplay, requestedDateIso);
  }
  if (cleanText.includes('operation')) {
    const requestedDateIso = bot_extractDateFromCommand_(cleanText);
    return buildInboundOpsReport_(tz, now, todayStr, todayDisplay, requestedDateIso);
  }
  if (cleanText.includes('pallet')) {
    return buildPalletMonitoringReport_(tz, now, todayStr, todayDisplay);
  }
  if (cleanText.includes('mt forecast')) {
    return buildMtForecastReport_(tz, now, todayStr, todayDisplay);
  }
  if (cleanText.includes('po forecast') || /\bpo\b/.test(cleanText)) {
    return buildPoForecastReport_(tz, now, todayStr, todayDisplay);
  }
  if (cleanText.includes('all') || cleanText.includes('full')) {
    return { text: buildFullDailyReportText_(), getImage: null };
  }
  return {
    text: [
      `🤖 Inbound Update Commands:`,
      `• @Inbound Update Operations (Includes Putaway Summary)`,
      `• @Inbound Update Operations MM/DD/YYYY (Includes Putaway Summary)`,
      `• @Inbound Update Operations Fresh [MM/DD/YYYY] (Includes Putaway Summary)`,
      `• @Inbound Update Operations MTI [MM/DD/YYYY] (Includes Putaway Summary)`,
      `• @Inbound Update Putaway`,
      `• @Inbound Update Staff Headcount (Inbound Default)`,
      `• @Inbound Update Staff Headcount All`,
      `• @Inbound Update Staff Headcount Return Inbound`,
      `• @Inbound Update Staff Headcount Inventory`,
      `• @Inbound Update Staff Headcount Move Transfer`,
      `• @Inbound Update Staff Headcount Outbound`,
      `• @Inbound Update Staff Headcount Others`,
      `• @Inbound Update Pallet Monitoring`,
      `• @Inbound Update MT Forecast`,
      `• @Inbound Update PO Forecast`,
      `• @Inbound Update All`
    ].join('\n'),
    getImage: null
  };
}

function processBotBridgeQueue() {
  if (!BRIDGE_SHEET_ID) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return;
  const startTime = Date.now();
  try {
    const ss = hub_openSpreadsheet_(BRIDGE_SHEET_ID);
    const sheet = ss.getSheets()[0];
    while (Date.now() - startTime < 52000) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 1) {
        const data = sheet.getRange(1, 1, lastRow, 4).getValues();
        for (let i = 0; i < data.length; i++) {
          const groupId = String(data[i][1] || '').trim();
          const rawText = String(data[i][2] || '').trim();
          const status = String(data[i][3] || '').trim();
          if (status === 'PENDING' && groupId) {
            sheet.getRange(i + 1, 4).setValue('PROCESSING');
            SpreadsheetApp.flush();
            const result = routeBotMentionCommand_(rawText);
            if (result && result.text) {
              sendSeaTalkAppGroupMessage_(groupId, result.text);
              if (typeof result.getImages === 'function') {
                const imgs = result.getImages() || [];
                imgs.forEach(imgB64 => {
                  if (imgB64) sendSeaTalkAppGroupImage_(groupId, imgB64);
                });
              } else if (typeof result.getImage === 'function') {
                const imgB64 = result.getImage();
                if (imgB64) {
                  sendSeaTalkAppGroupImage_(groupId, imgB64);
                }
              }
            }
            sheet.getRange(i + 1, 4).setValue('DONE');
            SpreadsheetApp.flush();
          }
        }
      }
      Utilities.sleep(4000);
    }
  } catch (err) {
    Logger.log('Bridge Queue Error: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('OK');
    }
    const body = JSON.parse(e.postData.contents);
    if (body.event_type === 'event_verification' && body.event && body.event.seatalk_challenge) {
      return ContentService.createTextOutput(
        JSON.stringify({ seatalk_challenge: body.event.seatalk_challenge })
      ).setMimeType(ContentService.MimeType.JSON);
    }
    if (body.event_type === 'new_mentioned_message_received_from_group_chat' && body.event) {
      const groupId = body.event.group_id;
      const msg = body.event.message || {};
      const rawText = (msg.text && (msg.text.plain_text || msg.text.content)) || '';
      const result = routeBotMentionCommand_(rawText);
      if (groupId && result && result.text) {
        sendSeaTalkAppGroupMessage_(groupId, result.text);
        if (typeof result.getImages === 'function') {
          const imgs = result.getImages() || [];
          imgs.forEach(imgB64 => {
            if (imgB64) sendSeaTalkAppGroupImage_(groupId, imgB64);
          });
        } else if (typeof result.getImage === 'function') {
          const imgB64 = result.getImage();
          if (imgB64) sendSeaTalkAppGroupImage_(groupId, imgB64);
        }
      }
    }
    return ContentService.createTextOutput('OK');
  } catch (err) {
    Logger.log('doPost Error: ' + err.message);
    return ContentService.createTextOutput('OK');
  }
}

let SEATALK_TOKEN_MEMO = null;
function getSeaTalkAppAccessToken_() {
  if (SEATALK_TOKEN_MEMO) return SEATALK_TOKEN_MEMO;
  const tokenRes = UrlFetchApp.fetch('https://openapi.seatalk.io/auth/app_access_token', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      app_id: SEATALK_APP_ID,
      app_secret: SEATALK_APP_SECRET
    }),
    muteHttpExceptions: true
  });
  const tokenData = JSON.parse(tokenRes.getContentText());
  if (!tokenData.app_access_token) {
    throw new Error('Failed to get SeaTalk app_access_token: ' + tokenRes.getContentText());
  }
  SEATALK_TOKEN_MEMO = tokenData.app_access_token;
  return SEATALK_TOKEN_MEMO;
}

function sendSeaTalkAppGroupMessage_(groupId, content) {
  const token = getSeaTalkAppAccessToken_();
  const msgRes = UrlFetchApp.fetch('https://openapi.seatalk.io/messaging/v2/group_chat', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      group_id: groupId,
      message: {
        tag: 'text',
        text: { format: 1, content: content }
      }
    }),
    muteHttpExceptions: true
  });
  Logger.log('SeaTalk Text Reply: ' + msgRes.getContentText());
}

function sendSeaTalkAppGroupImage_(groupId, base64Png) {
  const token = getSeaTalkAppAccessToken_();
  const imgRes = UrlFetchApp.fetch('https://openapi.seatalk.io/messaging/v2/group_chat', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      group_id: groupId,
      message: {
        tag: 'image',
        image: { content: base64Png }
      }
    }),
    muteHttpExceptions: true
  });
  Logger.log('SeaTalk Image Reply: ' + imgRes.getContentText());
}

function sendScheduledSeaTalkReport() {
  try {
    const fullContent = buildFullDailyReportText_();
    const payload = {
      tag: 'text',
      text: {
        format: 1,
        content: fullContent
      }
    };
    const options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
    const response = UrlFetchApp.fetch(SEATALK_WEBHOOK_URL, options);
    const statusCode = response.getResponseCode();
    const resText = response.getContentText();
    Logger.log('SeaTalk HTTP ' + statusCode + ': ' + resText);
    if (statusCode >= 200 && statusCode < 300) {
      return { success: true, message: 'Daily report (including Pallet Monitoring) successfully sent to SeaTalk!' };
    } else {
      throw new Error('SeaTalk API returned HTTP ' + statusCode + ': ' + resText);
    }
  } catch (err) {
    Logger.log('Failed to send SeaTalk report: ' + err.message);
    throw new Error(err.message);
  }
}
