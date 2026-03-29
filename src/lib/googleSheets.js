const STAGE_TO_STATUS = {
  'Closed Won': 'Confirmed',
  Negotiation: 'In Negotiation',
  Qualified: 'Qualified',
  Unqualified: 'Unqualified',
  'Closed Lost': 'Cancelled',
};

function toNumber(value) {
  if (typeof value === 'number') return value;
  if (typeof value !== 'string') return 0;
  const cleaned = value.replace(/[^0-9.-]+/g, '');
  const n = Number.parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function normalizeHeader(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function mapStageToStatus(stage) {
  const s = String(stage || '').trim();
  const key = Object.keys(STAGE_TO_STATUS).find(
    (k) => k.toLowerCase() === s.toLowerCase()
  );
  return key ? STAGE_TO_STATUS[key] : 'In Negotiation';
}

async function fetchSheetTitle({ sheetId, apiKey, signal }) {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}?fields=sheets.properties.title&key=${encodeURIComponent(apiKey)}`;

  const res = await fetch(url, { signal });
  if (!res.ok) {
    throw new Error(`Failed to fetch sheet metadata (${res.status})`);
  }
  const json = await res.json();
  const title = json?.sheets?.[0]?.properties?.title;
  if (!title) throw new Error('Could not determine sheet tab name');
  return title;
}

/** Resolve sheet tab name by gid (sheetId) from spreadsheet metadata to avoid encoding issues with special chars in names. */
async function fetchSheetTitleByGid({ sheetId, apiKey, gid, signal }) {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}?fields=sheets.properties(sheetId,title)&key=${encodeURIComponent(apiKey)}`;

  const res = await fetch(url, { signal });
  if (!res.ok) {
    const errBody = await res.text();
    console.error('[Google Sheets] Metadata fetch failed:', res.status, url, errBody);
    throw new Error(`Failed to fetch sheet metadata (${res.status})`);
  }
  const json = await res.json();
  const targetId = typeof gid === 'string' ? parseInt(gid, 10) : gid;
  const sheet = json?.sheets?.find(
    (s) => s.properties && Number(s.properties.sheetId) === targetId
  );
  const title = sheet?.properties?.title;
  if (!title) throw new Error(`Could not find sheet with gid ${gid}`);
  return title;
}

async function fetchSheetValues({ sheetId, apiKey, tabName, signal }) {
  const escapedName = tabName.replaceAll("'", "''");
  const range = `'${escapedName}'!A1:ZZ`;
  const encodedRange = encodeURIComponent(range);
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}/values/${encodedRange}?majorDimension=ROWS&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING&key=${encodeURIComponent(
    apiKey
  )}`;

  console.log('[Google Sheets] Fetching values URL:', url);

  const res = await fetch(url, { signal });
  if (!res.ok) {
    const errBody = await res.text();
    console.error('[Google Sheets] Values fetch failed:', res.status, errBody);
    throw new Error(`Failed to fetch sheet values (${res.status}): ${errBody || res.statusText}`);
  }
  const json = await res.json();
  const values = Array.isArray(json?.values) ? json.values : [];
  console.log('[Google Sheets] Loaded', values.length, 'rows');
  return values;
}

/** Same range as values, but cells return formulas (needed to read HYPERLINK URLs from column T). */
async function fetchSheetFormulas({ sheetId, apiKey, tabName, signal }) {
  const escapedName = tabName.replaceAll("'", "''");
  const range = `'${escapedName}'!A1:ZZ`;
  const encodedRange = encodeURIComponent(range);
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}/values/${encodedRange}?majorDimension=ROWS&valueRenderOption=FORMULA&key=${encodeURIComponent(
    apiKey
  )}`;

  const res = await fetch(url, { signal });
  if (!res.ok) {
    const errBody = await res.text();
    console.error('[Google Sheets] Formula fetch failed:', res.status, errBody);
    throw new Error(`Failed to fetch sheet formulas (${res.status}): ${errBody || res.statusText}`);
  }
  const json = await res.json();
  return Array.isArray(json?.values) ? json.values : [];
}

/** Extract URL from =HYPERLINK("https://...", "label") or plain URL string. */
function parseHyperlinkUrlFromFormula(formula) {
  if (formula == null || formula === '') return '';
  const s = String(formula).trim();
  if (!s) return '';
  if (/^https?:\/\//i.test(s)) return s;

  const dquote = /HYPERLINK\s*\(\s*"((?:[^"]|"")*)"/i;
  const squote = /HYPERLINK\s*\(\s*'((?:[^']|'')*)'/i;
  let m = s.match(dquote);
  if (m) return m[1].replace(/""/g, '"');
  m = s.match(squote);
  if (m) return m[1].replace(/''/g, "'");
  return '';
}

function parsePlainHttpUrl(cell) {
  if (cell == null || cell === '') return '';
  const s = String(cell).trim();
  return /^https?:\/\//i.test(s) ? s : '';
}

async function fetchSheetValuesWithToken({ sheetId, accessToken, tabName, signal }) {
  const range = `'${tabName.replaceAll("'", "''")}'!A1:ZZ`;
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}/values/${encodeURIComponent(range)}?majorDimension=ROWS&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` },
    signal,
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error?.message || `Failed to fetch sheet values (${res.status})`);
  }
  const json = await res.json();
  return Array.isArray(json?.values) ? json.values : [];
}

function isRowCompletelyBlank(row) {
  if (!row || row.length === 0) return true;
  return row.every((cell) => {
    if (cell == null || cell === '') return true;
    return String(cell).trim() === '';
  });
}

function snapshotDateToTs(value) {
  if (value == null || value === '') return 0;
  const s = String(value).trim();
  if (!s) return 0;
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? 0 : d.getTime();
}

/** Normalize Subscription ID so live/history/number cells match the same logical id. */
function normalizeSubscriptionId(value) {
  if (value == null || value === '') return '';
  if (typeof value === 'number' && Number.isFinite(value)) {
    return Number.isInteger(value) ? String(Math.trunc(value)) : String(value);
  }
  let s = String(value).trim().replace(/\s+/g, ' ');
  if (!s) return '';
  const asNum = Number(s);
  if (s !== '' && Number.isFinite(asNum) && !/[a-z]/i.test(s)) {
    return Number.isInteger(asNum) ? String(Math.trunc(asNum)) : String(asNum);
  }
  return s;
}

function normalizeEndUserForKey(name) {
  return String(name || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function normalizeRenewalForKey(renewalDate) {
  const s = String(renewalDate || '').trim();
  if (!s) return '';
  const d = new Date(s);
  if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  return s.toLowerCase();
}

function normalizeArrForKey(arr) {
  const n = toNumber(arr);
  return String(Math.round(n * 100) / 100);
}

/**
 * Single dedupe key per row: Subscription ID when present; else End User + Renewal Date + ARR TTM.
 */
function rowDedupeKey(rec) {
  if (rec.subscriptionId) return `sub:${rec.subscriptionId}`;
  const user = normalizeEndUserForKey(rec.name);
  const renewal = normalizeRenewalForKey(rec.renewalDate);
  const arr = normalizeArrForKey(rec.arr);
  return `cmp:${user}|${renewal}|${arr}`;
}

/** Within one source (live): one row per key; later rows win (sheet order / freshest row). */
function dedupeRecordsLastWins(records) {
  const map = new Map();
  for (const rec of records) {
    map.set(rowDedupeKey(rec), rec);
  }
  return Array.from(map.values());
}

/** Within history: one row per key; newest Snapshot Date wins. */
function dedupeHistoryRecordsByKeyAndSnapshot(records) {
  const byKey = new Map();
  for (const rec of records) {
    const key = rowDedupeKey(rec);
    const existing = byKey.get(key);
    if (!existing) {
      byKey.set(key, rec);
      continue;
    }
    if (snapshotDateToTs(rec.snapshotDate) >= snapshotDateToTs(existing.snapshotDate)) {
      byKey.set(key, rec);
    }
  }
  return Array.from(byKey.values());
}

/** Column T (1-based) = index 19 in zero-based row arrays — Pipeline History cancellation analysis links. */
const PIPELINE_HISTORY_ANALYSIS_COL_INDEX = 19;

/**
 * Parse one sheet's rows into internal records (with subscriptionId, snapshotDate for merge).
 * @param {Array<Array>} formulaRows — optional; same shape as rows, from valueRenderOption=FORMULA (history tab).
 */
function parseAccountSheetRows(rows, sourceTag, formulaRows = null) {
  if (!rows || rows.length < 2) return [];

  const headerRow = rows[0].map(normalizeHeader);
  const idx = (name) => headerRow.indexOf(normalizeHeader(name));

  const iCustomer = idx('End User');
  const iArr = idx('ARR TTM');
  const iRenewal = idx('Renewal Date');
  const iStage = idx('Stage');
  const iNotes = idx('Opp Summary');
  const iOwner = idx('Account Owner');
  const iQuarter = idx('Quarter');
  const iClassWise = idx('Class Wise');
  const iAccountIdHeader = idx('Account ID');
  const iOppIdHeader =
    idx('Opp ID') !== -1 ? idx('Opp ID') : idx('Opportunity ID');
  const iSub =
    idx('Subscription ID') !== -1
      ? idx('Subscription ID')
      : idx('Subscription Id');

  const iSnapshot = idx('Snapshot Date');

  const iAnalysisCol =
    sourceTag === 'history'
      ? headerRow.indexOf(normalizeHeader('Cancellation Analysis')) !== -1
        ? headerRow.indexOf(normalizeHeader('Cancellation Analysis'))
        : PIPELINE_HISTORY_ANALYSIS_COL_INDEX
      : -1;

  const records = [];
  for (let r = 1; r < rows.length; r += 1) {
    const row = rows[r] || [];
    if (isRowCompletelyBlank(row)) continue;

    const customer = row[iCustomer] ?? '';
    if (!String(customer).trim()) continue;

    let cancellationAnalysisUrl = '';
    if (sourceTag === 'history' && iAnalysisCol >= 0) {
      const fRow = formulaRows && formulaRows[r] ? formulaRows[r] : [];
      const formulaCell = fRow[iAnalysisCol];
      const rawVal = row[iAnalysisCol];
      cancellationAnalysisUrl =
        parseHyperlinkUrlFromFormula(formulaCell) ||
        parsePlainHttpUrl(rawVal) ||
        '';
    }

    const subscriptionId = normalizeSubscriptionId(
      iSub !== -1 && row[iSub] != null ? row[iSub] : ''
    );
    const snapshotDate =
      iSnapshot !== -1 && row[iSnapshot] != null ? String(row[iSnapshot]) : '';

    const arr = toNumber(row[iArr]);
    const renewalDate = row[iRenewal] ? String(row[iRenewal]) : '';
    const stage = row[iStage] ? String(row[iStage]) : '';
    const status = mapStageToStatus(stage);
    const notes = row[iNotes] ? String(row[iNotes]) : '';
    const owner = row[iOwner] ? String(row[iOwner]) : '';
    const quarter = iQuarter !== -1 && row[iQuarter] ? String(row[iQuarter]) : '';
    const classWise =
      iClassWise !== -1 && row[iClassWise] ? String(row[iClassWise]) : '';
    const rawAccountId =
      iAccountIdHeader !== -1 && row[iAccountIdHeader]
        ? String(row[iAccountIdHeader]).trim()
        : row[18]
          ? String(row[18]).trim()
          : '';
    const rawOppId =
      iOppIdHeader !== -1 && row[iOppIdHeader]
        ? String(row[iOppIdHeader]).trim()
        : '';
    const accountId = rawAccountId || '';
    const opportunityId = rawOppId || '';

    records.push({
      subscriptionId,
      snapshotDate,
      name: String(customer),
      owner,
      arr,
      renewalDate,
      status,
      notes,
      stage,
      quarter,
      classWise,
      accountId,
      opportunityId,
      cancellationAnalysisUrl,
      _sourceTag: sourceTag,
    });
  }
  return records;
}

function recordToAccount(rec, idSuffix) {
  return {
    id: `${rec.name}-${idSuffix}`,
    name: rec.name,
    owner: rec.owner,
    arr: rec.arr,
    renewalDate: rec.renewalDate,
    status: rec.status,
    notes: rec.notes,
    stage: rec.stage,
    quarter: rec.quarter,
    classWise: rec.classWise,
    accountId: rec.accountId,
    opportunityId: rec.opportunityId,
    cancellationAnalysisUrl: rec.cancellationAnalysisUrl || '',
  };
}

async function resolveLiveTabName({ sheetId, apiKey, signal }) {
  const sheetGid = process.env.REACT_APP_GOOGLE_SHEET_GID;
  const tabOverride = process.env.REACT_APP_GOOGLE_SHEET_TAB;
  const tabLive = process.env.REACT_APP_GOOGLE_SHEET_TAB_LIVE;

  if (sheetGid) {
    const title = await fetchSheetTitleByGid({ sheetId, apiKey, gid: sheetGid, signal });
    console.log('[Google Sheets] Live tab resolved by gid', sheetGid, '->', title);
    return title;
  }
  if (tabLive && tabLive.trim()) return tabLive.trim();
  if (tabOverride && tabOverride.trim()) return tabOverride.trim();
  return fetchSheetTitle({ sheetId, apiKey, signal });
}

/**
 * Loads live + Pipeline History tabs, merges with Subscription ID dedupe (live wins).
 * @returns {{ accounts: Array, mergeStats: { liveCount: number, historyCount: number, total: number } }}
 */
export async function loadAccountsFromGoogleSheet({ signal } = {}) {
  const apiKey = process.env.REACT_APP_GOOGLE_API_KEY;
  const sheetId = process.env.REACT_APP_GOOGLE_SHEET_ID;
  const historyTab =
    (process.env.REACT_APP_GOOGLE_SHEET_TAB_HISTORY || 'Pipeline History').trim();

  if (!apiKey) {
    throw new Error(
      'Missing REACT_APP_GOOGLE_API_KEY. Add it to your .env and restart the dev server.'
    );
  }
  if (!sheetId) {
    throw new Error(
      'Missing REACT_APP_GOOGLE_SHEET_ID. Add it to your .env and restart the dev server.'
    );
  }

  const liveTabName = await resolveLiveTabName({ sheetId, apiKey, signal });

  const [liveResult, historyResult, historyFormulasResult] = await Promise.allSettled([
    fetchSheetValues({ sheetId, apiKey, tabName: liveTabName, signal }),
    fetchSheetValues({ sheetId, apiKey, tabName: historyTab, signal }),
    fetchSheetFormulas({ sheetId, apiKey, tabName: historyTab, signal }),
  ]);

  if (liveResult.status === 'rejected') {
    throw new Error(
      liveResult.reason instanceof Error
        ? liveResult.reason.message
        : String(liveResult.reason)
    );
  }

  const liveRows = liveResult.value;
  let historyRows = [];
  if (historyResult.status === 'fulfilled') {
    historyRows = historyResult.value;
  } else {
    console.warn(
      '[Google Sheets] Pipeline History tab failed (using live only):',
      historyResult.reason
    );
  }

  let historyFormulaRows = null;
  if (historyFormulasResult.status === 'fulfilled') {
    historyFormulaRows = historyFormulasResult.value;
  } else {
    console.warn(
      '[Google Sheets] Pipeline History formula fetch failed (Cancellation Analysis links may be missing):',
      historyFormulasResult.reason
    );
  }

  const liveRecords = parseAccountSheetRows(liveRows, 'live');
  const historyRaw = parseAccountSheetRows(historyRows, 'history', historyFormulaRows);

  const liveDeduped = dedupeRecordsLastWins(liveRecords);
  const historyDeduped = dedupeHistoryRecordsByKeyAndSnapshot(historyRaw);

  const mergedRecs = new Map();
  for (const rec of liveDeduped) {
    mergedRecs.set(rowDedupeKey(rec), { ...rec });
  }
  for (const rec of historyDeduped) {
    const key = rowDedupeKey(rec);
    if (!mergedRecs.has(key)) {
      mergedRecs.set(key, { ...rec });
      continue;
    }
    const existing = mergedRecs.get(key);
    const hUrl = (rec.cancellationAnalysisUrl || '').trim();
    const eUrl = (existing.cancellationAnalysisUrl || '').trim();
    if (hUrl && !eUrl) {
      existing.cancellationAnalysisUrl = hUrl;
    }
  }

  let idCounter = 0;
  const accounts = Array.from(mergedRecs.values()).map((rec) => {
    idCounter += 1;
    return recordToAccount(rec, `m-${idCounter}`);
  });
  const mergeStats = {
    liveCount: liveRecords.length,
    historyCount: historyRaw.length,
    total: accounts.length,
  };

  console.log(
    '[Google Sheets] Dedupe:',
    `live feed ${liveRecords.length} rows, history ${historyRaw.length} rows, after deduplication ${accounts.length} rows`,
    `(live unique keys ${liveDeduped.length}, history unique keys ${historyDeduped.length})`
  );

  return { accounts, mergeStats };
}

const MANUAL_PIPELINE_TAB = 'Manual Pipeline';

/** Calendar quarter label from renewal/close date (e.g. Q2 2026). */
function quarterLabelFromRenewalDate(dateStr) {
  if (!dateStr || typeof dateStr !== 'string') return '';
  const d = new Date(dateStr.trim());
  if (Number.isNaN(d.getTime())) return '';
  const q = Math.floor(d.getMonth() / 3) + 1;
  return `Q${q} ${d.getFullYear()}`;
}

/** Legacy A–J: no Quarter column (fallback when headers are missing). */
const MANUAL_COL_LEGACY = {
  customer: 0,
  arr: 1,
  renewal: 2,
  stage: 3,
  product: 4,
  service: 5,
  notes: 6,
  accountOwner: 7,
  created: 8,
  createdBy: 9,
};

/** A–K: Quarter between ARR Estimated and Renewal Date. */
const MANUAL_COL_NEW = {
  customer: 0,
  arr: 1,
  quarter: 2,
  renewal: 3,
  stage: 4,
  product: 5,
  service: 6,
  notes: 7,
  accountOwner: 8,
  created: 9,
  createdBy: 10,
};

/** USER_ENTERED: leading apostrophe stores value as plain text (avoids date churn / stray merges). */
function sheetsUserEnteredPlainText(value) {
  const s = String(value ?? '');
  if (s === '') return '';
  return `'${s.replace(/'/g, "''")}`;
}

function stripSheetsLeadingTextQuote(value) {
  const s = String(value ?? '').trim();
  if (s.startsWith("'")) return s.slice(1).replace(/''/g, "'");
  return s;
}

/**
 * If Created (I) was malformed and contains ISO timestamp + email/name concatenated, split for display.
 */
function splitMergedCreatedCell(createdRaw) {
  let created = createdRaw != null ? stripSheetsLeadingTextQuote(createdRaw).trim() : '';
  let tailCreatedBy = '';
  if (!created) return { created, createdByFromMerge: '' };

  const zIdx = created.indexOf('Z');
  if (zIdx !== -1 && zIdx < created.length - 1) {
    const afterZ = created.slice(zIdx + 1).trim();
    if (afterZ.includes('@')) {
      tailCreatedBy = afterZ;
      created = created.slice(0, zIdx + 1);
    }
  }
  return { created, createdByFromMerge: tailCreatedBy };
}

/**
 * Manual Pipeline tab header row:
 * Customer Name, ARR Estimated, Quarter, Renewal Date, Stage, Product Class, Service Type, Notes, Account Owner, Created, Created By
 * (Legacy sheets without a Quarter column are still supported.)
 */
function parseManualPipelineRows(rows) {
  if (rows.length < 2) return [];

  const headerRow = rows[0].map(normalizeHeader);
  const idx = (name) => headerRow.indexOf(normalizeHeader(name));

  let iCustomer = idx('Customer Name');
  let iArr = idx('ARR Estimated');
  let iQuarter = idx('Quarter');
  let iRenewal = idx('Renewal Date');
  let iStage = idx('Stage');
  let iProduct = idx('Product Class');
  let iService = idx('Service Type');
  let iNotes = idx('Notes');
  let iOwner = idx('Account Owner');
  let iCreated = idx('Created');
  let iCreatedBy = idx('Created By');

  /** New layout only when the header row includes a Quarter column (add it between ARR and Renewal Date). */
  const useNewLayout = iQuarter !== -1;
  const FB = useNewLayout ? MANUAL_COL_NEW : MANUAL_COL_LEGACY;

  if (iCustomer === -1) iCustomer = FB.customer;
  if (iArr === -1) iArr = FB.arr;
  if (iRenewal === -1) iRenewal = FB.renewal;
  if (iStage === -1) iStage = FB.stage;
  if (iProduct === -1) iProduct = FB.product;
  if (iService === -1) iService = FB.service;
  if (iNotes === -1) iNotes = FB.notes;
  if (iOwner === -1) iOwner = FB.accountOwner;
  if (iCreated === -1) iCreated = FB.created;
  if (iCreatedBy === -1) iCreatedBy = FB.createdBy;

  const cell = (row, i) => (i >= 0 && row[i] != null ? row[i] : '');

  const entries = [];
  for (let r = 1; r < rows.length; r += 1) {
    const row = rows[r] || [];
    const customerName = String(cell(row, iCustomer)).trim();
    if (!customerName) continue;

    let accountOwner = String(cell(row, iOwner)).trim();
    accountOwner = stripSheetsLeadingTextQuote(accountOwner);

    let created = String(cell(row, iCreated)).trim();
    let createdBy =
      iCreatedBy >= 0 ? String(cell(row, iCreatedBy)).trim() : '';

    created = stripSheetsLeadingTextQuote(created);
    createdBy = stripSheetsLeadingTextQuote(createdBy);

    const split = splitMergedCreatedCell(created);
    if (split.createdByFromMerge) {
      created = split.created;
      if (!createdBy) createdBy = split.createdByFromMerge;
    }

    const renewalDate = String(cell(row, iRenewal) ?? '').trim();
    const quarterFromSheet =
      iQuarter >= 0 ? stripSheetsLeadingTextQuote(String(cell(row, iQuarter) ?? '').trim()) : '';
    const quarter = quarterLabelFromRenewalDate(renewalDate) || quarterFromSheet;

    entries.push({
      id: `manual-${r}`,
      /** 1-based sheet row (for Sheets API update/delete). */
      sheetRow: r + 1,
      customerName,
      arrEstimated: toNumber(cell(row, iArr)),
      renewalDate,
      quarter,
      stage: String(cell(row, iStage) ?? '').trim(),
      productClass: String(cell(row, iProduct) ?? '').trim(),
      serviceType: String(cell(row, iService) ?? '').trim(),
      notes: String(cell(row, iNotes) ?? '').trim(),
      accountOwner,
      created,
      createdBy,
    });
  }
  return entries;
}

/**
 * Load Manual Pipeline rows using the public API key (same as main sheet).
 * The spreadsheet must allow the key to read this tab so entries are visible without OAuth.
 */
export async function loadManualPipelineEntries({ signal } = {}) {
  const sheetId = process.env.REACT_APP_GOOGLE_SHEET_ID;
  const apiKey = process.env.REACT_APP_GOOGLE_API_KEY;
  if (!sheetId) return [];
  if (!apiKey) {
    throw new Error(
      'Missing REACT_APP_GOOGLE_API_KEY. Manual Pipeline entries are loaded with the public API key.'
    );
  }
  const rows = await fetchSheetValues({
    sheetId,
    apiKey,
    tabName: MANUAL_PIPELINE_TAB,
    signal,
  });
  return parseManualPipelineRows(rows);
}

function buildManualPipelineRowValues(entry) {
  const created = String(entry.created || new Date().toISOString());
  const createdBy = entry.createdBy != null ? String(entry.createdBy).trim() : '';
  const renewalDate = String(entry.renewalDate ?? '');
  const quarter =
    quarterLabelFromRenewalDate(renewalDate) ||
    String(entry.quarter ?? '').trim();
  const row = [
    String(entry.customerName ?? ''),
    entry.arrEstimated ?? '',
    quarter,
    renewalDate,
    String(entry.stage ?? ''),
    String(entry.productClass ?? ''),
    String(entry.serviceType ?? ''),
    String(entry.notes ?? ''),
    String(entry.accountOwner ?? ''),
    sheetsUserEnteredPlainText(created),
    sheetsUserEnteredPlainText(createdBy),
  ];
  if (row.length !== 11) {
    throw new Error('Manual Pipeline row must have exactly 11 columns (A–K).');
  }
  return row;
}

async function getManualPipelineSheetNumericId({ spreadsheetId, accessToken, signal }) {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    spreadsheetId
  )}?fields=sheets(properties(sheetId%2Ctitle))`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` },
    signal,
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error?.message || `Failed to read sheet metadata (${res.status})`);
  }
  const json = await res.json();
  const sheet = json.sheets?.find((s) => s.properties?.title === MANUAL_PIPELINE_TAB);
  const sid = sheet?.properties?.sheetId;
  if (sid == null) {
    throw new Error(`Could not find tab "${MANUAL_PIPELINE_TAB}"`);
  }
  return sid;
}

export async function appendManualPipelineEntry(entry, { accessToken, signal } = {}) {
  const sheetId = process.env.REACT_APP_GOOGLE_SHEET_ID;
  if (!sheetId) {
    throw new Error('Missing REACT_APP_GOOGLE_SHEET_ID');
  }
  if (!accessToken) {
    throw new Error('Sign in with Google to add manual pipeline entries.');
  }

  const escapedTab = MANUAL_PIPELINE_TAB.replaceAll("'", "''");
  const range = `'${escapedTab}'!A:K`;
  const rangeEnc = encodeURIComponent(range);
  const qs = new URLSearchParams({
    valueInputOption: 'USER_ENTERED',
    insertDataOption: 'INSERT_ROWS',
  });
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    sheetId
  )}/values/${rangeEnc}:append?${qs.toString()}`;

  const row = buildManualPipelineRowValues(entry);

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${accessToken}`,
    },
    body: JSON.stringify({ majorDimension: 'ROWS', values: [row] }),
    signal,
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error?.message || `Failed to save entry (${res.status})`);
  }
}

/** `sheetRow` is 1-based (matches Google Sheets row numbers). */
export async function updateManualPipelineRow(sheetRow, entry, { accessToken, signal } = {}) {
  const spreadsheetId = process.env.REACT_APP_GOOGLE_SHEET_ID;
  if (!spreadsheetId) {
    throw new Error('Missing REACT_APP_GOOGLE_SHEET_ID');
  }
  if (!accessToken) {
    throw new Error('Sign in with Google to edit manual pipeline entries.');
  }
  if (!Number.isFinite(sheetRow) || sheetRow < 2) {
    throw new Error('Invalid sheet row for update.');
  }

  const escapedTab = MANUAL_PIPELINE_TAB.replaceAll("'", "''");
  const range = `'${escapedTab}'!A${sheetRow}:K${sheetRow}`;
  const rangeEnc = encodeURIComponent(range);
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    spreadsheetId
  )}/values/${rangeEnc}?valueInputOption=USER_ENTERED`;

  const row = buildManualPipelineRowValues(entry);

  const res = await fetch(url, {
    method: 'PUT',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${accessToken}`,
    },
    body: JSON.stringify({ majorDimension: 'ROWS', values: [row] }),
    signal,
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error?.message || `Failed to update entry (${res.status})`);
  }
}

/** `sheetRow` is 1-based. */
export async function deleteManualPipelineRow(sheetRow, { accessToken, signal } = {}) {
  const spreadsheetId = process.env.REACT_APP_GOOGLE_SHEET_ID;
  if (!spreadsheetId) {
    throw new Error('Missing REACT_APP_GOOGLE_SHEET_ID');
  }
  if (!accessToken) {
    throw new Error('Sign in with Google to delete manual pipeline entries.');
  }
  if (!Number.isFinite(sheetRow) || sheetRow < 2) {
    throw new Error('Invalid sheet row for delete.');
  }

  const sheetIdNum = await getManualPipelineSheetNumericId({
    spreadsheetId,
    accessToken,
    signal,
  });
  const startIndex = sheetRow - 1;
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    spreadsheetId
  )}:batchUpdate`;

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${accessToken}`,
    },
    body: JSON.stringify({
      requests: [
        {
          deleteDimension: {
            range: {
              sheetId: sheetIdNum,
              dimension: 'ROWS',
              startIndex,
              endIndex: startIndex + 1,
            },
          },
        },
      ],
    }),
    signal,
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error?.message || `Failed to delete entry (${res.status})`);
  }
}

