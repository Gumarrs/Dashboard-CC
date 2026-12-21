import {
  fetchGoogleJson,
  GoogleWorkspaceError,
  syncGoogleBatchRequests,
  syncGoogleRequest
} from './google-sync-client.js';

export const LIVE_MIME_MAP = {
  GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet',
  GOOGLE_DOCS: 'application/vnd.google-apps.document',
  FOLDER: 'application/vnd.google-apps.folder',
  SHORTCUT: 'application/vnd.google-apps.shortcut',
  MICROSOFT_EXCEL: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  PDF: 'application/pdf',
  PNG: 'image/png',
  JPEG: 'image/jpeg',
  PLAIN_TEXT: 'text/plain'
};

interface LiveCell {
  value: any;
  display: string;
  bg: string;
  fontColor: string;
  fontWeight: string;
  numberFormat: string;
  validation: LiveValidationRule | null;
}

interface LiveValidationRule {
  criteriaType: string;
  criteriaValues: any[];
  allowInvalid: boolean;
}

interface LiveSheetState {
  sheetId: number;
  title: string;
  hidden: boolean;
  maxRows: number;
  maxCols: number;
  merges: Array<{ row: number; col: number; numRows: number; numCols: number }>;
  conditionalRules: any[];
  protectedRanges: any[];
  loaded: boolean;
  valuesLoaded: boolean;
  backgroundsLoaded: boolean;
  formatsLoaded: boolean;
  formatsLoadedMaxRow: number;
  formatsLoadedMaxCol: number;
  validationCache: Map<string, LiveValidationRule | null>;
  rows: LiveCell[][];
}

interface LiveSpreadsheetState {
  id: string;
  title: string;
  url: string;
  timeZone: string;
  extrasLoaded: boolean;
  dirtySheets?: Set<number>;
  sheets: LiveSheetState[];
}

// Short-TTL cross-request Drive cache per user so consecutive dashboard calls (e.g. init -> run) skip redundant Drive scans
const DRIVE_CACHE_TTL_MS = 45_000;
const DRIVE_CACHE_MAX = 600;
const globalDriveCache = new Map<string, { value: any; expiresAt: number }>();

function getGlobalDriveCache(key: string): any | undefined {
  const entry = globalDriveCache.get(key);
  if (!entry) return undefined;
  if (entry.expiresAt <= Date.now()) {
    globalDriveCache.delete(key);
    return undefined;
  }
  return entry.value;
}

function setGlobalDriveCache(key: string, value: any) {
  if (globalDriveCache.size >= DRIVE_CACHE_MAX) {
    const oldest = globalDriveCache.keys().next().value;
    if (oldest) globalDriveCache.delete(oldest);
  }
  globalDriveCache.set(key, { value, expiresAt: Date.now() + DRIVE_CACHE_TTL_MS });
}

function invalidateGlobalDriveCacheForUser(userKey: string) {
  const prefix = `${userKey}::`;
  for (const k of Array.from(globalDriveCache.keys())) {
    if (k.startsWith(prefix)) globalDriveCache.delete(k);
  }
}

function colIndexToLetter(col1: number): string {
  let temp = col1;
  let letter = '';
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - rem - 1) / 26);
  }
  return letter || 'A';
}

function parseA1Notation(
  a1: string,
  maxRows: number,
  maxCols: number
): { sheetName?: string; row: number; col: number; numRows: number; numCols: number } {
  let sheetName: string | undefined;
  let clean = a1.trim();
  const bangIdx = clean.indexOf('!');
  if (bangIdx > -1) {
    sheetName = clean.slice(0, bangIdx).replace(/^'+|'+$/g, '').replace(/''/g, "'");
    clean = clean.slice(bangIdx + 1);
  }
  const parts = clean.replace(/\$/g, '').trim().split(':');
  const parseRef = (ref: string, isEnd: boolean) => {
    const m = /^([A-Z]+)?(\d+)?$/i.exec(ref.trim());
    if (!m) return { r: 1, c: 1 };
    let c = isEnd ? Math.max(1, maxCols) : 1;
    if (m[1]) {
      c = 0;
      const up = m[1].toUpperCase();
      for (let i = 0; i < up.length; i++) {
        c = c * 26 + (up.charCodeAt(i) - 64);
      }
    }
    const r = m[2] ? Number(m[2]) : isEnd ? Math.max(1, maxRows) : 1;
    return { r, c };
  };
  const start = parseRef(parts[0], false);
  const end = parts[1] ? parseRef(parts[1], true) : start;
  return {
    sheetName,
    row: Math.min(start.r, end.r),
    col: Math.min(start.c, end.c),
    numRows: Math.abs(end.r - start.r) + 1,
    numCols: Math.abs(end.c - start.c) + 1
  };
}

function rgbObjToHex(c?: { red?: number; green?: number; blue?: number } | null, fallback = '#ffffff'): string {
  if (!c || (c.red === undefined && c.green === undefined && c.blue === undefined)) return fallback;
  const toHex = (n?: number) => Math.max(0, Math.min(255, Math.round((n || 0) * 255))).toString(16).padStart(2, '0');
  return '#' + toHex(c.red) + toHex(c.green) + toHex(c.blue);
}

function hexToRgbObj(hex: string): { red: number; green: number; blue: number } {
  const clean = String(hex || '#ffffff').replace('#', '').trim();
  const full =
    clean.length === 3
      ? clean
          .split('')
          .map(ch => ch + ch)
          .join('')
      : clean.padEnd(6, '0').slice(0, 6);
  return {
    red: parseInt(full.slice(0, 2), 16) / 255,
    green: parseInt(full.slice(2, 4), 16) / 255,
    blue: parseInt(full.slice(4, 6), 16) / 255
  };
}

function sheetsSerialToDate(serial: number): Date {
  // Serial 25569 = 1970-01-01 00:00:00
  const ms = Math.round((serial - 25569) * 86400 * 1000);
  const utc = new Date(ms);
  return new Date(
    utc.getUTCFullYear(),
    utc.getUTCMonth(),
    utc.getUTCDate(),
    utc.getUTCHours(),
    utc.getUTCMinutes(),
    utc.getUTCSeconds()
  );
}

function isLikelyFormattedDate(raw: number, formatted: string): boolean {
  if (!formatted) return false;
  const s = formatted.trim();
  if (raw >= 0 && raw < 1 && /^\d{1,2}:\d{2}(:\d{2})?(\s?[AP]M)?$/i.test(s)) {
    return true;
  }
  if (raw >= 29221 && raw <= 73050) {
    if (/\d\/\d/.test(s)) return true;
    if (/\d[-]\d|\d[-][A-Za-z]{3}/i.test(s)) return true;
    if (/:\d{2}/.test(s)) return true;
    if (
      /\b(jan|feb|mar|apr|mei|may|jun|jul|agu|aug|sep|okt|oct|nov|des|dec|januari|februari|maret|april|juni|juli|agustus|september|oktober|november|desember)\b/i.test(
        s
      ) &&
      /\d/.test(s)
    ) {
      return true;
    }
  }
  return false;
}

function formatDateInJakarta(d: Date, pattern: string): string {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Jakarta',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false
  }).formatToParts(d);
  const map: Record<string, string> = {};
  for (const p of parts) map[p.type] = p.value;
  const yyyy = map.year || String(d.getFullYear());
  const MM = map.month || String(d.getMonth() + 1).padStart(2, '0');
  const dd = map.day || String(d.getDate()).padStart(2, '0');
  const HH = map.hour === '24' ? '00' : map.hour || '00';
  const mm = map.minute || '00';
  const ss = map.second || '00';
  if (pattern === 'dd/MM/yyyy') return `${dd}/${MM}/${yyyy}`;
  return `${yyyy}-${MM}-${dd} ${HH}:${mm}:${ss}`;
}

export interface LiveWorkspaceOptions {
  includeBackgroundsOnOpen?: boolean;
}

export function createLiveWorkspaceServices(
  accessToken: string,
  userEmail: string,
  wrapBlob: (bytes: Buffer, contentType: string, name: string) => any,
  userKey = userEmail,
  options: LiveWorkspaceOptions = {}
) {
  const ssCache = new Map<string, LiveSpreadsheetState>();
  const fileMetaCache = new Map<string, any>();

  function driveGet(fileId: string) {
    if (fileMetaCache.has(fileId)) return fileMetaCache.get(fileId);
    const cacheKey = `${userKey}::get::${fileId}`;
    const cached = getGlobalDriveCache(cacheKey);
    if (cached) {
      fileMetaCache.set(fileId, cached);
      return cached;
    }
    const url =
      `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}` +
      `?supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,createdTime,webViewLink,shortcutDetails`;
    const f = fetchGoogleJson<any>(accessToken, url);
    fileMetaCache.set(fileId, f);
    setGlobalDriveCache(cacheKey, f);
    return f;
  }

  function driveListAll(q: string, pageSize = 1000): any[] {
    const cacheKey = `${userKey}::list::${pageSize}::${q}`;
    const cached = getGlobalDriveCache(cacheKey);
    if (cached) {
      cached.forEach((it: any) => fileMetaCache.set(it.id, it));
      return cached;
    }
    const out: any[] = [];
    let pageToken: string | undefined;
    let guard = 0;
    do {
      const params = new URLSearchParams({
        q,
        pageSize: String(Math.min(1000, Math.max(1, pageSize))),
        supportsAllDrives: 'true',
        includeItemsFromAllDrives: 'true',
        fields: 'nextPageToken,files(id,name,mimeType,modifiedTime,createdTime,webViewLink,shortcutDetails)'
      });
      if (pageToken) params.set('pageToken', pageToken);
      const res = fetchGoogleJson<{ files?: any[]; nextPageToken?: string }>(
        accessToken,
        `https://www.googleapis.com/drive/v3/files?${params.toString()}`
      );
      if (Array.isArray(res.files)) out.push(...res.files);
      pageToken = res.nextPageToken;
    } while (pageToken && guard++ < 25);
    out.forEach(it => fileMetaCache.set(it.id, it));
    setGlobalDriveCache(cacheKey, out);
    return out;
  }

  function makeIterator<T>(items: T[]) {
    let idx = 0;
    return {
      hasNext: () => idx < items.length,
      next: () => items[idx++]
    };
  }

  function wrapFile(meta: any): any {
    const fileApi: any = {
      getId: () => meta.id,
      getName: () => meta.name || meta.title || '',
      getUrl: () => meta.webViewLink || `https://drive.google.com/file/d/${meta.id}/view`,
      getMimeType: () => meta.mimeType,
      getTargetId: () => meta.shortcutDetails?.targetId || meta.id,
      getTargetMimeType: () => meta.shortcutDetails?.targetMimeType || meta.mimeType,
      getLastUpdated: () => new Date(meta.modifiedTime || Date.now()),
      getDateCreated: () => new Date(meta.createdTime || meta.modifiedTime || Date.now()),
      setTrashed: (t: boolean) => {
        fetchGoogleJson(
          accessToken,
          `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(meta.id)}?supportsAllDrives=true`,
          { method: 'PATCH', body: { trashed: !!t } }
        );
        fileMetaCache.delete(meta.id);
        invalidateGlobalDriveCacheForUser(userKey);
      },
      setSharing: (access: string, permission: string) => {
        if (access === 'ANYONE_WITH_LINK' || access === 'ANYONE') {
          try {
            fetchGoogleJson(
              accessToken,
              `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(meta.id)}/permissions?supportsAllDrives=true`,
              { method: 'POST', body: { role: permission === 'EDIT' ? 'writer' : 'reader', type: 'anyone' } }
            );
          } catch {
            // ignore permission errors on restricted Workspace domains
          }
        }
        return fileApi;
      },
      getBlob: () => {
        if (String(meta.mimeType || '').startsWith('application/vnd.google-apps.')) {
          const exportMime = 'application/pdf';
          const resp = syncGoogleRequest(
            accessToken,
            `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(meta.id)}/export?mimeType=${encodeURIComponent(exportMime)}`,
            { binary: true }
          );
          return wrapBlob(Buffer.from(resp.bodyBase64 || '', 'base64'), exportMime, meta.name || 'export');
        }
        const resp = syncGoogleRequest(
          accessToken,
          `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(meta.id)}?alt=media&supportsAllDrives=true`,
          { binary: true }
        );
        return wrapBlob(
          Buffer.from(resp.bodyBase64 || '', 'base64'),
          resp.contentType || meta.mimeType || 'application/octet-stream',
          meta.name || 'file'
        );
      }
    };
    return fileApi;
  }

  function wrapFolder(meta: any): any {
    const folderId = meta.id;
    return {
      getId: () => folderId,
      getName: () => meta.name || '',
      getUrl: () => meta.webViewLink || `https://drive.google.com/drive/folders/${folderId}`,
      getFolders: () => {
        const items = driveListAll(
          `'${folderId}' in parents and trashed = false and mimeType = '${LIVE_MIME_MAP.FOLDER}'`
        );
        return makeIterator(items.map(wrapFolder));
      },
      getFoldersByName: (name: string) => {
        const escaped = String(name || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
        const items = driveListAll(
          `'${folderId}' in parents and trashed = false and mimeType = '${LIVE_MIME_MAP.FOLDER}' and name = '${escaped}'`
        );
        return makeIterator(items.map(wrapFolder));
      },
      getFiles: () => {
        const items = driveListAll(
          `'${folderId}' in parents and trashed = false and mimeType != '${LIVE_MIME_MAP.FOLDER}'`
        );
        return makeIterator(items.map(wrapFile));
      },
      getFilesByName: (name: string) => {
        const escaped = String(name || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
        const items = driveListAll(
          `'${folderId}' in parents and trashed = false and mimeType != '${LIVE_MIME_MAP.FOLDER}' and name = '${escaped}'`
        );
        return makeIterator(items.map(wrapFile));
      },
      getFilesByType: (mimeType: string) => {
        const items = driveListAll(
          `'${folderId}' in parents and trashed = false and mimeType = '${mimeType}'`
        );
        return makeIterator(items.map(wrapFile));
      },
      createFile: (blobOrName: any, content?: string, mime?: string) => {
        const isBlob = typeof blobOrName === 'object' && typeof blobOrName.getBytes === 'function';
        const fileName = isBlob ? blobOrName.getName() : String(blobOrName);
        const bytes = isBlob ? Buffer.from(blobOrName.getBytes()) : Buffer.from(String(content || ''), 'utf8');
        const fileMime = isBlob ? blobOrName.getContentType() : String(mime || 'text/plain');
        const boundary = 'cc_boundary_' + Date.now();
        const metaPart = JSON.stringify({ name: fileName, parents: [folderId], mimeType: fileMime });
        const bodyBuf = Buffer.concat([
          Buffer.from(
            `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${metaPart}\r\n--${boundary}\r\nContent-Type: ${fileMime}\r\n\r\n`,
            'utf8'
          ),
          bytes,
          Buffer.from(`\r\n--${boundary}--`, 'utf8')
        ]);
        const resp = syncGoogleRequest(
          accessToken,
          'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,webViewLink',
          {
            method: 'POST',
            headers: { 'Content-Type': `multipart/related; boundary=${boundary}` },
            bodyBase64: bodyBuf.toString('base64')
          }
        );
        const created = resp.bodyText ? JSON.parse(resp.bodyText) : {};
        fileMetaCache.set(created.id, created);
        invalidateGlobalDriveCacheForUser(userKey);
        return wrapFile(created);
      }
    };
  }

  const EMPTY_CELL: LiveCell = Object.freeze({
    value: '',
    display: '',
    bg: '#ffffff',
    fontColor: '#0f172a',
    fontWeight: 'normal',
    numberFormat: 'General',
    validation: null
  });
  const MAX_LOADED_SHEETS = 40;
  const loadedSheetLru: LiveSheetState[] = [];

  function touchLoadedSheet(sheet: LiveSheetState) {
    const idx = loadedSheetLru.indexOf(sheet);
    if (idx >= 0) loadedSheetLru.splice(idx, 1);
    loadedSheetLru.push(sheet);
    while (loadedSheetLru.length > MAX_LOADED_SHEETS) {
      const oldest = loadedSheetLru.shift();
      if (oldest && oldest !== sheet) {
        oldest.rows = [];
        oldest.loaded = false;
        oldest.valuesLoaded = false;
        oldest.backgroundsLoaded = false;
        oldest.formatsLoaded = false;
        oldest.formatsLoadedMaxRow = 0;
        oldest.formatsLoadedMaxCol = 0;
      }
    }
  }

  function applySheetValueArrays(sheet: LiveSheetState, rawRows: any[][], dispRows: any[][]) {
    const numRows = Math.max(rawRows.length, dispRows.length);
    const outRows: LiveCell[][] = new Array(numRows);
    for (let r = 0; r < numRows; r++) {
      const rRaw = rawRows[r] || [];
      const rDisp = dispRows[r] || [];
      const numCols = Math.max(rRaw.length, rDisp.length);
      if (numCols === 0) {
        outRows[r] = [];
        continue;
      }
      const rowCells: LiveCell[] = new Array(numCols);
      for (let c = 0; c < numCols; c++) {
        const raw = c < rRaw.length ? rRaw[c] : '';
        const disp = c < rDisp.length ? rDisp[c] : '';
        if ((raw === undefined || raw === null || raw === '') && (disp === undefined || disp === null || disp === '')) {
          rowCells[c] = EMPTY_CELL;
          continue;
        }
        let value: any = raw ?? '';
        const dispStr = disp !== undefined && disp !== null ? String(disp) : '';
        if (typeof raw === 'number' && isLikelyFormattedDate(raw, dispStr)) {
          value = sheetsSerialToDate(raw);
        }
        const display =
          dispStr !== ''
            ? dispStr
            : value instanceof Date
            ? formatDateInJakarta(value, 'dd/MM/yyyy')
            : String(value ?? '');
        rowCells[c] = {
          value,
          display,
          bg: '#ffffff',
          fontColor: '#0f172a',
          fontWeight: 'normal',
          numberFormat: 'General',
          validation: null
        };
      }
      outRows[r] = rowCells;
    }
    sheet.rows = outRows;
    sheet.valuesLoaded = true;
    sheet.loaded = true;
    sheet.backgroundsLoaded = false;
    sheet.formatsLoaded = false;
    sheet.formatsLoadedMaxRow = 0;
    sheet.formatsLoadedMaxCol = 0;
    touchLoadedSheet(sheet);
  }

  function applySheetGridRowData(
    sheet: LiveSheetState,
    rowData: any[] | undefined,
    includeBackgrounds = false
  ) {
    const srcRows = Array.isArray(rowData) ? rowData : [];
    const outRows: LiveCell[][] = [];
    for (let r = 0; r < srcRows.length; r++) {
      const vals: any[] = srcRows[r]?.values || [];
      if (!vals.length) {
        outRows.push([]);
        continue;
      }
      const rowCells: LiveCell[] = new Array(vals.length);
      let lastNonEmpty = -1;
      for (let c = 0; c < vals.length; c++) {
        const cellMeta = vals[c];
        const ev = cellMeta?.effectiveValue;
        const dispStr =
          cellMeta?.formattedValue !== undefined && cellMeta?.formattedValue !== null
            ? String(cellMeta.formattedValue)
            : '';
        let raw: any = '';
        if (ev && typeof ev === 'object') {
          if ('numberValue' in ev) raw = ev.numberValue;
          else if ('stringValue' in ev) raw = ev.stringValue;
          else if ('boolValue' in ev) raw = ev.boolValue;
          else if ('errorValue' in ev) raw = dispStr || ev.errorValue?.message || '#ERROR!';
        }
        const bg = includeBackgrounds
          ? rgbObjToHex(
              cellMeta?.effectiveFormat?.backgroundColorStyle?.rgbColor ||
                cellMeta?.effectiveFormat?.backgroundColor,
              '#ffffff'
            )
          : '#ffffff';
        if (
          (raw === undefined || raw === null || raw === '') &&
          dispStr === '' &&
          bg === '#ffffff'
        ) {
          rowCells[c] = EMPTY_CELL;
          continue;
        }
        let value: any = raw ?? '';
        if (typeof raw === 'number' && isLikelyFormattedDate(raw, dispStr)) {
          value = sheetsSerialToDate(raw);
        }
        const display =
          dispStr !== ''
            ? dispStr
            : value instanceof Date
            ? formatDateInJakarta(value, 'dd/MM/yyyy')
            : String(value ?? '');
        rowCells[c] = {
          value,
          display,
          bg,
          fontColor: '#0f172a',
          fontWeight: 'normal',
          numberFormat: 'General',
          validation: null
        };
        lastNonEmpty = c;
      }
      if (lastNonEmpty === -1) {
        outRows.push([]);
      } else {
        rowCells.length = lastNonEmpty + 1;
        outRows.push(rowCells);
      }
    }
    while (outRows.length > 0 && outRows[outRows.length - 1].length === 0) {
      outRows.pop();
    }
    sheet.rows = outRows;
    sheet.valuesLoaded = true;
    sheet.loaded = true;
    sheet.backgroundsLoaded = includeBackgrounds;
    sheet.formatsLoaded = false;
    sheet.formatsLoadedMaxRow = 0;
    sheet.formatsLoadedMaxCol = 0;
    touchLoadedSheet(sheet);
  }

  function fetchBatchSheetValues(ss: LiveSpreadsheetState, sheetsToFetch: LiveSheetState[]) {
    const paramsBase = sheetsToFetch
      .map(s => `ranges=${encodeURIComponent("'" + s.title.replace(/'/g, "''") + "'")}`)
      .join('&');
    const urlUnformatted = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}/values:batchGet?${paramsBase}&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER`;
    const urlFormatted = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}/values:batchGet?${paramsBase}&valueRenderOption=FORMATTED_VALUE`;

    const [respUnf, respFmt] = syncGoogleBatchRequests([
      { token: accessToken, url: urlUnformatted },
      { token: accessToken, url: urlFormatted }
    ]);
    const dataUnf = respUnf.bodyText ? JSON.parse(respUnf.bodyText) : {};
    const dataFmt = respFmt.bodyText ? JSON.parse(respFmt.bodyText) : {};
    const vRangesUnf: any[] = dataUnf.valueRanges || [];
    const vRangesFmt: any[] = dataFmt.valueRanges || [];

    for (let i = 0; i < sheetsToFetch.length; i++) {
      const sh = sheetsToFetch[i];
      const rawRows: any[][] = vRangesUnf[i]?.values || [];
      const dispRows: any[][] = vRangesFmt[i]?.values || [];
      applySheetValueArrays(sh, rawRows, dispRows);
    }
  }

  function loadSheetValues(ss: LiveSpreadsheetState, targetSheet: LiveSheetState) {
    if (targetSheet.valuesLoaded) {
      touchLoadedSheet(targetSheet);
      return;
    }
    // Prefetch sibling visible sheets in ONE parallel values:batchGet round-trip so multi-tab tools (CAR/SR/ARFI/PAC/RMD) run in ~150ms per workbook
    const batch: LiveSheetState[] = [targetSheet];
    let totalCells = Math.max(1, targetSheet.maxRows) * Math.max(1, targetSheet.maxCols);
    if (totalCells <= 250_000) {
      for (const s of ss.sheets) {
        if (s === targetSheet || s.valuesLoaded || s.hidden) continue;
        const cells = Math.max(1, s.maxRows) * Math.max(1, s.maxCols);
        if (cells > 250_000) continue;
        if (batch.length >= 10 || totalCells + cells > 600_000) break;
        batch.push(s);
        totalCells += cells;
      }
    }

    try {
      fetchBatchSheetValues(ss, batch);
    } catch (err: any) {
      const code = err instanceof GoogleWorkspaceError ? err.statusCode : 0;
      if (batch.length > 1 && code !== 429 && code !== 401 && code !== 403 && code !== 404) {
        // Retry with target sheet alone only for non-quota/non-auth failures
        fetchBatchSheetValues(ss, [targetSheet]);
      } else {
        throw err;
      }
    }
  }

  function applyBackgroundRowData(sheet: LiveSheetState, rowData: any[] | undefined) {
    const srcRows = Array.isArray(rowData) ? rowData : [];
    for (let r = 0; r < srcRows.length; r++) {
      const vals: any[] = srcRows[r]?.values || [];
      if (!vals.length) continue;
      while (sheet.rows.length <= r) sheet.rows.push([]);
      const rowArr = sheet.rows[r];
      for (let c = 0; c < vals.length; c++) {
        const cellMeta = vals[c];
        if (!cellMeta?.effectiveFormat) continue;
        const bgObj =
          cellMeta.effectiveFormat.backgroundColorStyle?.rgbColor ||
          cellMeta.effectiveFormat.backgroundColor;
        const bg = rgbObjToHex(bgObj, '#ffffff');
        if (bg === '#ffffff') continue;
        while (rowArr.length <= c) rowArr.push(EMPTY_CELL);
        if (rowArr[c] === EMPTY_CELL || Object.isFrozen(rowArr[c])) {
          rowArr[c] = {
            value: '',
            display: '',
            bg,
            fontColor: '#0f172a',
            fontWeight: 'normal',
            numberFormat: 'General',
            validation: null
          };
        } else {
          rowArr[c].bg = bg;
        }
      }
    }
    sheet.backgroundsLoaded = true;
    touchLoadedSheet(sheet);
  }

  function loadSheetBackgrounds(ss: LiveSpreadsheetState, sheet: LiveSheetState, minRow = 1, minCol = 1) {
    loadSheetValues(ss, sheet);
    const neededRow = Math.min(sheet.maxRows, Math.max(1, minRow));
    const neededCol = Math.min(sheet.maxCols, Math.max(1, minCol));
    if (
      sheet.backgroundsLoaded ||
      (sheet.formatsLoaded && neededRow <= sheet.formatsLoadedMaxRow && neededCol <= sheet.formatsLoadedMaxCol)
    ) {
      touchLoadedSheet(sheet);
      return;
    }

    const makeTarget = (sh: LiveSheetState, rMin: number, cMin: number) => {
      const maxPopCols = sh.rows.reduce((m, r) => Math.max(m, r.length), 0);
      const rows = Math.max(1, Math.min(sh.maxRows, Math.max(sh.rows.length, rMin, 1)));
      const cols = Math.max(1, Math.min(sh.maxCols, Math.max(maxPopCols, cMin, 1)));
      return { sh, rows, cols };
    };
    const primary = makeTarget(sheet, neededRow, neededCol);
    const targets = [primary];
    let totalCells = primary.rows * primary.cols;
    for (const s of ss.sheets) {
      if (s === sheet || s.hidden || !s.valuesLoaded || s.backgroundsLoaded || s.formatsLoaded) continue;
      if (s.rows.length < 1) continue;
      const t = makeTarget(s, 1, 1);
      const cells = t.rows * t.cols;
      if (cells > 60_000) continue;
      if (targets.length >= 15 || totalCells + cells > 120_000) break;
      targets.push(t);
      totalCells += cells;
    }

    const fetchTargets = (list: typeof targets) => {
      const rangesQuery = list
        .map(
          t =>
            `ranges=${encodeURIComponent(
              `'${t.sh.title.replace(/'/g, "''")}'!A1:${colIndexToLetter(t.cols)}${t.rows}`
            )}`
        )
        .join('&');
      const url =
        `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}` +
        `?${rangesQuery}&includeGridData=true` +
        `&fields=sheets(properties(sheetId),data(rowData(values(effectiveFormat(backgroundColor,backgroundColorStyle)))))`;
      const data = fetchGoogleJson<any>(accessToken, url);
      const byId = new Map<number, any>();
      for (const apiSheet of data?.sheets || []) {
        if (apiSheet?.properties?.sheetId !== undefined) {
          byId.set(apiSheet.properties.sheetId, apiSheet);
        }
      }
      for (const t of list) {
        const apiSheet = byId.get(t.sh.sheetId);
        applyBackgroundRowData(t.sh, apiSheet?.data?.[0]?.rowData);
      }
    };

    try {
      fetchTargets(targets);
    } catch (err: any) {
      const code = err instanceof GoogleWorkspaceError ? err.statusCode : 0;
      if (targets.length > 1 && code !== 401 && code !== 403 && code !== 404 && code !== 429) {
        fetchTargets([primary]);
      } else {
        throw err;
      }
    }
  }

  function parseApiDataValidation(dv: any): LiveValidationRule | null {
    if (!dv?.condition) return null;
    const cond = dv.condition;
    if (cond.type === 'ONE_OF_LIST') {
      return {
        criteriaType: 'VALUE_IN_LIST',
        criteriaValues: [(cond.values || []).map((v: any) => v.userEnteredValue || ''), true],
        allowInvalid: !dv.strict
      };
    }
    if (cond.type === 'ONE_OF_RANGE') {
      const formula = String(cond.values?.[0]?.userEnteredValue || '').replace(/^=/, '');
      return {
        criteriaType: 'VALUE_IN_RANGE',
        criteriaValues: [formula],
        allowInvalid: !dv.strict
      };
    }
    return null;
  }

  function loadRangeValidations(
    ss: LiveSpreadsheetState,
    sheet: LiveSheetState,
    startRow: number,
    startCol: number,
    numRows: number,
    numCols: number
  ) {
    const r1 = Math.max(1, Math.min(sheet.maxRows, startRow));
    const c1 = Math.max(1, Math.min(sheet.maxCols, startCol));
    const r2 = Math.max(r1, Math.min(sheet.maxRows, startRow + numRows - 1));
    const c2 = Math.max(c1, Math.min(sheet.maxCols, startCol + numCols - 1));

    let hasMissing = false;
    for (let r = r1; r <= r2 && !hasMissing; r++) {
      for (let c = c1; c <= c2; c++) {
        const coveredByFormats =
          sheet.formatsLoaded && r <= sheet.formatsLoadedMaxRow && c <= sheet.formatsLoadedMaxCol;
        if (!coveredByFormats && !sheet.validationCache.has(`${r}:${c}`)) {
          hasMissing = true;
          break;
        }
      }
    }
    if (!hasMissing) return;

    // For single-cell probes (e.g. ARFI checking cols E..I on the same row), grab cols A..max(c2, 10) in one tiny request
    const fetchC1 = numRows === 1 && numCols === 1 ? 1 : c1;
    const fetchC2 =
      numRows === 1 && numCols === 1 ? Math.min(sheet.maxCols, Math.max(c2, 10)) : c2;
    const rangeA1 = `'${sheet.title.replace(/'/g, "''")}'!${colIndexToLetter(fetchC1)}${r1}:${colIndexToLetter(fetchC2)}${r2}`;
    const url =
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}` +
      `?ranges=${encodeURIComponent(rangeA1)}&includeGridData=true` +
      `&fields=sheets(data(startRow,startColumn,rowData(values(dataValidation))))`;
    const data = fetchGoogleJson<any>(accessToken, url);
    const grid = data?.sheets?.[0]?.data?.[0];
    const rowData: any[] = grid?.rowData || [];
    const baseRow = (typeof grid?.startRow === 'number' ? grid.startRow : r1 - 1) + 1;
    const baseCol = (typeof grid?.startColumn === 'number' ? grid.startColumn : fetchC1 - 1) + 1;

    for (let r = r1; r <= r2; r++) {
      for (let c = fetchC1; c <= fetchC2; c++) {
        if (!sheet.validationCache.has(`${r}:${c}`)) {
          sheet.validationCache.set(`${r}:${c}`, null);
        }
      }
    }
    for (let ri = 0; ri < rowData.length; ri++) {
      const vals: any[] = rowData[ri]?.values || [];
      const absR = baseRow + ri;
      for (let ci = 0; ci < vals.length; ci++) {
        const absC = baseCol + ci;
        if (absR < r1 || absR > r2 || absC < fetchC1 || absC > fetchC2) continue;
        const parsed = parseApiDataValidation(vals[ci]?.dataValidation);
        sheet.validationCache.set(`${absR}:${absC}`, parsed);
        if (
          sheet.valuesLoaded &&
          sheet.rows[absR - 1]?.[absC - 1] &&
          !Object.isFrozen(sheet.rows[absR - 1][absC - 1])
        ) {
          sheet.rows[absR - 1][absC - 1].validation = parsed;
        }
      }
    }
  }

  function loadSheetFormats(ss: LiveSpreadsheetState, sheet: LiveSheetState, minRow = 1, minCol = 1) {
    loadSheetValues(ss, sheet);
    const neededRow = Math.min(sheet.maxRows, Math.max(1, minRow));
    const neededCol = Math.min(sheet.maxCols, Math.max(1, minCol));
    if (
      sheet.formatsLoaded &&
      neededRow <= sheet.formatsLoadedMaxRow &&
      neededCol <= sheet.formatsLoadedMaxCol
    ) {
      touchLoadedSheet(sheet);
      return;
    }
    const maxPopulatedCols = sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);
    const fetchRows = Math.max(
      1,
      Math.min(sheet.maxRows, Math.max(sheet.rows.length + 50, neededRow + 20, sheet.formatsLoadedMaxRow, 50))
    );
    const fetchCols = Math.max(
      1,
      Math.min(sheet.maxCols, Math.max(maxPopulatedCols, neededCol, sheet.formatsLoadedMaxCol, 1))
    );
    const rangeA1 = `'${sheet.title.replace(/'/g, "''")}'!A1:${colIndexToLetter(fetchCols)}${fetchRows}`;
    const url =
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}` +
      `?ranges=${encodeURIComponent(rangeA1)}&includeGridData=true` +
      `&fields=sheets(data(rowData(values(effectiveFormat(backgroundColor,backgroundColorStyle,textFormat(foregroundColor,foregroundColorStyle,bold),numberFormat),dataValidation))))`;
    const data = fetchGoogleJson<any>(accessToken, url);
    const rowData: any[] = data?.sheets?.[0]?.data?.[0]?.rowData || [];
    for (let r = 0; r < rowData.length; r++) {
      const vals: any[] = rowData[r]?.values || [];
      if (!vals.length) continue;
      while (sheet.rows.length <= r) sheet.rows.push([]);
      const rowArr = sheet.rows[r];
      for (let c = 0; c < vals.length; c++) {
        const cellMeta = vals[c];
        if (!cellMeta || (!cellMeta.effectiveFormat && !cellMeta.dataValidation)) continue;
        const bgObj =
          cellMeta.effectiveFormat?.backgroundColorStyle?.rgbColor ||
          cellMeta.effectiveFormat?.backgroundColor;
        const fgObj =
          cellMeta.effectiveFormat?.textFormat?.foregroundColorStyle?.rgbColor ||
          cellMeta.effectiveFormat?.textFormat?.foregroundColor;
        const bg = rgbObjToHex(bgObj, '#ffffff');
        const fontColor = rgbObjToHex(fgObj, '#0f172a');
        const fontWeight = cellMeta.effectiveFormat?.textFormat?.bold ? 'bold' : 'normal';
        const numberFormat = cellMeta.effectiveFormat?.numberFormat?.pattern || 'General';

        const validation = parseApiDataValidation(cellMeta.dataValidation);
        if (validation) {
          sheet.validationCache.set(`${r + 1}:${c + 1}`, validation);
        }

        const isDefault =
          bg === '#ffffff' &&
          fontColor === '#0f172a' &&
          fontWeight === 'normal' &&
          numberFormat === 'General' &&
          !validation;
        if (isDefault) continue;

        while (rowArr.length <= c) rowArr.push(EMPTY_CELL);
        if (rowArr[c] === EMPTY_CELL || Object.isFrozen(rowArr[c])) {
          rowArr[c] = {
            value: '',
            display: '',
            bg,
            fontColor,
            fontWeight,
            numberFormat,
            validation
          };
        } else {
          rowArr[c].bg = bg;
          rowArr[c].fontColor = fontColor;
          rowArr[c].fontWeight = fontWeight;
          rowArr[c].numberFormat = numberFormat;
          rowArr[c].validation = validation;
        }
      }
    }
    sheet.backgroundsLoaded = true;
    sheet.formatsLoaded = true;
    sheet.formatsLoadedMaxRow = fetchRows;
    sheet.formatsLoadedMaxCol = fetchCols;
    touchLoadedSheet(sheet);
  }

  function loadSheetExtras(ss: LiveSpreadsheetState) {
    if (ss.extrasLoaded) return;
    const url =
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}` +
      `?fields=sheets(properties(sheetId),conditionalFormats,protectedRanges)`;
    const data = fetchGoogleJson<any>(accessToken, url);
    const apiSheets: any[] = data?.sheets || [];
    const byId = new Map<number, any>();
    for (const as of apiSheets) {
      if (as?.properties?.sheetId !== undefined) {
        byId.set(as.properties.sheetId, as);
      }
    }
    for (const sh of ss.sheets) {
      const as = byId.get(sh.sheetId);
      sh.conditionalRules = as?.conditionalFormats || [];
      sh.protectedRanges = as?.protectedRanges || [];
    }
    ss.extrasLoaded = true;
  }

  function ensureLocalCell(ss: LiveSpreadsheetState, sheet: LiveSheetState, row1: number, col1: number): LiveCell {
    if (!sheet.valuesLoaded) loadSheetValues(ss, sheet);
    touchLoadedSheet(sheet);
    while (sheet.rows.length < row1) sheet.rows.push([]);
    const r = sheet.rows[row1 - 1];
    while (r.length < col1) {
      r.push(EMPTY_CELL);
    }
    if (r[col1 - 1] === EMPTY_CELL || Object.isFrozen(r[col1 - 1])) {
      r[col1 - 1] = {
        value: '',
        display: '',
        bg: '#ffffff',
        fontColor: '#0f172a',
        fontWeight: 'normal',
        numberFormat: 'General',
        validation: null
      };
    }
    return r[col1 - 1];
  }

  function resolveValidationRangeArg(ss: LiveSpreadsheetState, currentSheet: LiveSheetState, ref: string) {
    const prelim = parseA1Notation(ref, currentSheet.maxRows, currentSheet.maxCols);
    const targetSheet = prelim.sheetName
      ? ss.sheets.find(s => s.title === prelim.sheetName) || currentSheet
      : currentSheet;
    const parsed = parseA1Notation(ref, targetSheet.maxRows, targetSheet.maxCols);
    let numRows = parsed.numRows;
    const rangePart = String(ref.split('!').pop() || '').trim();
    const endRef = rangePart.includes(':') ? rangePart.split(':').pop() || '' : '';
    if (endRef && !/\d/.test(endRef)) {
      loadSheetValues(ss, targetSheet);
      const populatedRows = Math.max(1, targetSheet.rows.length);
      numRows = Math.max(1, Math.min(numRows, Math.max(1, populatedRows - parsed.row + 1)));
    }
    return wrapRange(ss, targetSheet, parsed.row, parsed.col, numRows, parsed.numCols);
  }

  function buildValidationWrapper(
    ss: LiveSpreadsheetState,
    sheet: LiveSheetState,
    rule: LiveValidationRule | null | undefined
  ) {
    if (!rule) return null;
    const resolveCriteriaValues = () => {
      if (rule.criteriaType === 'VALUE_IN_RANGE' && typeof rule.criteriaValues[0] === 'string') {
        return [resolveValidationRangeArg(ss, sheet, rule.criteriaValues[0])];
      }
      return rule.criteriaValues;
    };
    const makeWrapper = (r: LiveValidationRule): any => ({
      getCriteriaType: () => r.criteriaType,
      getCriteriaValues: () => resolveCriteriaValues(),
      getAllowInvalid: () => r.allowInvalid,
      copy: () => {
        const clone: LiveValidationRule = {
          criteriaType: r.criteriaType,
          criteriaValues: r.criteriaValues.slice(),
          allowInvalid: r.allowInvalid
        };
        const builder: any = {
          setAllowInvalid: (allow: boolean) => {
            clone.allowInvalid = !!allow;
            return builder;
          },
          build: () => makeWrapper(clone)
        };
        return builder;
      },
      __raw: r
    });
    return makeWrapper(rule);
  }

  function batchUpdateSheet(ssId: string, requests: any[]) {
    if (!requests.length) return null;
    return fetchGoogleJson(
      accessToken,
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ssId)}:batchUpdate`,
      { method: 'POST', body: { requests } }
    );
  }

  function wrapProtectionRecord(ss: LiveSpreadsheetState, sheet: LiveSheetState, rec: any) {
    const r = rec.range || {};
    const startRowIdx = r.startRowIndex || 0;
    const startColIdx = r.startColumnIndex || 0;
    const startRow = startRowIdx + 1;
    const startCol = startColIdx + 1;
    const numRows =
      r.endRowIndex !== undefined
        ? Math.max(1, r.endRowIndex - startRowIdx)
        : Math.max(1, sheet.maxRows - startRowIdx);
    const numCols =
      r.endColumnIndex !== undefined
        ? Math.max(1, r.endColumnIndex - startColIdx)
        : Math.max(1, sheet.maxCols - startColIdx);

    rec.editors = rec.editors || { users: [userEmail] };
    rec.editors.users = rec.editors.users || [userEmail];

    const protApi: any = {
      getDescription: () => rec.description || '',
      setDescription: (d: string) => {
        rec.description = d;
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          batchUpdateSheet(ss.id, [{
            updateProtectedRange: {
              protectedRange: { protectedRangeId: rec.protectedRangeId, description: d },
              fields: 'description'
            }
          }]);
        }
        return protApi;
      },
      getRange: () => wrapRange(ss, sheet, startRow, startCol, numRows, numCols),
      getEditors: () => (rec.editors?.users || []).map((e: string) => ({ getEmail: () => e })),
      removeEditors: (emails: any[]) => {
        const set = new Set(emails.map(e => (typeof e === 'string' ? e : e.getEmail())));
        rec.editors.users = (rec.editors.users || []).filter((e: string) => !set.has(e));
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          try {
            batchUpdateSheet(ss.id, [{
              updateProtectedRange: {
                protectedRange: {
                  protectedRangeId: rec.protectedRangeId,
                  editors: { users: rec.editors.users, domainUsersCanEdit: !!rec.editors.domainUsersCanEdit }
                },
                fields: 'editors'
              }
            }]);
          } catch {
            // ignore editor permission errors
          }
        }
        return protApi;
      },
      addEditor: (email: any) => {
        const e = typeof email === 'string' ? email : email.getEmail();
        if (!rec.editors.users.includes(e)) rec.editors.users.push(e);
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          try {
            batchUpdateSheet(ss.id, [{
              updateProtectedRange: {
                protectedRange: {
                  protectedRangeId: rec.protectedRangeId,
                  editors: { users: rec.editors.users, domainUsersCanEdit: !!rec.editors.domainUsersCanEdit }
                },
                fields: 'editors'
              }
            }]);
          } catch {
            // ignore editor permission errors
          }
        }
        return protApi;
      },
      canDomainEdit: () => Boolean(rec.editors?.domainUsersCanEdit),
      setDomainEdit: (editable: boolean) => {
        rec.editors.domainUsersCanEdit = !!editable;
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          try {
            batchUpdateSheet(ss.id, [{
              updateProtectedRange: {
                protectedRange: {
                  protectedRangeId: rec.protectedRangeId,
                  editors: { users: rec.editors.users, domainUsersCanEdit: !!editable }
                },
                fields: 'editors'
              }
            }]);
          } catch {
            // non-Workspace or non-admin accounts reject domainUsersCanEdit — safe to ignore
          }
        }
        return protApi;
      },
      setWarningOnly: (w: boolean) => {
        rec.warningOnly = !!w;
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          batchUpdateSheet(ss.id, [{
            updateProtectedRange: {
              protectedRange: { protectedRangeId: rec.protectedRangeId, warningOnly: !!w },
              fields: 'warningOnly'
            }
          }]);
        }
        return protApi;
      },
      remove: () => {
        if (rec.protectedRangeId !== undefined && rec.protectedRangeId !== null) {
          batchUpdateSheet(ss.id, [{ deleteProtectedRange: { protectedRangeId: rec.protectedRangeId } }]);
        }
        const idx = sheet.protectedRanges.indexOf(rec);
        if (idx >= 0) sheet.protectedRanges.splice(idx, 1);
      }
    };
    return protApi;
  }

  function wrapRange(
    ss: LiveSpreadsheetState,
    sheet: LiveSheetState,
    row: number,
    col: number,
    numRows: number,
    numCols: number
  ): any {
    const sheetProxy = wrapSheet(ss, sheet);
    const a1Local = () => {
      const start = colIndexToLetter(col) + row;
      if (numRows === 1 && numCols === 1) return start;
      return start + ':' + colIndexToLetter(col + numCols - 1) + (row + numRows - 1);
    };
    const a1Full = () => `'${sheet.title.replace(/'/g, "''")}'!${a1Local()}`;
    const gridRange = () => ({
      sheetId: sheet.sheetId,
      startRowIndex: row - 1,
      endRowIndex: row - 1 + numRows,
      startColumnIndex: col - 1,
      endColumnIndex: col - 1 + numCols
    });

    const api: any = {
      __gridRange: gridRange,
      __sheet: sheet,
      __a1Full: a1Full,
      getSheet: () => sheetProxy,
      getRow: () => row,
      getColumn: () => col,
      getNumRows: () => numRows,
      getNumColumns: () => numCols,
      getLastRow: () => row + numRows - 1,
      getLastColumn: () => col + numCols - 1,
      getA1Notation: a1Local,
      getValues: () => {
        loadSheetValues(ss, sheet);
        const out: any[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: any[] = [];
          for (let c = 0; c < numCols; c++) {
            const cell = sheet.rows[row - 1 + r]?.[col - 1 + c];
            rowArr.push(cell ? cell.value : '');
          }
          out.push(rowArr);
        }
        return out;
      },
      getDisplayValues: () => {
        loadSheetValues(ss, sheet);
        const out: string[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: string[] = [];
          for (let c = 0; c < numCols; c++) {
            const cell = sheet.rows[row - 1 + r]?.[col - 1 + c];
            if (!cell) rowArr.push('');
            else rowArr.push(cell.display ?? String(cell.value ?? ''));
          }
          out.push(rowArr);
        }
        return out;
      },
      getValue: () => api.getValues()[0]?.[0] ?? '',
      getDisplayValue: () => api.getDisplayValues()[0]?.[0] ?? '',
      setValues: (vals: any[][]) => {
        loadSheetValues(ss, sheet);
        const serialized = vals.map((rVals, ri) =>
          rVals.map((v, ci) => {
            const cell = ensureLocalCell(ss, sheet, row + ri, col + ci);
            cell.value = v;
            if (v instanceof Date) {
              const str = formatDateInJakarta(v, 'dd/MM/yyyy');
              cell.display = str;
              return str;
            }
            cell.display = v === null || v === undefined ? '' : String(v);
            return v === null || v === undefined ? '' : v;
          })
        );
        fetchGoogleJson(
          accessToken,
          `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}/values/${encodeURIComponent(a1Full())}?valueInputOption=USER_ENTERED`,
          { method: 'PUT', body: { range: a1Full(), values: serialized } }
        );
        if (!ss.dirtySheets) ss.dirtySheets = new Set<number>();
        ss.dirtySheets.add(sheet.sheetId);
        return api;
      },
      setValue: (v: any) => api.setValues([[v]]),
      getBackgrounds: () => {
        loadSheetBackgrounds(ss, sheet, row + numRows - 1, col + numCols - 1);
        const out: string[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: string[] = [];
          for (let c = 0; c < numCols; c++) {
            rowArr.push(sheet.rows[row - 1 + r]?.[col - 1 + c]?.bg || '#ffffff');
          }
          out.push(rowArr);
        }
        return out;
      },
      setBackground: (bg: string) => {
        if (sheet.valuesLoaded) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) ensureLocalCell(ss, sheet, row + r, col + c).bg = bg;
          }
        }
        batchUpdateSheet(ss.id, [
          {
            repeatCell: {
              range: gridRange(),
              cell: { userEnteredFormat: { backgroundColor: hexToRgbObj(bg) } },
              fields: 'userEnteredFormat.backgroundColor'
            }
          }
        ]);
        return api;
      },
      setBackgrounds: (bgs: string[][]) => {
        const rows = bgs.map((rVals, ri) => ({
          values: rVals.map((bg, ci) => {
            if (sheet.valuesLoaded) ensureLocalCell(ss, sheet, row + ri, col + ci).bg = bg;
            return { userEnteredFormat: { backgroundColor: hexToRgbObj(bg) } };
          })
        }));
        batchUpdateSheet(ss.id, [
          {
            updateCells: {
              range: gridRange(),
              rows,
              fields: 'userEnteredFormat.backgroundColor'
            }
          }
        ]);
        return api;
      },
      getFontColors: () => {
        loadSheetFormats(ss, sheet, row + numRows - 1, col + numCols - 1);
        const out: string[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: string[] = [];
          for (let c = 0; c < numCols; c++) {
            rowArr.push(sheet.rows[row - 1 + r]?.[col - 1 + c]?.fontColor || '#0f172a');
          }
          out.push(rowArr);
        }
        return out;
      },
      setFontColor: (color: string) => {
        if (sheet.valuesLoaded) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) ensureLocalCell(ss, sheet, row + r, col + c).fontColor = color;
          }
        }
        batchUpdateSheet(ss.id, [
          {
            repeatCell: {
              range: gridRange(),
              cell: { userEnteredFormat: { textFormat: { foregroundColor: hexToRgbObj(color) } } },
              fields: 'userEnteredFormat.textFormat.foregroundColor'
            }
          }
        ]);
        return api;
      },
      setFontColors: (cs: string[][]) => {
        const rows = cs.map((rVals, ri) => ({
          values: rVals.map((color, ci) => {
            if (sheet.valuesLoaded) ensureLocalCell(ss, sheet, row + ri, col + ci).fontColor = color;
            return { userEnteredFormat: { textFormat: { foregroundColor: hexToRgbObj(color) } } };
          })
        }));
        batchUpdateSheet(ss.id, [
          {
            updateCells: {
              range: gridRange(),
              rows,
              fields: 'userEnteredFormat.textFormat.foregroundColor'
            }
          }
        ]);
        return api;
      },
      setFontWeight: (w: string) => {
        const bold = String(w || '').toLowerCase() === 'bold';
        if (sheet.valuesLoaded) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) ensureLocalCell(ss, sheet, row + r, col + c).fontWeight = w;
          }
        }
        batchUpdateSheet(ss.id, [
          {
            repeatCell: {
              range: gridRange(),
              cell: { userEnteredFormat: { textFormat: { bold } } },
              fields: 'userEnteredFormat.textFormat.bold'
            }
          }
        ]);
        return api;
      },
      getNumberFormats: () => {
        loadSheetFormats(ss, sheet, row + numRows - 1, col + numCols - 1);
        const out: string[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: string[] = [];
          for (let c = 0; c < numCols; c++) {
            rowArr.push(sheet.rows[row - 1 + r]?.[col - 1 + c]?.numberFormat || 'General');
          }
          out.push(rowArr);
        }
        return out;
      },
      setNumberFormat: (fmt: string) => {
        if (sheet.valuesLoaded) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) ensureLocalCell(ss, sheet, row + r, col + c).numberFormat = fmt;
          }
        }
        batchUpdateSheet(ss.id, [
          {
            repeatCell: {
              range: gridRange(),
              cell: { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: fmt } } },
              fields: 'userEnteredFormat.numberFormat'
            }
          }
        ]);
        return api;
      },
      setNumberFormats: (fmts: string[][]) => {
        const rows = fmts.map((rVals, ri) => ({
          values: rVals.map((fmt, ci) => {
            if (sheet.valuesLoaded) ensureLocalCell(ss, sheet, row + ri, col + ci).numberFormat = fmt;
            return { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: fmt } } };
          })
        }));
        batchUpdateSheet(ss.id, [
          {
            updateCells: {
              range: gridRange(),
              rows,
              fields: 'userEnteredFormat.numberFormat'
            }
          }
        ]);
        return api;
      },
      getDataValidation: () => {
        loadRangeValidations(ss, sheet, row, col, 1, 1);
        const key = `${row}:${col}`;
        const rule = sheet.validationCache.has(key)
          ? sheet.validationCache.get(key)
          : sheet.rows[row - 1]?.[col - 1]?.validation;
        return buildValidationWrapper(ss, sheet, rule);
      },
      getDataValidations: () => {
        loadRangeValidations(ss, sheet, row, col, numRows, numCols);
        const out: any[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: any[] = [];
          for (let c = 0; c < numCols; c++) {
            const absR = row + r;
            const absC = col + c;
            const key = `${absR}:${absC}`;
            const rule = sheet.validationCache.has(key)
              ? sheet.validationCache.get(key)
              : sheet.rows[absR - 1]?.[absC - 1]?.validation;
            rowArr.push(buildValidationWrapper(ss, sheet, rule));
          }
          out.push(rowArr);
        }
        return out;
      },
      setDataValidation: (rule: any) => {
        const extractRawValidation = (rObj: any): LiveValidationRule | null =>
          rObj?.__raw
            ? rObj.__raw
            : rObj
            ? {
                criteriaType: rObj.getCriteriaType(),
                criteriaValues: rObj.getCriteriaValues(),
                allowInvalid: rObj.getAllowInvalid()
              }
            : null;
        const toApiValidationRule = (rawRule: LiveValidationRule | null) => {
          if (!rawRule) return undefined;
          if (rawRule.criteriaType === 'VALUE_IN_LIST') {
            return {
              condition: {
                type: 'ONE_OF_LIST',
                values: (rawRule.criteriaValues[0] || []).map((v: any) => ({ userEnteredValue: String(v) }))
              },
              strict: !rawRule.allowInvalid,
              showCustomUi: true
            };
          }
          if (rawRule.criteriaType === 'VALUE_IN_RANGE') {
            const target = rawRule.criteriaValues[0];
            const formulaRef =
              typeof target === 'string'
                ? target
                : target?.__a1Full?.() || target?.getA1Notation?.() || '';
            if (formulaRef) {
              return {
                condition: {
                  type: 'ONE_OF_RANGE',
                  values: [{ userEnteredValue: formulaRef.startsWith('=') ? formulaRef : '=' + formulaRef }]
                },
                strict: !rawRule.allowInvalid,
                showCustomUi: true
              };
            }
          }
          return undefined;
        };

        const raw = extractRawValidation(rule);
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            sheet.validationCache.set(`${row + r}:${col + c}`, raw);
            if (sheet.valuesLoaded) {
              ensureLocalCell(ss, sheet, row + r, col + c).validation = raw;
            }
          }
        }
        const apiRule = toApiValidationRule(raw);
        if (apiRule) {
          batchUpdateSheet(ss.id, [
            {
              setDataValidation: {
                range: gridRange(),
                rule: apiRule
              }
            }
          ]);
        } else if (raw === null) {
          batchUpdateSheet(ss.id, [
            {
              setDataValidation: {
                range: gridRange()
              }
            }
          ]);
        }
        return api;
      },
      setDataValidations: (rules: any[][]) => {
        const extractRawValidation = (rObj: any): LiveValidationRule | null =>
          rObj?.__raw
            ? rObj.__raw
            : rObj
            ? {
                criteriaType: rObj.getCriteriaType(),
                criteriaValues: rObj.getCriteriaValues(),
                allowInvalid: rObj.getAllowInvalid()
              }
            : null;
        const toApiValidationRule = (rawRule: LiveValidationRule | null) => {
          if (!rawRule) return undefined;
          if (rawRule.criteriaType === 'VALUE_IN_LIST') {
            return {
              condition: {
                type: 'ONE_OF_LIST',
                values: (rawRule.criteriaValues[0] || []).map((v: any) => ({ userEnteredValue: String(v) }))
              },
              strict: !rawRule.allowInvalid,
              showCustomUi: true
            };
          }
          if (rawRule.criteriaType === 'VALUE_IN_RANGE') {
            const target = rawRule.criteriaValues[0];
            const formulaRef =
              typeof target === 'string'
                ? target
                : target?.__a1Full?.() || target?.getA1Notation?.() || '';
            if (formulaRef) {
              return {
                condition: {
                  type: 'ONE_OF_RANGE',
                  values: [{ userEnteredValue: formulaRef.startsWith('=') ? formulaRef : '=' + formulaRef }]
                },
                strict: !rawRule.allowInvalid,
                showCustomUi: true
              };
            }
          }
          return undefined;
        };

        const rows = rules.map((rVals, ri) => ({
          values: rVals.map((rule, ci) => {
            const raw = extractRawValidation(rule);
            sheet.validationCache.set(`${row + ri}:${col + ci}`, raw);
            if (sheet.valuesLoaded) {
              ensureLocalCell(ss, sheet, row + ri, col + ci).validation = raw;
            }
            const apiRule = toApiValidationRule(raw);
            return apiRule ? { dataValidation: apiRule } : {};
          })
        }));
        if (rows.length) {
          batchUpdateSheet(ss.id, [
            {
              updateCells: {
                range: gridRange(),
                rows,
                fields: 'dataValidation'
              }
            }
          ]);
        }
        return api;
      },
      getMergedRanges: () => {
        const rEnd = row + numRows - 1;
        const cEnd = col + numCols - 1;
        return sheet.merges
          .filter(m => !(m.row + m.numRows - 1 < row || m.row > rEnd || m.col + m.numCols - 1 < col || m.col > cEnd))
          .map(m => wrapRange(ss, sheet, m.row, m.col, m.numRows, m.numCols));
      },
      isPartOfMerge: () => api.getMergedRanges().length > 0,
      clearContent: () => {
        if (sheet.valuesLoaded) {
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) {
              const cell = ensureLocalCell(ss, sheet, row + r, col + c);
              cell.value = '';
              cell.display = '';
            }
          }
        }
        fetchGoogleJson(
          accessToken,
          `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}/values/${encodeURIComponent(a1Full())}:clear`,
          { method: 'POST', body: {} }
        );
        if (!ss.dirtySheets) ss.dirtySheets = new Set<number>();
        ss.dirtySheets.add(sheet.sheetId);
        return api;
      },
      copyTo: (dest: any, copyPasteType?: string, transposed = false) => {
        const pasteType = copyPasteType || 'PASTE_NORMAL';
        if (dest && typeof dest.__gridRange === 'function') {
          batchUpdateSheet(ss.id, [
            {
              copyPaste: {
                source: gridRange(),
                destination: dest.__gridRange(),
                pasteType,
                pasteOrientation: transposed ? 'TRANSPOSE' : 'NORMAL'
              }
            }
          ]);
          const destSheet: LiveSheetState | undefined = dest.__sheet;
          if (destSheet) {
            if (pasteType === 'PASTE_NORMAL' || pasteType === 'PASTE_VALUES') {
              destSheet.valuesLoaded = false;
              destSheet.loaded = false;
            }
            if (pasteType !== 'PASTE_VALUES') {
              destSheet.backgroundsLoaded = false;
              destSheet.formatsLoaded = false;
              destSheet.formatsLoadedMaxRow = 0;
              destSheet.formatsLoadedMaxCol = 0;
              destSheet.validationCache.clear();
            }
          }
        } else if (pasteType === 'PASTE_NORMAL' || pasteType === 'PASTE_VALUES') {
          dest.setValues(api.getValues());
        }
        return api;
      },
      protect: () => {
        const rec: any = {
          range: gridRange(),
          description: '',
          warningOnly: false,
          editors: { users: [userEmail], domainUsersCanEdit: false }
        };
        try {
          const res: any = batchUpdateSheet(ss.id, [
            {
              addProtectedRange: {
                protectedRange: {
                  range: gridRange(),
                  description: '',
                  warningOnly: false
                }
              }
            }
          ]);
          const created = res?.replies?.[0]?.addProtectedRange?.protectedRange;
          if (created) {
            Object.assign(rec, created);
          }
        } catch {
          // ignore permission restriction errors if caller just builds protection
        }
        sheet.protectedRanges.push(rec);
        return wrapProtectionRecord(ss, sheet, rec);
      }
    };
    return api;
  }

  function wrapConditionalRule(ss: LiveSpreadsheetState, sheet: LiveSheetState, rec: any): any {
    const makeBuilder = (clone: any): any => ({
      setRanges: (ranges: any[]) => {
        clone.ranges = ranges.map(r => ({
          sheetId: sheet.sheetId,
          startRowIndex: r.getRow() - 1,
          endRowIndex: r.getRow() - 1 + r.getNumRows(),
          startColumnIndex: r.getColumn() - 1,
          endColumnIndex: r.getColumn() - 1 + r.getNumColumns()
        }));
        return makeBuilder(clone);
      },
      setBackground: (bg: string) => {
        clone.booleanRule = clone.booleanRule || { format: {}, condition: {} };
        const rgb = hexToRgbObj(bg);
        clone.booleanRule.format.backgroundColor = rgb;
        clone.booleanRule.format.backgroundColorStyle = { rgbColor: rgb };
        return makeBuilder(clone);
      },
      setFontColor: (fc: string) => {
        clone.booleanRule = clone.booleanRule || { format: {}, condition: {} };
        clone.booleanRule.format.textFormat = clone.booleanRule.format.textFormat || {};
        const rgb = hexToRgbObj(fc);
        clone.booleanRule.format.textFormat.foregroundColor = rgb;
        clone.booleanRule.format.textFormat.foregroundColorStyle = { rgbColor: rgb };
        return makeBuilder(clone);
      },
      build: () => wrapConditionalRule(ss, sheet, clone)
    });

    const boolRule = rec.booleanRule || {};
    return {
      getRanges: () =>
        (rec.ranges || []).map((r: any) => {
          const sr = r.startRowIndex || 0;
          const sc = r.startColumnIndex || 0;
          const er = r.endRowIndex !== undefined ? r.endRowIndex : Math.max(sheet.maxRows, sheet.rows.length);
          const ec = r.endColumnIndex !== undefined ? r.endColumnIndex : Math.max(sheet.maxCols, 26);
          return wrapRange(ss, sheet, sr + 1, sc + 1, Math.max(1, er - sr), Math.max(1, ec - sc));
        }),
      getBooleanCondition: () => ({
        getBackground: () => {
          const hex = rgbObjToHex(
            boolRule.format?.backgroundColorStyle?.rgbColor || boolRule.format?.backgroundColor,
            ''
          );
          if (hex) return hex;
          if (boolRule.format?.backgroundColorStyle?.themeColor === 'BACKGROUND') return '#ffffff';
          return '';
        },
        getFontColor: () =>
          rgbObjToHex(
            boolRule.format?.textFormat?.foregroundColorStyle?.rgbColor ||
              boolRule.format?.textFormat?.foregroundColor,
            ''
          ),
        getCriteriaType: () => boolRule.condition?.type || '',
        getCriteriaValues: () => (boolRule.condition?.values || []).map((v: any) => v.userEnteredValue || '')
      }),
      copy: () => makeBuilder(JSON.parse(JSON.stringify(rec))),
      __raw: rec
    };
  }

  function wrapSheet(ss: LiveSpreadsheetState, sheet: LiveSheetState): any {
    const ssProxy = wrapSpreadsheet(ss);
    const maxPopulatedCols = () => {
      loadSheetValues(ss, sheet);
      return sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);
    };
    return {
      getName: () => sheet.title,
      getSheetId: () => sheet.sheetId,
      isSheetHidden: () => sheet.hidden,
      hideSheet: () => {
        sheet.hidden = true;
        batchUpdateSheet(ss.id, [
          {
            updateSheetProperties: {
              properties: { sheetId: sheet.sheetId, hidden: true },
              fields: 'hidden'
            }
          }
        ]);
      },
      showSheet: () => {
        sheet.hidden = false;
        batchUpdateSheet(ss.id, [
          {
            updateSheetProperties: {
              properties: { sheetId: sheet.sheetId, hidden: false },
              fields: 'hidden'
            }
          }
        ]);
      },
      getParent: () => ssProxy,
      getLastRow: () => {
        loadSheetValues(ss, sheet);
        for (let r = sheet.rows.length - 1; r >= 0; r--) {
          if (sheet.rows[r].some(c => c && c.value !== '' && c.value !== null && c.value !== undefined)) {
            return r + 1;
          }
        }
        return 0;
      },
      getLastColumn: () => {
        loadSheetValues(ss, sheet);
        let last = 0;
        for (const r of sheet.rows) {
          for (let c = r.length - 1; c >= 0; c--) {
            if (r[c] && r[c].value !== '' && r[c].value !== null && r[c].value !== undefined) {
              if (c + 1 > last) last = c + 1;
              break;
            }
          }
        }
        return last;
      },
      getMaxRows: () => Math.max(sheet.maxRows, sheet.rows.length, 100),
      getMaxColumns: () => Math.max(sheet.maxCols, maxPopulatedCols(), 26),
      getDataRange: () => {
        loadSheetValues(ss, sheet);
        const lr = Math.max(1, sheet.rows.length);
        const lc = Math.max(1, maxPopulatedCols());
        return wrapRange(ss, sheet, 1, 1, lr, lc);
      },
      getRange: (rowOrA1: number | string, col?: number, numRows?: number, numCols?: number) => {
        if (typeof rowOrA1 === 'string') {
          loadSheetValues(ss, sheet);
          const parsed = parseA1Notation(
            rowOrA1,
            Math.max(1, sheet.rows.length),
            Math.max(1, maxPopulatedCols())
          );
          return wrapRange(ss, sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        }
        return wrapRange(ss, sheet, rowOrA1, col || 1, numRows || 1, numCols || 1);
      },
      getRangeList: (a1Notations: string[]) => {
        const list = Array.isArray(a1Notations) ? a1Notations : [];
        const mr = Math.max(sheet.maxRows, sheet.rows.length, 100);
        const mc = Math.max(sheet.maxCols, 26);
        const ranges = list.map(a1 => {
          const parsed = parseA1Notation(String(a1), mr, mc);
          return wrapRange(ss, sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        });
        const rlApi: any = {
          getRanges: () => ranges,
          setBackground: (bg: string) => {
            if (!ranges.length) return rlApi;
            const rgb = hexToRgbObj(bg);
            const requests = ranges.map(rng => {
              if (sheet.valuesLoaded) {
                const r0 = rng.getRow();
                const c0 = rng.getColumn();
                const nr = rng.getNumRows();
                const nc = rng.getNumColumns();
                for (let r = 0; r < nr; r++) {
                  for (let c = 0; c < nc; c++) ensureLocalCell(ss, sheet, r0 + r, c0 + c).bg = bg;
                }
              }
              return {
                repeatCell: {
                  range: rng.__gridRange(),
                  cell: { userEnteredFormat: { backgroundColor: rgb } },
                  fields: 'userEnteredFormat.backgroundColor'
                }
              };
            });
            batchUpdateSheet(ss.id, requests);
            return rlApi;
          },
          setFontColor: (color: string) => {
            if (!ranges.length) return rlApi;
            const rgb = hexToRgbObj(color);
            const requests = ranges.map(rng => ({
              repeatCell: {
                range: rng.__gridRange(),
                cell: { userEnteredFormat: { textFormat: { foregroundColor: rgb } } },
                fields: 'userEnteredFormat.textFormat.foregroundColor'
              }
            }));
            batchUpdateSheet(ss.id, requests);
            return rlApi;
          },
          setFontWeight: (w: string) => {
            if (!ranges.length) return rlApi;
            const bold = String(w || '').toLowerCase() === 'bold';
            const requests = ranges.map(rng => ({
              repeatCell: {
                range: rng.__gridRange(),
                cell: { userEnteredFormat: { textFormat: { bold } } },
                fields: 'userEnteredFormat.textFormat.bold'
              }
            }));
            batchUpdateSheet(ss.id, requests);
            return rlApi;
          },
          clearContent: () => {
            if (!ranges.length) return rlApi;
            const requests = ranges.map(rng => ({
              updateCells: {
                range: rng.__gridRange(),
                fields: 'userEnteredValue'
              }
            }));
            batchUpdateSheet(ss.id, requests);
            sheet.valuesLoaded = false;
            return rlApi;
          }
        };
        return rlApi;
      },
      insertRowsAfter: (afterPos: number, howMany: number) => {
        if (sheet.valuesLoaded) {
          const blanks: LiveCell[][] = Array.from({ length: howMany }, () => []);
          sheet.rows.splice(afterPos, 0, ...blanks);
        }
        sheet.maxRows += howMany;
        if (sheet.formatsLoaded) sheet.formatsLoadedMaxRow += howMany;
        batchUpdateSheet(ss.id, [
          {
            insertDimension: {
              range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: afterPos, endIndex: afterPos + howMany },
              inheritFromBefore: true
            }
          }
        ]);
      },
      deleteRow: (rowPos: number) => {
        if (sheet.valuesLoaded) sheet.rows.splice(rowPos - 1, 1);
        batchUpdateSheet(ss.id, [
          {
            deleteDimension: {
              range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: rowPos - 1, endIndex: rowPos }
            }
          }
        ]);
      },
      deleteRows: (rowPos: number, howMany: number) => {
        if (sheet.valuesLoaded) sheet.rows.splice(rowPos - 1, howMany);
        batchUpdateSheet(ss.id, [
          {
            deleteDimension: {
              range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: rowPos - 1, endIndex: rowPos - 1 + howMany }
            }
          }
        ]);
      },
      getConditionalFormatRules: () => {
        loadSheetExtras(ss);
        return sheet.conditionalRules.map(r => wrapConditionalRule(ss, sheet, r));
      },
      setConditionalFormatRules: (rules: any[]) => {
        loadSheetExtras(ss);
        const prevCount = sheet.conditionalRules.length;
        const nextRaw = rules.map(r => r.__raw).filter(Boolean);
        const requests: any[] = [];
        for (let i = prevCount - 1; i >= 0; i--) {
          requests.push({ deleteConditionalFormatRule: { sheetId: sheet.sheetId, index: i } });
        }
        nextRaw.forEach((rule, idx) => {
          requests.push({ addConditionalFormatRule: { rule, index: idx } });
        });
        if (requests.length) {
          try {
            batchUpdateSheet(ss.id, requests);
          } catch {
            // keep local state even if complex rule fails
          }
        }
        sheet.conditionalRules = nextRaw;
      },
      getProtections: (type?: string) => {
        loadSheetExtras(ss);
        const list = sheet.protectedRanges || [];
        const isRangeProtection = (p: any): boolean => {
          const r = p?.range;
          if (!r) return false;
          return (
            r.startRowIndex !== undefined ||
            r.endRowIndex !== undefined ||
            r.startColumnIndex !== undefined ||
            r.endColumnIndex !== undefined
          );
        };
        const filtered =
          type === 'SHEET'
            ? list.filter((p: any) => !isRangeProtection(p))
            : type === 'RANGE'
            ? list.filter(isRangeProtection)
            : list;
        return filtered.map((p: any) => wrapProtectionRecord(ss, sheet, p));
      }
    };
  }

  function wrapSpreadsheet(ss: LiveSpreadsheetState): any {
    return {
      getId: () => ss.id,
      getName: () => ss.title,
      getUrl: () => ss.url,
      getSpreadsheetTimeZone: () => ss.timeZone,
      getSheets: () => ss.sheets.map(sh => wrapSheet(ss, sh)),
      getSheetByName: (name: string) => {
        const found = ss.sheets.find(s => s.title === name);
        return found ? wrapSheet(ss, found) : null;
      }
    };
  }

  const SpreadsheetApp = {
    openById: (id: string) => {
      if (ssCache.has(id)) return wrapSpreadsheet(ssCache.get(id)!);
      let meta: any;
      let hasGridData = false;
      let hasBackgroundData = false;
      const wantBg = !!options.includeBackgroundsOnOpen;
      if (wantBg) {
        try {
          // Single API Read request for metadata + values + background colors (PAC: 1 req/store instead of 13)
          meta = fetchGoogleJson<any>(
            accessToken,
            `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(id)}` +
              `?includeGridData=true` +
              `&fields=spreadsheetId,spreadsheetUrl,properties(title,timeZone),sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),merges,data(rowData(values(effectiveValue,formattedValue,effectiveFormat(backgroundColor,backgroundColorStyle)))))`
          );
          hasGridData = true;
          hasBackgroundData = true;
        } catch (err: any) {
          const code = err instanceof GoogleWorkspaceError ? err.statusCode : 0;
          if (code === 401 || code === 403 || code === 404 || code === 429) {
            throw err;
          }
        }
      }
      if (!meta) {
        try {
          // Single API Read request for metadata + all sheet values (cuts quota usage 3x vs metadata + 2x batchGet)
          meta = fetchGoogleJson<any>(
            accessToken,
            `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(id)}` +
              `?includeGridData=true` +
              `&fields=spreadsheetId,spreadsheetUrl,properties(title,timeZone),sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),merges,data(rowData(values(effectiveValue,formattedValue))))`
          );
          hasGridData = true;
        } catch (err: any) {
          const code = err instanceof GoogleWorkspaceError ? err.statusCode : 0;
          if (code === 401 || code === 403 || code === 404 || code === 429) {
            throw err;
          }
          // Fallback to metadata-only fetch for oversized workbooks or transient response errors
          meta = fetchGoogleJson<any>(
            accessToken,
            `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(id)}` +
              `?fields=spreadsheetId,spreadsheetUrl,properties(title,timeZone),sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),merges)`
          );
        }
      }
      const ssState: LiveSpreadsheetState = {
        id: meta.spreadsheetId || id,
        title: meta.properties?.title || 'Spreadsheet',
        url: meta.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`,
        timeZone: meta.properties?.timeZone || 'Asia/Jakarta',
        extrasLoaded: false,
        sheets: (meta.sheets || []).map((s: any) => {
          const sh: LiveSheetState = {
            sheetId: s.properties?.sheetId ?? 0,
            title: s.properties?.title || 'Sheet1',
            hidden: !!s.properties?.hidden,
            maxRows: s.properties?.gridProperties?.rowCount ?? 1000,
            maxCols: s.properties?.gridProperties?.columnCount ?? 26,
            merges: (s.merges || []).map((m: any) => ({
              row: (m.startRowIndex || 0) + 1,
              col: (m.startColumnIndex || 0) + 1,
              numRows: (m.endRowIndex || 1) - (m.startRowIndex || 0),
              numCols: (m.endColumnIndex || 1) - (m.startColumnIndex || 0)
            })),
            conditionalRules: [],
            protectedRanges: [],
            loaded: false,
            valuesLoaded: false,
            backgroundsLoaded: false,
            formatsLoaded: false,
            formatsLoadedMaxRow: 0,
            formatsLoadedMaxCol: 0,
            validationCache: new Map<string, LiveValidationRule | null>(),
            rows: []
          };
          if (hasGridData) {
            applySheetGridRowData(sh, s.data?.[0]?.rowData, hasBackgroundData);
          }
          return sh;
        })
      };
      ssCache.set(id, ssState);
      return wrapSpreadsheet(ssState);
    },
    flush: () => {
      // Invalidate cached values on sibling sheets of mutated spreadsheets so formula tabs (e.g. UPDATE) re-read fresh recalculated values
      for (const ssState of ssCache.values()) {
        if (!ssState.dirtySheets || ssState.dirtySheets.size === 0) continue;
        for (const sh of ssState.sheets) {
          if (!ssState.dirtySheets.has(sh.sheetId)) {
            sh.valuesLoaded = false;
            sh.loaded = false;
            sh.rows = [];
          }
        }
        ssState.dirtySheets.clear();
      }
    },
    CopyPasteType: {
      PASTE_NORMAL: 'PASTE_NORMAL',
      PASTE_VALUES: 'PASTE_VALUES',
      PASTE_FORMAT: 'PASTE_FORMAT',
      PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION',
      PASTE_FORMULA: 'PASTE_FORMULA',
      PASTE_NO_BORDERS: 'PASTE_NO_BORDERS',
      PASTE_COLUMN_WIDTHS: 'PASTE_COLUMN_WIDTHS'
    },
    ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
    DataValidationCriteria: { VALUE_IN_LIST: 'VALUE_IN_LIST', VALUE_IN_RANGE: 'VALUE_IN_RANGE' }
  };

  const DriveApp = {
    Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', DOMAIN: 'DOMAIN', PRIVATE: 'PRIVATE' },
    Permission: { VIEW: 'VIEW', EDIT: 'EDIT', COMMENT: 'COMMENT' },
    getFolderById: (id: string) => wrapFolder(driveGet(id)),
    getFileById: (id: string) => wrapFile(driveGet(id)),
    getFoldersByName: (name: string) => {
      const escaped = String(name || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
      const items = driveListAll(
        `mimeType = '${LIVE_MIME_MAP.FOLDER}' and trashed = false and name = '${escaped}'`
      );
      return makeIterator(items.map(wrapFolder));
    },
    createFolder: (name: string) => {
      const created = fetchGoogleJson<any>(
        accessToken,
        'https://www.googleapis.com/drive/v3/files?supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,webViewLink',
        { method: 'POST', body: { name, mimeType: LIVE_MIME_MAP.FOLDER } }
      );
      fileMetaCache.set(created.id, created);
      invalidateGlobalDriveCacheForUser(userKey);
      return wrapFolder(created);
    }
  };

  const Drive = {
    Files: {
      list: (params: { q?: string; pageSize?: number; maxResults?: number; pageToken?: string } = {}) => {
        const q = params?.q || 'trashed = false';
        const pageSize = String(params.pageSize || params.maxResults || 1000);
        const cacheKey = params.pageToken ? '' : `${userKey}::dlist::${pageSize}::${q}`;
        if (cacheKey) {
          const cached = getGlobalDriveCache(cacheKey);
          if (cached) return cached;
        }
        const urlParams = new URLSearchParams({
          q,
          pageSize,
          supportsAllDrives: 'true',
          includeItemsFromAllDrives: 'true',
          fields: 'nextPageToken,files(id,name,mimeType,modifiedTime,webViewLink,shortcutDetails)'
        });
        if (params.pageToken) urlParams.set('pageToken', params.pageToken);
        const res = fetchGoogleJson<{ files?: any[]; nextPageToken?: string }>(
          accessToken,
          `https://www.googleapis.com/drive/v3/files?${urlParams.toString()}`
        );
        const mapped = (res.files || []).map(f => ({
          id: f.id,
          name: f.name,
          title: f.name,
          mimeType: f.mimeType,
          modifiedTime: f.modifiedTime,
          modifiedDate: f.modifiedTime,
          shortcutDetails: f.shortcutDetails
        }));
        const out = { files: mapped, items: mapped, nextPageToken: res.nextPageToken || null };
        if (cacheKey) setGlobalDriveCache(cacheKey, out);
        return out;
      },
      get: (fileId: string) => {
        const f = driveGet(fileId);
        return {
          id: f.id,
          name: f.name,
          title: f.name,
          mimeType: f.mimeType,
          modifiedTime: f.modifiedTime,
          modifiedDate: f.modifiedTime
        };
      },
      copy: (resource: { name?: string; title?: string; mimeType?: string }, fileId: string) => {
        const copied = fetchGoogleJson<any>(
          accessToken,
          `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}/copy?supportsAllDrives=true&fields=id,name,mimeType,modifiedTime`,
          {
            method: 'POST',
            body: {
              name: resource?.name || resource?.title,
              mimeType: resource?.mimeType || LIVE_MIME_MAP.GOOGLE_SHEETS
            }
          }
        );
        if (!copied?.id) throw new GoogleWorkspaceError('Drive.Files.copy gagal menyalin file.', 500);
        invalidateGlobalDriveCacheForUser(userKey);
        return { id: copied.id, name: copied.name };
      },
      create: (resource: { name?: string; title?: string; mimeType?: string; parents?: string[] }, mediaBlob?: any) => {
        const metaObj: Record<string, any> = {
          name: resource?.name || resource?.title || 'Untitled',
          mimeType: resource?.mimeType || LIVE_MIME_MAP.GOOGLE_SHEETS
        };
        if (Array.isArray(resource?.parents) && resource.parents.length) {
          metaObj.parents = resource.parents;
        }
        if (mediaBlob && typeof mediaBlob.getBytes === 'function') {
          const boundary = 'cc_edas_boundary_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 10);
          const contentMime = (typeof mediaBlob.getContentType === 'function' && mediaBlob.getContentType()) || 'application/octet-stream';
          const fileBytes = Buffer.from(mediaBlob.getBytes());
          const part1 = Buffer.from(
            `--${boundary}\r\n` +
              `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
              `${JSON.stringify(metaObj)}\r\n` +
              `--${boundary}\r\n` +
              `Content-Type: ${contentMime}\r\n\r\n`,
            'utf8'
          );
          const part2 = Buffer.from(`\r\n--${boundary}--\r\n`, 'utf8');
          const multipartBuf = Buffer.concat([part1, fileBytes, part2]);
          const resp = syncGoogleRequest(
            accessToken,
            'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id,name,mimeType',
            {
              method: 'POST',
              headers: {
                'Content-Type': `multipart/related; boundary=${boundary}`
              },
              bodyBase64: multipartBuf.toString('base64')
            }
          );
          if (!resp.ok) {
            let errMsg = `Drive.Files.create gagal (HTTP ${resp.status})`;
            try {
              const parsed = resp.bodyText ? JSON.parse(resp.bodyText) : null;
              if (parsed?.error?.message) errMsg = parsed.error.message;
            } catch {}
            throw new GoogleWorkspaceError(errMsg, resp.status);
          }
          const created = resp.bodyText ? JSON.parse(resp.bodyText) : {};
          if (!created?.id) throw new GoogleWorkspaceError('Drive.Files.create gagal membuat file.', 500);
          invalidateGlobalDriveCacheForUser(userKey);
          return { id: created.id, name: created.name, mimeType: created.mimeType };
        }
        const created = fetchGoogleJson<any>(
          accessToken,
          'https://www.googleapis.com/drive/v3/files?supportsAllDrives=true&fields=id,name,mimeType',
          { method: 'POST', body: metaObj }
        );
        if (!created?.id) throw new GoogleWorkspaceError('Drive.Files.create gagal membuat file.', 500);
        invalidateGlobalDriveCacheForUser(userKey);
        return { id: created.id, name: created.name, mimeType: created.mimeType };
      },
      remove: (fileId: string) => {
        ssCache.delete(fileId);
        const resp = syncGoogleRequest(
          accessToken,
          `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?supportsAllDrives=true`,
          { method: 'DELETE' }
        );
        if (!resp.ok && resp.status !== 404) {
          throw new GoogleWorkspaceError(`Drive.Files.remove gagal (HTTP ${resp.status})`, resp.status);
        }
        invalidateGlobalDriveCacheForUser(userKey);
        return { ok: true };
      }
    }
  };

  return { SpreadsheetApp, DriveApp, Drive };
}
