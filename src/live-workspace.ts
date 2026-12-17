import { fetchGoogleJson, GoogleWorkspaceError, syncGoogleRequest } from './google-sync-client.js';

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
  loaded: boolean;
  rows: LiveCell[][];
}

interface LiveSpreadsheetState {
  id: string;
  title: string;
  url: string;
  timeZone: string;
  sheets: LiveSheetState[];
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

function parseA1Notation(a1: string, maxRows: number, maxCols: number): { sheetName?: string; row: number; col: number; numRows: number; numCols: number } {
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
  const full = clean.length === 3
    ? clean.split('').map(ch => ch + ch).join('')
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
  const HH = map.hour === '24' ? '00' : (map.hour || '00');
  const mm = map.minute || '00';
  const ss = map.second || '00';
  const m1 = Number(MM);
  const d1 = Number(dd);
  if (pattern === 'dd/MM/yyyy') return `${dd}/${MM}/${yyyy}`;
  return `${yyyy}-${MM}-${dd} ${HH}:${mm}:${ss}`;
}

export function createLiveWorkspaceServices(
  accessToken: string,
  userEmail: string,
  wrapBlob: (bytes: Buffer, contentType: string, name: string) => any
) {
  const ssCache = new Map<string, LiveSpreadsheetState>();
  const fileMetaCache = new Map<string, any>();

  function driveGet(fileId: string) {
    if (fileMetaCache.has(fileId)) return fileMetaCache.get(fileId);
    const url =
      `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}` +
      `?supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,createdTime,webViewLink,shortcutDetails`;
    const f = fetchGoogleJson<any>(accessToken, url);
    fileMetaCache.set(fileId, f);
    return f;
  }

  function driveListAll(q: string, pageSize = 1000): any[] {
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
      },
      setSharing: (_access: string, _permission: string) => fileApi,
      getBlob: () => {
        if (String(meta.mimeType || '').startsWith('application/vnd.google-apps.')) {
          const exportMime = meta.mimeType === LIVE_MIME_MAP.GOOGLE_DOCS ? 'application/pdf' : 'application/pdf';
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
        return wrapBlob(Buffer.from(resp.bodyBase64 || '', 'base64'), resp.contentType || meta.mimeType || 'application/octet-stream', meta.name || 'file');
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
        const items = driveListAll(`'${folderId}' in parents and trashed = false and mimeType = '${LIVE_MIME_MAP.FOLDER}'`);
        items.forEach(it => fileMetaCache.set(it.id, it));
        return makeIterator(items.map(wrapFolder));
      },
      getFoldersByName: (name: string) => {
        const escaped = String(name || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
        const items = driveListAll(`'${folderId}' in parents and trashed = false and mimeType = '${LIVE_MIME_MAP.FOLDER}' and name = '${escaped}'`);
        items.forEach(it => fileMetaCache.set(it.id, it));
        return makeIterator(items.map(wrapFolder));
      },
      getFiles: () => {
        const items = driveListAll(`'${folderId}' in parents and trashed = false and mimeType != '${LIVE_MIME_MAP.FOLDER}'`);
        items.forEach(it => fileMetaCache.set(it.id, it));
        return makeIterator(items.map(wrapFile));
      },
      getFilesByName: (name: string) => {
        const escaped = String(name || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
        const items = driveListAll(`'${folderId}' in parents and trashed = false and mimeType != '${LIVE_MIME_MAP.FOLDER}' and name = '${escaped}'`);
        items.forEach(it => fileMetaCache.set(it.id, it));
        return makeIterator(items.map(wrapFile));
      },
      getFilesByType: (mimeType: string) => {
        const items = driveListAll(`'${folderId}' in parents and trashed = false and mimeType = '${mimeType}'`);
        items.forEach(it => fileMetaCache.set(it.id, it));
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
          Buffer.from(`--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${metaPart}\r\n--${boundary}\r\nContent-Type: ${fileMime}\r\n\r\n`, 'utf8'),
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
  const MAX_LOADED_SHEETS = 15;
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
      }
    }
  }

  function loadSheetGrid(ss: LiveSpreadsheetState, sheet: LiveSheetState) {
    if (sheet.loaded) {
      touchLoadedSheet(sheet);
      return;
    }
    const rangeParam = `'${sheet.title.replace(/'/g, "''")}'`;
    const url =
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}` +
      `?ranges=${encodeURIComponent(rangeParam)}&includeGridData=true` +
      `&fields=sheets(data(rowData(values(effectiveValue,formattedValue,effectiveFormat(backgroundColor,textFormat(foregroundColor,bold),numberFormat),dataValidation))))`;
    const data = fetchGoogleJson<any>(accessToken, url);
    const rowData: any[] = data?.sheets?.[0]?.data?.[0]?.rowData || [];
    sheet.rows = rowData.map(r => {
      const vals: any[] = r.values || [];
      return vals.map(cell => {
        if (!cell || (!cell.effectiveValue && cell.formattedValue === undefined && !cell.effectiveFormat && !cell.dataValidation)) {
          return EMPTY_CELL;
        }
        const eff = cell.effectiveValue || {};
        const fmtType = cell.effectiveFormat?.numberFormat?.type || '';
        let value: any = '';
        if (eff.numberValue !== undefined) {
          if (fmtType === 'DATE' || fmtType === 'DATE_TIME' || fmtType === 'TIME') {
            value = sheetsSerialToDate(Number(eff.numberValue));
          } else {
            value = Number(eff.numberValue);
          }
        } else if (eff.boolValue !== undefined) {
          value = Boolean(eff.boolValue);
        } else if (eff.stringValue !== undefined) {
          value = String(eff.stringValue);
        }
        const display =
          cell.formattedValue !== undefined
            ? String(cell.formattedValue)
            : value instanceof Date
            ? formatDateInJakarta(value, 'dd/MM/yyyy')
            : String(value ?? '');

        let validation: LiveValidationRule | null = null;
        if (cell.dataValidation?.condition) {
          const cond = cell.dataValidation.condition;
          if (cond.type === 'ONE_OF_LIST') {
            validation = {
              criteriaType: 'VALUE_IN_LIST',
              criteriaValues: [(cond.values || []).map((v: any) => v.userEnteredValue || ''), true],
              allowInvalid: !cell.dataValidation.strict
            };
          } else if (cond.type === 'ONE_OF_RANGE') {
            const formula = String(cond.values?.[0]?.userEnteredValue || '').replace(/^=/, '');
            validation = {
              criteriaType: 'VALUE_IN_RANGE',
              criteriaValues: [formula],
              allowInvalid: !cell.dataValidation.strict
            };
          }
        }

        return {
          value,
          display,
          bg: rgbObjToHex(cell.effectiveFormat?.backgroundColor, '#ffffff'),
          fontColor: rgbObjToHex(cell.effectiveFormat?.textFormat?.foregroundColor, '#0f172a'),
          fontWeight: cell.effectiveFormat?.textFormat?.bold ? 'bold' : 'normal',
          numberFormat: cell.effectiveFormat?.numberFormat?.pattern || 'General',
          validation
        };
      });
    });
    sheet.loaded = true;
    touchLoadedSheet(sheet);
  }

  function ensureLocalCell(sheet: LiveSheetState, row1: number, col1: number): LiveCell {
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
    const parsed = parseA1Notation(ref, currentSheet.maxRows, currentSheet.maxCols);
    const targetSheet = parsed.sheetName
      ? ss.sheets.find(s => s.title === parsed.sheetName) || currentSheet
      : currentSheet;
    return wrapRange(ss, targetSheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
  }

  function buildValidationWrapper(ss: LiveSpreadsheetState, sheet: LiveSheetState, rule: LiveValidationRule | null | undefined) {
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
    if (!requests.length) return;
    fetchGoogleJson(
      accessToken,
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ssId)}:batchUpdate`,
      { method: 'POST', body: { requests } }
    );
  }

  function wrapRange(ss: LiveSpreadsheetState, sheet: LiveSheetState, row: number, col: number, numRows: number, numCols: number): any {
    loadSheetGrid(ss, sheet);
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
      getSheet: () => sheetProxy,
      getRow: () => row,
      getColumn: () => col,
      getNumRows: () => numRows,
      getNumColumns: () => numCols,
      getLastRow: () => row + numRows - 1,
      getLastColumn: () => col + numCols - 1,
      getA1Notation: a1Local,
      getValues: () => {
        loadSheetGrid(ss, sheet);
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
        loadSheetGrid(ss, sheet);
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
        loadSheetGrid(ss, sheet);
        const serialized = vals.map((rVals, ri) =>
          rVals.map((v, ci) => {
            const cell = ensureLocalCell(sheet, row + ri, col + ci);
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
        return api;
      },
      setValue: (v: any) => api.setValues([[v]]),
      getBackgrounds: () => {
        loadSheetGrid(ss, sheet);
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
        loadSheetGrid(ss, sheet);
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureLocalCell(sheet, row + r, col + c).bg = bg;
        }
        batchUpdateSheet(ss.id, [{
          repeatCell: {
            range: gridRange(),
            cell: { userEnteredFormat: { backgroundColor: hexToRgbObj(bg) } },
            fields: 'userEnteredFormat.backgroundColor'
          }
        }]);
        return api;
      },
      setBackgrounds: (bgs: string[][]) => {
        loadSheetGrid(ss, sheet);
        const rows = bgs.map((rVals, ri) => ({
          values: rVals.map((bg, ci) => {
            ensureLocalCell(sheet, row + ri, col + ci).bg = bg;
            return { userEnteredFormat: { backgroundColor: hexToRgbObj(bg) } };
          })
        }));
        batchUpdateSheet(ss.id, [{
          updateCells: {
            range: gridRange(),
            rows,
            fields: 'userEnteredFormat.backgroundColor'
          }
        }]);
        return api;
      },
      getFontColors: () => {
        loadSheetGrid(ss, sheet);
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
        loadSheetGrid(ss, sheet);
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureLocalCell(sheet, row + r, col + c).fontColor = color;
        }
        batchUpdateSheet(ss.id, [{
          repeatCell: {
            range: gridRange(),
            cell: { userEnteredFormat: { textFormat: { foregroundColor: hexToRgbObj(color) } } },
            fields: 'userEnteredFormat.textFormat.foregroundColor'
          }
        }]);
        return api;
      },
      setFontColors: (cs: string[][]) => {
        loadSheetGrid(ss, sheet);
        const rows = cs.map((rVals, ri) => ({
          values: rVals.map((color, ci) => {
            ensureLocalCell(sheet, row + ri, col + ci).fontColor = color;
            return { userEnteredFormat: { textFormat: { foregroundColor: hexToRgbObj(color) } } };
          })
        }));
        batchUpdateSheet(ss.id, [{
          updateCells: {
            range: gridRange(),
            rows,
            fields: 'userEnteredFormat.textFormat.foregroundColor'
          }
        }]);
        return api;
      },
      setFontWeight: (w: string) => {
        loadSheetGrid(ss, sheet);
        const bold = String(w || '').toLowerCase() === 'bold';
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureLocalCell(sheet, row + r, col + c).fontWeight = w;
        }
        batchUpdateSheet(ss.id, [{
          repeatCell: {
            range: gridRange(),
            cell: { userEnteredFormat: { textFormat: { bold } } },
            fields: 'userEnteredFormat.textFormat.bold'
          }
        }]);
        return api;
      },
      getNumberFormats: () => {
        loadSheetGrid(ss, sheet);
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
        loadSheetGrid(ss, sheet);
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureLocalCell(sheet, row + r, col + c).numberFormat = fmt;
        }
        batchUpdateSheet(ss.id, [{
          repeatCell: {
            range: gridRange(),
            cell: { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: fmt } } },
            fields: 'userEnteredFormat.numberFormat'
          }
        }]);
        return api;
      },
      setNumberFormats: (fmts: string[][]) => {
        loadSheetGrid(ss, sheet);
        const rows = fmts.map((rVals, ri) => ({
          values: rVals.map((fmt, ci) => {
            ensureLocalCell(sheet, row + ri, col + ci).numberFormat = fmt;
            return { userEnteredFormat: { numberFormat: { type: 'NUMBER', pattern: fmt } } };
          })
        }));
        batchUpdateSheet(ss.id, [{
          updateCells: {
            range: gridRange(),
            rows,
            fields: 'userEnteredFormat.numberFormat'
          }
        }]);
        return api;
      },
      getDataValidation: () => {
        loadSheetGrid(ss, sheet);
        const cell = sheet.rows[row - 1]?.[col - 1];
        return buildValidationWrapper(ss, sheet, cell?.validation);
      },
      getDataValidations: () => {
        loadSheetGrid(ss, sheet);
        const out: any[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: any[] = [];
          for (let c = 0; c < numCols; c++) {
            rowArr.push(buildValidationWrapper(ss, sheet, sheet.rows[row - 1 + r]?.[col - 1 + c]?.validation));
          }
          out.push(rowArr);
        }
        return out;
      },
      setDataValidation: (rule: any) => {
        const raw: LiveValidationRule | null = rule?.__raw
          ? rule.__raw
          : rule
          ? { criteriaType: rule.getCriteriaType(), criteriaValues: rule.getCriteriaValues(), allowInvalid: rule.getAllowInvalid() }
          : null;
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureLocalCell(sheet, row + r, col + c).validation = raw;
        }
        if (raw && raw.criteriaType === 'VALUE_IN_LIST') {
          batchUpdateSheet(ss.id, [{
            setDataValidation: {
              range: gridRange(),
              rule: {
                condition: {
                  type: 'ONE_OF_LIST',
                  values: (raw.criteriaValues[0] || []).map((v: any) => ({ userEnteredValue: String(v) }))
                },
                strict: !raw.allowInvalid,
                showCustomUi: true
              }
            }
          }]);
        } else if (raw && raw.criteriaType === 'VALUE_IN_RANGE') {
          const formulaRef = typeof raw.criteriaValues[0] === 'string'
            ? raw.criteriaValues[0]
            : raw.criteriaValues[0]?.getA1Notation?.() || '';
          if (formulaRef) {
            batchUpdateSheet(ss.id, [{
              setDataValidation: {
                range: gridRange(),
                rule: {
                  condition: {
                    type: 'ONE_OF_RANGE',
                    values: [{ userEnteredValue: formulaRef.startsWith('=') ? formulaRef : '=' + formulaRef }]
                  },
                  strict: !raw.allowInvalid,
                  showCustomUi: true
                }
              }
            }]);
          }
        }
        return api;
      },
      setDataValidations: (rules: any[][]) => {
        for (let r = 0; r < rules.length; r++) {
          for (let c = 0; c < rules[r].length; c++) {
            const rule = rules[r][c];
            ensureLocalCell(sheet, row + r, col + c).validation = rule?.__raw || (rule
              ? { criteriaType: rule.getCriteriaType(), criteriaValues: rule.getCriteriaValues(), allowInvalid: rule.getAllowInvalid() }
              : null);
          }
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
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            const cell = ensureLocalCell(sheet, row + r, col + c);
            cell.value = '';
            cell.display = '';
          }
        }
        fetchGoogleJson(
          accessToken,
          `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}/values/${encodeURIComponent(a1Full())}:clear`,
          { method: 'POST', body: {} }
        );
        return api;
      },
      copyTo: (dest: any) => {
        dest.setValues(api.getValues());
        return api;
      },
      protect: () => {
        const state = { description: '', warningOnly: false, editors: [userEmail] };
        let protectedRangeId: number | null = null;
        try {
          const res: any = fetchGoogleJson(
            accessToken,
            `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(ss.id)}:batchUpdate`,
            {
              method: 'POST',
              body: {
                requests: [{
                  addProtectedRange: {
                    protectedRange: {
                      range: gridRange(),
                      description: state.description,
                      warningOnly: false
                    }
                  }
                }]
              }
            }
          );
          protectedRangeId = res?.replies?.[0]?.addProtectedRange?.protectedRange?.protectedRangeId ?? null;
        } catch {
          // ignore if caller only inspects permission
        }
        const protApi: any = {
          getDescription: () => state.description,
          setDescription: (d: string) => {
            state.description = d;
            if (protectedRangeId !== null) {
              batchUpdateSheet(ss.id, [{
                updateProtectedRange: {
                  protectedRange: { protectedRangeId, description: d },
                  fields: 'description'
                }
              }]);
            }
            return protApi;
          },
          getRange: () => api,
          getEditors: () => state.editors.map(e => ({ getEmail: () => e })),
          removeEditors: (emails: any[]) => {
            const set = new Set(emails.map(e => (typeof e === 'string' ? e : e.getEmail())));
            state.editors = state.editors.filter(e => !set.has(e));
            return protApi;
          },
          addEditor: (email: any) => {
            const e = typeof email === 'string' ? email : email.getEmail();
            if (!state.editors.includes(e)) state.editors.push(e);
            return protApi;
          },
          setWarningOnly: (w: boolean) => {
            state.warningOnly = !!w;
            if (protectedRangeId !== null) {
              batchUpdateSheet(ss.id, [{
                updateProtectedRange: {
                  protectedRange: { protectedRangeId, warningOnly: !!w },
                  fields: 'warningOnly'
                }
              }]);
            }
            return protApi;
          },
          remove: () => {
            if (protectedRangeId !== null) {
              batchUpdateSheet(ss.id, [{ deleteProtectedRange: { protectedRangeId } }]);
            }
          }
        };
        return protApi;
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
        clone.booleanRule.format.backgroundColor = hexToRgbObj(bg);
        return makeBuilder(clone);
      },
      setFontColor: (fc: string) => {
        clone.booleanRule = clone.booleanRule || { format: {}, condition: {} };
        clone.booleanRule.format.textFormat = clone.booleanRule.format.textFormat || {};
        clone.booleanRule.format.textFormat.foregroundColor = hexToRgbObj(fc);
        return makeBuilder(clone);
      },
      build: () => wrapConditionalRule(ss, sheet, clone)
    });

    const boolRule = rec.booleanRule || {};
    return {
      getRanges: () => (rec.ranges || []).map((r: any) =>
        wrapRange(ss, sheet, (r.startRowIndex || 0) + 1, (r.startColumnIndex || 0) + 1, (r.endRowIndex || 1) - (r.startRowIndex || 0), (r.endColumnIndex || 1) - (r.startColumnIndex || 0))
      ),
      getBooleanCondition: () => ({
        getBackground: () => rgbObjToHex(boolRule.format?.backgroundColor, ''),
        getFontColor: () => rgbObjToHex(boolRule.format?.textFormat?.foregroundColor, ''),
        getCriteriaType: () => boolRule.condition?.type || '',
        getCriteriaValues: () => (boolRule.condition?.values || []).map((v: any) => v.userEnteredValue || '')
      }),
      copy: () => makeBuilder(JSON.parse(JSON.stringify(rec))),
      __raw: rec
    };
  }

  function wrapSheet(ss: LiveSpreadsheetState, sheet: LiveSheetState): any {
    const ssProxy = wrapSpreadsheet(ss);
    const maxCols = () => {
      loadSheetGrid(ss, sheet);
      return sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);
    };
    return {
      getName: () => sheet.title,
      getSheetId: () => sheet.sheetId,
      isSheetHidden: () => sheet.hidden,
      hideSheet: () => {
        sheet.hidden = true;
        batchUpdateSheet(ss.id, [{
          updateSheetProperties: {
            properties: { sheetId: sheet.sheetId, hidden: true },
            fields: 'hidden'
          }
        }]);
      },
      getParent: () => ssProxy,
      getLastRow: () => {
        loadSheetGrid(ss, sheet);
        for (let r = sheet.rows.length - 1; r >= 0; r--) {
          if (sheet.rows[r].some(c => c && c.value !== '' && c.value !== null && c.value !== undefined)) {
            return r + 1;
          }
        }
        return 0;
      },
      getLastColumn: () => {
        loadSheetGrid(ss, sheet);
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
      getMaxColumns: () => Math.max(sheet.maxCols, maxCols(), 26),
      getDataRange: () => {
        loadSheetGrid(ss, sheet);
        const lr = Math.max(1, sheet.rows.length);
        const lc = Math.max(1, maxCols());
        return wrapRange(ss, sheet, 1, 1, lr, lc);
      },
      getRange: (rowOrA1: number | string, col?: number, numRows?: number, numCols?: number) => {
        loadSheetGrid(ss, sheet);
        if (typeof rowOrA1 === 'string') {
          const parsed = parseA1Notation(rowOrA1, Math.max(1, sheet.rows.length), Math.max(1, maxCols()));
          return wrapRange(ss, sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        }
        return wrapRange(ss, sheet, rowOrA1, col || 1, numRows || 1, numCols || 1);
      },
      insertRowsAfter: (afterPos: number, howMany: number) => {
        loadSheetGrid(ss, sheet);
        const blanks: LiveCell[][] = Array.from({ length: howMany }, () => []);
        sheet.rows.splice(afterPos, 0, ...blanks);
        sheet.maxRows += howMany;
        batchUpdateSheet(ss.id, [{
          insertDimension: {
            range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: afterPos, endIndex: afterPos + howMany },
            inheritFromBefore: true
          }
        }]);
      },
      deleteRow: (rowPos: number) => {
        loadSheetGrid(ss, sheet);
        sheet.rows.splice(rowPos - 1, 1);
        batchUpdateSheet(ss.id, [{
          deleteDimension: {
            range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: rowPos - 1, endIndex: rowPos }
          }
        }]);
      },
      deleteRows: (rowPos: number, howMany: number) => {
        loadSheetGrid(ss, sheet);
        sheet.rows.splice(rowPos - 1, howMany);
        batchUpdateSheet(ss.id, [{
          deleteDimension: {
            range: { sheetId: sheet.sheetId, dimension: 'ROWS', startIndex: rowPos - 1, endIndex: rowPos - 1 + howMany }
          }
        }]);
      },
      getConditionalFormatRules: () => sheet.conditionalRules.map(r => wrapConditionalRule(ss, sheet, r)),
      setConditionalFormatRules: (rules: any[]) => {
        sheet.conditionalRules = rules.map(r => r.__raw).filter(Boolean);
      },
      getProtections: () => []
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
      const meta = fetchGoogleJson<any>(
        accessToken,
        `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(id)}` +
        `?fields=spreadsheetId,spreadsheetUrl,properties(title,timeZone),sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),merges,conditionalFormats)`
      );
      const ssState: LiveSpreadsheetState = {
        id: meta.spreadsheetId || id,
        title: meta.properties?.title || 'Spreadsheet',
        url: meta.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`,
        timeZone: meta.properties?.timeZone || 'Asia/Jakarta',
        sheets: (meta.sheets || []).map((s: any) => ({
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
          conditionalRules: s.conditionalFormats || [],
          loaded: false,
          rows: []
        }))
      };
      ssCache.set(id, ssState);
      return wrapSpreadsheet(ssState);
    },
    flush: () => {},
    CopyPasteType: { PASTE_VALUES: 'PASTE_VALUES', PASTE_NORMAL: 'PASTE_NORMAL' },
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
      const items = driveListAll(`mimeType = '${LIVE_MIME_MAP.FOLDER}' and trashed = false and name = '${escaped}'`);
      return makeIterator(items.map(wrapFolder));
    },
    createFolder: (name: string) => {
      const created = fetchGoogleJson<any>(
        accessToken,
        'https://www.googleapis.com/drive/v3/files?supportsAllDrives=true&fields=id,name,mimeType,modifiedTime,webViewLink',
        { method: 'POST', body: { name, mimeType: LIVE_MIME_MAP.FOLDER } }
      );
      fileMetaCache.set(created.id, created);
      return wrapFolder(created);
    }
  };

  const Drive = {
    Files: {
      list: (params: { q?: string; pageSize?: number; maxResults?: number; pageToken?: string } = {}) => {
        const q = params?.q || 'trashed = false';
        const urlParams = new URLSearchParams({
          q,
          pageSize: String(params.pageSize || params.maxResults || 1000),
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
        return { files: mapped, items: mapped, nextPageToken: res.nextPageToken || null };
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
        return { id: copied.id, name: copied.name };
      }
    }
  };

  return { SpreadsheetApp, DriveApp, Drive };
}
