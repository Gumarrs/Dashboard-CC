import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import crypto from 'node:crypto';
import {
  createMockDriveSheetsStore,
  type MockCellMeta,
  type MockConditionalRuleRecord,
  type MockDataValidationRule,
  type MockDriveNode,
  type MockDriveSheetsStore,
  type MockSheetModel,
  type MockSpreadsheetModel
} from './mock-drive-sheets.js';
import { GAS_BUNDLE } from './gas-bundle.js';
import { createLiveWorkspaceServices } from './live-workspace.js';
import { httpFetchRaw } from './google-sync-client.js';
import { renderHtmlToPdfBuffer } from './html-to-pdf.js';

const MIME_MAP = {
  GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet',
  GOOGLE_DOCS: 'application/vnd.google-apps.document',
  FOLDER: 'application/vnd.google-apps.folder',
  MICROSOFT_EXCEL: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  PDF: 'application/pdf',
  PNG: 'image/png',
  JPEG: 'image/jpeg',
  PLAIN_TEXT: 'text/plain'
};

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

function parseA1Notation(a1: string, maxRows: number, maxCols: number): { row: number; col: number; numRows: number; numCols: number } {
  const clean = a1.includes('!') ? a1.split('!').pop()! : a1;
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
    row: Math.min(start.r, end.r),
    col: Math.min(start.c, end.c),
    numRows: Math.abs(end.r - start.r) + 1,
    numCols: Math.abs(end.c - start.c) + 1
  };
}

function makePdfBuffer(textHint: string): Buffer {
  const safeText = textHint.replace(/[^\x20-\x7E]/g, ' ').slice(0, 80) || 'Cost Control Statement';
  const stream = `BT /F1 12 Tf 48 760 Td (${safeText.replace(/[()\\]/g, '')}) Tj ET`;
  const pdf =
    '%PDF-1.4\n' +
    '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n' +
    '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n' +
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n' +
    `4 0 obj << /Length ${stream.length} >> stream\n${stream}\nendstream endobj\n` +
    '5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n' +
    'xref\n0 6\n0000000000 65535 f \n0000000009 00000 n \n0000000058 00000 n \n0000000115 00000 n \n0000000241 00000 n \n0000000360 00000 n \n' +
    'trailer << /Size 6 /Root 1 0 R >>\nstartxref\n430\n%%EOF';
  return Buffer.from(pdf, 'utf8');
}

function formatGasDate(date: Date, _timeZone: string, pattern: string): string {
  // Use Asia/Jakarta (+07:00) consistently
  const utc = date.getTime() + date.getTimezoneOffset() * 60000;
  const jakarta = new Date(utc + 7 * 3600000);
  const yyyy = String(jakarta.getFullYear());
  const yy = yyyy.slice(-2);
  const m1 = jakarta.getMonth() + 1;
  const MM = String(m1).padStart(2, '0');
  const d1 = jakarta.getDate();
  const dd = String(d1).padStart(2, '0');
  const HH = String(jakarta.getHours()).padStart(2, '0');
  const mm = String(jakarta.getMinutes()).padStart(2, '0');
  const ss = String(jakarta.getSeconds()).padStart(2, '0');
  const monthsShort = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  const monthsLong = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

  if (pattern === 'M') return String(m1);
  if (pattern === 'yyyy') return yyyy;
  if (pattern === 'd/M/yyyy') return `${d1}/${m1}/${yyyy}`;

  return pattern
    .replace(/yyyy/g, yyyy)
    .replace(/yy/g, yy)
    .replace(/MMMM/g, monthsLong[m1 - 1])
    .replace(/MMM/g, monthsShort[m1 - 1])
    .replace(/MM/g, MM)
    .replace(/\bM\b/g, String(m1))
    .replace(/dd/g, dd)
    .replace(/\bd\b/g, String(d1))
    .replace(/HH/g, HH)
    .replace(/mm/g, mm)
    .replace(/ss/g, ss);
}

function resolveGasRoot(baseDir: string): string {
  const candidates = [
    baseDir,
    path.resolve(baseDir, '..'),
    path.resolve(baseDir, '../..'),
    process.cwd(),
    path.resolve(process.cwd(), '..')
  ];
  for (const dir of candidates) {
    if (fs.existsSync(path.join(dir, 'COST-CONTROL-DASHBOARD', 'Config.gs'))) {
      return dir;
    }
  }
  return baseDir;
}

export class GasSandbox {
  private store: MockDriveSheetsStore;
  private cache = new Map<string, string>();
  private properties = new Map<string, string>();
  private userCaches = new Map<string, Map<string, { value: string; expiresAt: number }>>();
  private userProperties = new Map<string, Map<string, string>>();
  private triggers: any[] = [];
  private context: vm.Context;
  private viewsDir: string;

  constructor(private projectRoot: string) {
    this.projectRoot = resolveGasRoot(projectRoot);
    this.store = createMockDriveSheetsStore();
    this.viewsDir = path.join(this.projectRoot, 'COST-CONTROL-DASHBOARD');
    const sandboxGlobals = this.createGasGlobals();
    this.context = vm.createContext(sandboxGlobals);
    this.loadAllGasScripts();
  }

  private ensureCell(sheet: MockSheetModel, row1: number, col1: number): MockCellMeta {
    while (sheet.rows.length < row1) sheet.rows.push([]);
    const rowArr = sheet.rows[row1 - 1];
    while (rowArr.length < col1) {
      rowArr.push({
        value: '',
        display: '',
        bg: '#ffffff',
        fontColor: '#0f172a',
        fontWeight: 'normal',
        numberFormat: 'General',
        validation: null
      });
    }
    return rowArr[col1 - 1];
  }

  private wrapValidation(rule: MockDataValidationRule | null | undefined): any {
    if (!rule) return null;
    const makeWrapper = (r: MockDataValidationRule): any => ({
      getCriteriaType: () => r.criteriaType,
      getCriteriaValues: () => r.criteriaValues,
      getAllowInvalid: () => r.allowInvalid,
      copy: () => {
        const clone: MockDataValidationRule = {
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
      }
    });
    return makeWrapper(rule);
  }

  private wrapRange(ss: MockSpreadsheetModel, sheet: MockSheetModel, row: number, col: number, numRows: number, numCols: number): any {
    const self = this;
    const sheetProxy = this.wrapSheet(ss, sheet);

    const api: any = {
      getSheet: () => sheetProxy,
      getRow: () => row,
      getColumn: () => col,
      getNumRows: () => numRows,
      getNumColumns: () => numCols,
      getLastRow: () => row + numRows - 1,
      getLastColumn: () => col + numCols - 1,
      getA1Notation: () => {
        const start = colIndexToLetter(col) + row;
        if (numRows === 1 && numCols === 1) return start;
        return start + ':' + colIndexToLetter(col + numCols - 1) + (row + numRows - 1);
      },
      getValues: () => {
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
        const out: string[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: string[] = [];
          for (let c = 0; c < numCols; c++) {
            const cell = sheet.rows[row - 1 + r]?.[col - 1 + c];
            if (!cell) rowArr.push('');
            else if (cell.display !== undefined) rowArr.push(cell.display);
            else if (cell.value instanceof Date) rowArr.push(formatGasDate(cell.value, 'Asia/Jakarta', 'dd/MM/yyyy'));
            else rowArr.push(String(cell.value ?? ''));
          }
          out.push(rowArr);
        }
        return out;
      },
      getValue: () => api.getValues()[0]?.[0] ?? '',
      getDisplayValue: () => api.getDisplayValues()[0]?.[0] ?? '',
      setValues: (vals: any[][]) => {
        for (let r = 0; r < vals.length; r++) {
          for (let c = 0; c < vals[r].length; c++) {
            const cell = self.ensureCell(sheet, row + r, col + c);
            const v = vals[r][c];
            cell.value = v;
            if (v instanceof Date) cell.display = formatGasDate(v, 'Asia/Jakarta', 'dd/MM/yyyy');
            else cell.display = v === null || v === undefined ? '' : String(v);
          }
        }
        return api;
      },
      setValue: (v: any) => api.setValues([[v]]),
      getBackgrounds: () => {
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
      setBackgrounds: (bgs: string[][]) => {
        for (let r = 0; r < bgs.length; r++) {
          for (let c = 0; c < bgs[r].length; c++) {
            self.ensureCell(sheet, row + r, col + c).bg = bgs[r][c];
          }
        }
        return api;
      },
      setBackground: (bg: string) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            self.ensureCell(sheet, row + r, col + c).bg = bg;
          }
        }
        return api;
      },
      getFontColors: () => {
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
      setFontColors: (cs: string[][]) => {
        for (let r = 0; r < cs.length; r++) {
          for (let c = 0; c < cs[r].length; c++) {
            self.ensureCell(sheet, row + r, col + c).fontColor = cs[r][c];
          }
        }
        return api;
      },
      setFontColor: (color: string) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            self.ensureCell(sheet, row + r, col + c).fontColor = color;
          }
        }
        return api;
      },
      setFontWeight: (w: string) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            self.ensureCell(sheet, row + r, col + c).fontWeight = w;
          }
        }
        return api;
      },
      getNumberFormats: () => {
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
      setNumberFormats: (fmts: string[][]) => {
        for (let r = 0; r < fmts.length; r++) {
          for (let c = 0; c < fmts[r].length; c++) {
            self.ensureCell(sheet, row + r, col + c).numberFormat = fmts[r][c];
          }
        }
        return api;
      },
      setNumberFormat: (fmt: string) => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            self.ensureCell(sheet, row + r, col + c).numberFormat = fmt;
          }
        }
        return api;
      },
      getDataValidation: () => {
        const cell = sheet.rows[row - 1]?.[col - 1];
        return self.wrapValidation(cell?.validation);
      },
      getDataValidations: () => {
        const out: any[][] = [];
        for (let r = 0; r < numRows; r++) {
          const rowArr: any[] = [];
          for (let c = 0; c < numCols; c++) {
            rowArr.push(self.wrapValidation(sheet.rows[row - 1 + r]?.[col - 1 + c]?.validation));
          }
          out.push(rowArr);
        }
        return out;
      },
      setDataValidation: (rule: any) => {
        const stored: MockDataValidationRule | null = rule
          ? {
              criteriaType: rule.getCriteriaType(),
              criteriaValues: rule.getCriteriaValues(),
              allowInvalid: rule.getAllowInvalid()
            }
          : null;
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            self.ensureCell(sheet, row + r, col + c).validation = stored;
          }
        }
        return api;
      },
      setDataValidations: (rules: any[][]) => {
        for (let r = 0; r < rules.length; r++) {
          for (let c = 0; c < rules[r].length; c++) {
            const rule = rules[r][c];
            self.ensureCell(sheet, row + r, col + c).validation = rule
              ? {
                  criteriaType: rule.getCriteriaType(),
                  criteriaValues: rule.getCriteriaValues(),
                  allowInvalid: rule.getAllowInvalid()
                }
              : null;
          }
        }
        return api;
      },
      getMergedRanges: () => {
        const rEnd = row + numRows - 1;
        const cEnd = col + numCols - 1;
        return sheet.merges
          .filter(m => !(m.row + m.numRows - 1 < row || m.row > rEnd || m.col + m.numCols - 1 < col || m.col > cEnd))
          .map(m => self.wrapRange(ss, sheet, m.row, m.col, m.numRows, m.numCols));
      },
      isPartOfMerge: () => api.getMergedRanges().length > 0,
      clearContent: () => {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            const cell = self.ensureCell(sheet, row + r, col + c);
            cell.value = '';
            cell.display = '';
          }
        }
        return api;
      },
      copyTo: (dest: any, copyPasteType?: string) => {
        const pasteType = copyPasteType || 'PASTE_NORMAL';
        if (pasteType === 'PASTE_NORMAL' || pasteType === 'PASTE_VALUES') {
          dest.setValues(api.getValues());
        }
        if (pasteType === 'PASTE_NORMAL' || pasteType === 'PASTE_FORMAT') {
          dest.setBackgrounds(api.getBackgrounds());
          dest.setFontColors(api.getFontColors());
          dest.setNumberFormats(api.getNumberFormats());
        }
        if (pasteType === 'PASTE_NORMAL' || pasteType === 'PASTE_DATA_VALIDATION') {
          dest.setDataValidations(api.getDataValidations());
        }
        return api;
      },
      protect: () => {
        const rec = {
          description: '',
          row,
          col,
          numRows,
          numCols,
          editors: ['costcontrol@jusantara.local'],
          warningOnly: false
        };
        sheet.protections.push(rec);
        return self.wrapProtection(ss, sheet, rec);
      }
    };

    return api;
  }

  private wrapProtection(ss: MockSpreadsheetModel, sheet: MockSheetModel, rec: MockSheetModel['protections'][number]) {
    const self = this;
    let domainEdit = false;
    const protApi: any = {
      getDescription: () => rec.description,
      setDescription: (d: string) => {
        rec.description = d;
        return protApi;
      },
      getRange: () => self.wrapRange(ss, sheet, rec.row, rec.col, rec.numRows, rec.numCols),
      getEditors: () => rec.editors.map(email => ({ getEmail: () => email })),
      removeEditors: (emails: any[]) => {
        const set = new Set(emails.map(e => (typeof e === 'string' ? e : e.getEmail())));
        rec.editors = rec.editors.filter(e => !set.has(e));
        return protApi;
      },
      addEditor: (email: any) => {
        const e = typeof email === 'string' ? email : email.getEmail();
        if (!rec.editors.includes(e)) rec.editors.push(e);
        return protApi;
      },
      canDomainEdit: () => domainEdit,
      setDomainEdit: (editable: boolean) => {
        domainEdit = !!editable;
        return protApi;
      },
      setWarningOnly: (w: boolean) => {
        rec.warningOnly = w;
        return protApi;
      },
      remove: () => {
        const idx = sheet.protections.indexOf(rec);
        if (idx >= 0) sheet.protections.splice(idx, 1);
      }
    };
    return protApi;
  }

  private wrapConditionalRule(ss: MockSpreadsheetModel, sheet: MockSheetModel, rec: MockConditionalRuleRecord): any {
    const self = this;
    const makeCopyBuilder = (cloneRec: MockConditionalRuleRecord): any => ({
      setRanges: (ranges: any[]) => {
        cloneRec.ranges = ranges.map(r => ({
          row: r.getRow(),
          col: r.getColumn(),
          numRows: r.getNumRows(),
          numCols: r.getNumColumns()
        }));
        return makeCopyBuilder(cloneRec);
      },
      setBackground: (bg: string) => {
        cloneRec.background = bg;
        return makeCopyBuilder(cloneRec);
      },
      setFontColor: (fc: string) => {
        cloneRec.fontColor = fc;
        return makeCopyBuilder(cloneRec);
      },
      build: () => self.wrapConditionalRule(ss, sheet, cloneRec)
    });

    return {
      getRanges: () => rec.ranges.map(r => self.wrapRange(ss, sheet, r.row, r.col, r.numRows, r.numCols)),
      getBooleanCondition: () => ({
        getBackground: () => rec.background,
        getFontColor: () => rec.fontColor,
        getCriteriaType: () => rec.criteriaType,
        getCriteriaValues: () => rec.criteriaValues
      }),
      copy: () =>
        makeCopyBuilder({
          ranges: rec.ranges.map(r => ({ ...r })),
          background: rec.background,
          fontColor: rec.fontColor,
          criteriaType: rec.criteriaType,
          criteriaValues: rec.criteriaValues.slice(),
          formula: rec.formula
        }),
      __raw: rec
    };
  }

  private wrapSheet(ss: MockSpreadsheetModel, sheet: MockSheetModel): any {
    const self = this;
    const ssProxy = this.wrapSpreadsheet(ss);
    const maxCols = () => sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);

    return {
      getName: () => sheet.name,
      getSheetId: () => sheet.id,
      isSheetHidden: () => sheet.hidden,
      hideSheet: () => {
        sheet.hidden = true;
      },
      showSheet: () => {
        sheet.hidden = false;
      },
      getParent: () => ssProxy,
      getLastRow: () => {
        for (let r = sheet.rows.length - 1; r >= 0; r--) {
          if (sheet.rows[r].some(c => c && c.value !== '' && c.value !== null && c.value !== undefined)) {
            return r + 1;
          }
        }
        return 0;
      },
      getLastColumn: () => {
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
      getMaxRows: () => Math.max(sheet.rows.length, 100),
      getMaxColumns: () => Math.max(maxCols(), 26),
      getDataRange: () => {
        const lr = Math.max(1, sheet.rows.length);
        const lc = Math.max(1, maxCols());
        return self.wrapRange(ss, sheet, 1, 1, lr, lc);
      },
      getRange: (rowOrA1: number | string, col?: number, numRows?: number, numCols?: number) => {
        if (typeof rowOrA1 === 'string') {
          const parsed = parseA1Notation(rowOrA1, Math.max(1, sheet.rows.length), Math.max(1, maxCols()));
          return self.wrapRange(ss, sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        }
        return self.wrapRange(ss, sheet, rowOrA1, col || 1, numRows || 1, numCols || 1);
      },
      getRangeList: (a1Notations: string[]) => {
        const ranges = (Array.isArray(a1Notations) ? a1Notations : []).map(a1 => {
          const parsed = parseA1Notation(String(a1), Math.max(1, sheet.rows.length), Math.max(1, maxCols()));
          return self.wrapRange(ss, sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        });
        const rlApi: any = {
          getRanges: () => ranges,
          setBackground: (bg: string) => {
            ranges.forEach(r => r.setBackground(bg));
            return rlApi;
          },
          setFontColor: (c: string) => {
            ranges.forEach(r => r.setFontColor(c));
            return rlApi;
          },
          setFontWeight: (w: string) => {
            ranges.forEach(r => r.setFontWeight(w));
            return rlApi;
          },
          clearContent: () => {
            ranges.forEach(r => r.clearContent());
            return rlApi;
          }
        };
        return rlApi;
      },
      insertRowsAfter: (afterPos: number, howMany: number) => {
        const blanks: MockCellMeta[][] = Array.from({ length: howMany }, () => []);
        sheet.rows.splice(afterPos, 0, ...blanks);
      },
      deleteRow: (rowPos: number) => {
        sheet.rows.splice(rowPos - 1, 1);
      },
      deleteRows: (rowPos: number, howMany: number) => {
        sheet.rows.splice(rowPos - 1, howMany);
      },
      getConditionalFormatRules: () => sheet.conditionalRules.map(r => self.wrapConditionalRule(ss, sheet, r)),
      setConditionalFormatRules: (rules: any[]) => {
        sheet.conditionalRules = rules.map(r => r.__raw).filter(Boolean);
      },
      getProtections: (type?: string) => {
        if (type === 'SHEET') return [];
        return sheet.protections.map(p => self.wrapProtection(ss, sheet, p));
      }
    };
  }

  private wrapSpreadsheet(ss: MockSpreadsheetModel): any {
    const self = this;
    return {
      getId: () => ss.id,
      getName: () => ss.name,
      getUrl: () => ss.url,
      getSpreadsheetTimeZone: () => ss.timeZone,
      getSheets: () => ss.sheets.map(sh => self.wrapSheet(ss, sh)),
      getSheetByName: (name: string) => {
        const found = ss.sheets.find(s => s.name === name);
        return found ? self.wrapSheet(ss, found) : null;
      }
    };
  }

  private wrapBlob(bytes: Buffer, contentType: string, name: string): any {
    const blobApi: any = {
      getBytes: () => Array.from(bytes),
      getDataAsString: () => bytes.toString('utf8'),
      getContentType: () => contentType,
      getName: () => name,
      setName: (n: string) => {
        name = n;
        return blobApi;
      },
      getAs: (targetMime: string) => {
        if (targetMime === MIME_MAP.PDF) {
          const outName = (name || 'document').replace(/\.html?$/i, '') + '.pdf';
          const pdfBuf =
            contentType && contentType.toLowerCase().includes('text/html')
              ? renderHtmlToPdfBuffer(bytes.toString('utf8'))
              : makePdfBuffer(name || 'Cost Control Statement');
          return this.wrapBlob(pdfBuf, MIME_MAP.PDF, outName);
        }
        return this.wrapBlob(bytes, targetMime, name);
      }
    };
    return blobApi;
  }

  private wrapFile(node: MockDriveNode): any {
    const self = this;
    const fileApi: any = {
      getId: () => node.id,
      getName: () => node.name,
      getUrl: () => node.url,
      getMimeType: () => node.mimeType,
      getLastUpdated: () => new Date(node.modifiedTime),
      getDateCreated: () => new Date(node.modifiedTime),
      setTrashed: (t: boolean) => {
        node.trashed = !!t;
      },
      setSharing: (access: string, permission: string) => {
        node.sharing = { access, permission };
        return fileApi;
      },
      getBlob: () => {
        const bytes = node.blobBytes || Buffer.from('Mock Drive File Content', 'utf8');
        const mime = node.blobMime || node.mimeType || 'application/octet-stream';
        return self.wrapBlob(bytes, mime, node.name);
      }
    };
    return fileApi;
  }

  private makeIterator<T>(items: T[]) {
    let idx = 0;
    return {
      hasNext: () => idx < items.length,
      next: () => items[idx++]
    };
  }

  private wrapFolder(node: MockDriveNode): any {
    const self = this;
    return {
      getId: () => node.id,
      getName: () => node.name,
      getUrl: () => node.url,
      getFolders: () => {
        const children = Array.from(self.store.folders.values())
          .filter(f => !f.trashed && f.parents.includes(node.id))
          .map(f => self.wrapFolder(f));
        return self.makeIterator(children);
      },
      getFiles: () => {
        const children = Array.from(self.store.files.values())
          .filter(f => !f.trashed && f.parents.includes(node.id))
          .map(f => self.wrapFile(f));
        return self.makeIterator(children);
      },
      getFilesByType: (mimeType: string) => {
        const children = Array.from(self.store.files.values())
          .filter(f => !f.trashed && f.parents.includes(node.id) && f.mimeType === mimeType)
          .map(f => self.wrapFile(f));
        return self.makeIterator(children);
      },
      createFile: (blobOrName: any, content?: string, mime?: string) => {
        const id = 'MockCreatedFile' + crypto.randomBytes(8).toString('hex');
        const isBlob = typeof blobOrName === 'object' && typeof blobOrName.getBytes === 'function';
        const fileName = isBlob ? blobOrName.getName() : String(blobOrName);
        const bytes = isBlob ? Buffer.from(blobOrName.getBytes()) : Buffer.from(String(content || ''), 'utf8');
        const fileMime = isBlob ? blobOrName.getContentType() : String(mime || 'text/plain');
        const created: MockDriveNode = {
          id,
          name: fileName,
          mimeType: fileMime,
          parents: [node.id],
          modifiedTime: new Date().toISOString(),
          trashed: false,
          url: `https://drive.google.com/file/d/${id}/view`,
          blobBytes: bytes,
          blobMime: fileMime
        };
        self.store.files.set(id, created);
        return self.wrapFile(created);
      }
    };
  }

  private createGasGlobals(): Record<string, any> {
    const self = this;

    const SpreadsheetApp = {
      openById: (id: string) => {
        const ss = self.store.spreadsheets.get(id);
        if (!ss) throw new Error('Spreadsheet tidak ditemukan untuk ID: ' + id);
        return self.wrapSpreadsheet(ss);
      },
      flush: () => {},
      CopyPasteType: {
        PASTE_NORMAL: 'PASTE_NORMAL',
        PASTE_VALUES: 'PASTE_VALUES',
        PASTE_FORMAT: 'PASTE_FORMAT',
        PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION',
        PASTE_FORMULA: 'PASTE_FORMULA',
        PASTE_NO_BORDERS: 'PASTE_NO_BORDERS',
        PASTE_COLUMN_WIDTHS: 'PASTE_COLUMN_WIDTHS'
      },
      ProtectionType: {
        RANGE: 'RANGE',
        SHEET: 'SHEET'
      },
      DataValidationCriteria: {
        VALUE_IN_LIST: 'VALUE_IN_LIST',
        VALUE_IN_RANGE: 'VALUE_IN_RANGE'
      }
    };

    const DriveApp = {
      Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', DOMAIN: 'DOMAIN', PRIVATE: 'PRIVATE' },
      Permission: { VIEW: 'VIEW', EDIT: 'EDIT', COMMENT: 'COMMENT' },
      getFolderById: (id: string) => {
        const f = self.store.folders.get(id);
        if (!f) throw new Error('Folder Drive tidak ditemukan: ' + id);
        return self.wrapFolder(f);
      },
      getFileById: (id: string) => {
        const f = self.store.files.get(id);
        if (!f) throw new Error('File Drive tidak ditemukan: ' + id);
        return self.wrapFile(f);
      },
      getFoldersByName: (name: string) => {
        const matches = Array.from(self.store.folders.values())
          .filter(f => !f.trashed && f.name === name)
          .map(f => self.wrapFolder(f));
        return self.makeIterator(matches);
      },
      createFolder: (name: string) => {
        const id = 'MockFolder' + crypto.randomBytes(9).toString('hex');
        const created: MockDriveNode = {
          id,
          name,
          mimeType: MIME_MAP.FOLDER,
          parents: [],
          modifiedTime: new Date().toISOString(),
          trashed: false,
          url: `https://drive.google.com/drive/folders/${id}`
        };
        self.store.folders.set(id, created);
        return self.wrapFolder(created);
      }
    };

    const Drive = {
      Files: {
        list: (params: { q?: string }) => {
          const q = params?.q || '';
          const parentMatch = /'([^']+)'\s+in\s+parents/.exec(q);
          const mimeMatch = /mimeType\s*=\s*'([^']+)'/.exec(q);
          const parentId = parentMatch?.[1];
          const mime = mimeMatch?.[1];

          const pool: MockDriveNode[] =
            mime === MIME_MAP.FOLDER
              ? Array.from(self.store.folders.values())
              : Array.from(self.store.files.values());

          const matched = pool
            .filter(item => {
              if (item.trashed) return false;
              if (parentId && !item.parents.includes(parentId)) return false;
              if (mime && item.mimeType !== mime) return false;
              return true;
            })
            .map(item => ({
              id: item.id,
              name: item.name,
              title: item.name,
              modifiedTime: item.modifiedTime,
              modifiedDate: item.modifiedTime
            }));

          return { files: matched, items: matched, nextPageToken: null };
        },
        get: (fileId: string) => {
          const node = self.store.files.get(fileId) || self.store.folders.get(fileId);
          if (!node) throw new Error('Drive.Files.get: file not found ' + fileId);
          return {
            id: node.id,
            name: node.name,
            modifiedTime: node.modifiedTime
          };
        },
        copy: (resource: { name?: string; mimeType?: string }, fileId: string) => {
          const factory = self.store.xlsxSources.get(fileId);
          const newId = 'MockCopy' + crypto.randomBytes(9).toString('hex');
          const model = factory
            ? factory()
            : {
                id: newId,
                name: resource?.name || 'Copied Sheet',
                url: `https://docs.google.com/spreadsheets/d/${newId}/edit`,
                timeZone: 'Asia/Jakarta',
                sheets: []
              };
          model.id = newId;
          if (resource?.name) model.name = resource.name;
          self.store.spreadsheets.set(newId, model);
          self.store.files.set(newId, {
            id: newId,
            name: model.name,
            mimeType: MIME_MAP.GOOGLE_SHEETS,
            parents: [],
            modifiedTime: new Date().toISOString(),
            trashed: false,
            url: model.url
          });
          return { id: newId, name: model.name };
        },
        create: (resource: { name?: string; title?: string; mimeType?: string }) => {
          const newId = 'MockCreated' + crypto.randomBytes(9).toString('hex');
          const name = resource?.name || resource?.title || 'Untitled';
          const mimeType = resource?.mimeType || MIME_MAP.GOOGLE_SHEETS;
          const model = {
            id: newId,
            name,
            url: `https://docs.google.com/spreadsheets/d/${newId}/edit`,
            timeZone: 'Asia/Jakarta',
            sheets: []
          };
          self.store.spreadsheets.set(newId, model);
          self.store.files.set(newId, {
            id: newId,
            name,
            mimeType,
            parents: [],
            modifiedTime: new Date().toISOString(),
            trashed: false,
            url: model.url
          });
          return { id: newId, name, mimeType };
        },
        remove: (fileId: string) => {
          self.store.files.delete(fileId);
          self.store.spreadsheets.delete(fileId);
          return { ok: true };
        }
      }
    };

    const CacheService = {
      getScriptCache: () => ({
        get: (k: string) => self.cache.get(k) ?? null,
        getAll: (keys: string[]) => {
          const out: Record<string, string> = {};
          for (const k of keys) {
            const v = self.cache.get(k);
            if (v !== undefined) out[k] = v;
          }
          return out;
        },
        put: (k: string, v: string) => {
          self.cache.set(k, String(v));
        },
        putAll: (map: Record<string, string>) => {
          for (const [k, v] of Object.entries(map)) self.cache.set(k, String(v));
        },
        remove: (k: string) => {
          self.cache.delete(k);
        },
        removeAll: (keys: string[]) => {
          keys.forEach(k => self.cache.delete(k));
        }
      })
    };

    const PropertiesService = {
      getScriptProperties: () => ({
        getProperty: (k: string) => self.properties.get(k) ?? null,
        setProperty: (k: string, v: string) => {
          self.properties.set(k, String(v));
        },
        setProperties: (obj: Record<string, string>) => {
          for (const [k, v] of Object.entries(obj)) self.properties.set(k, String(v));
        },
        deleteProperty: (k: string) => {
          self.properties.delete(k);
        },
        getProperties: () => Object.fromEntries(self.properties.entries())
      })
    };

    const LockService = {
      getScriptLock: () => ({
        waitLock: () => {},
        tryLock: () => true,
        releaseLock: () => {}
      })
    };

    const Utilities = {
      formatDate: (date: Date, tz: string, fmt: string) => formatGasDate(new Date(date), tz, fmt),
      base64Encode: (data: any) => {
        if (Array.isArray(data)) return Buffer.from(data).toString('base64');
        if (Buffer.isBuffer(data)) return data.toString('base64');
        return Buffer.from(String(data), 'utf8').toString('base64');
      },
      base64Decode: (b64: string) => Array.from(Buffer.from(b64, 'base64')),
      newBlob: (data: any, contentType = 'application/octet-stream', name = 'blob') => {
        const buf = Array.isArray(data)
          ? Buffer.from(data)
          : Buffer.isBuffer(data)
          ? data
          : Buffer.from(String(data), 'utf8');
        return self.wrapBlob(buf, contentType, name);
      },
      sleep: () => {}
    };

    const Session = {
      getEffectiveUser: () => ({ getEmail: () => 'costcontrol@jusantara.local' }),
      getActiveUser: () => ({ getEmail: () => 'costcontrol@jusantara.local' }),
      getScriptTimeZone: () => 'Asia/Jakarta'
    };

    const ScriptApp = {
      getProjectTriggers: () => self.triggers.slice(),
      deleteTrigger: (t: any) => {
        self.triggers = self.triggers.filter(x => x !== t);
      },
      newTrigger: (fn: string) => ({
        timeBased: () => ({
          everyMinutes: (m: number) => ({
            create: () => {
              const t = { getHandlerFunction: () => fn, everyMinutes: m };
              self.triggers.push(t);
              return t;
            }
          })
        })
      })
    };

    const HtmlService = {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
      createTemplateFromFile: (filename: string) => ({
        initialTool: 'dashboard',
        evaluate: function () {
          const html = self.renderTemplate(filename, this);
          return {
            getContent: () => html,
            setTitle: function () { return this; },
            setXFrameOptionsMode: function () { return this; },
            addMetaTag: function () { return this; }
          };
        }
      }),
      createHtmlOutputFromFile: (filename: string) => {
        const html = self.readHtmlFile(filename);
        return {
          getContent: () => html,
          setTitle: function () { return this; },
          setXFrameOptionsMode: function () { return this; },
          addMetaTag: function () { return this; }
        };
      }
    };

    const UrlFetchApp = {
      fetch: (_url: string, _params?: any) => ({
        getResponseCode: () => 503,
        getContentText: () => JSON.stringify({ success: false, error: 'UrlFetchApp requires live OAuth session' }),
        getContent: () => [],
        getHeaders: () => ({}),
        getAllHeaders: () => ({})
      })
    };

    const Logger = {
      log: (..._args: any[]) => {}
    };

    return {
      SpreadsheetApp,
      DriveApp,
      Drive,
      CacheService,
      PropertiesService,
      LockService,
      Utilities,
      Session,
      ScriptApp,
      HtmlService,
      UrlFetchApp,
      Logger,
      MimeType: MIME_MAP,
      Date,
      console
    };
  }

  private readGasFile(relPath: string): string {
    const cleanRel = relPath.replace(/\\/g, '/');
    const fullPath = path.join(this.viewsDir, cleanRel);
    if (fs.existsSync(fullPath)) {
      return fs.readFileSync(fullPath, 'utf8');
    }
    if (cleanRel in GAS_BUNDLE) {
      return GAS_BUNDLE[cleanRel];
    }
    throw new Error(`GAS file not found: ${cleanRel}`);
  }

  private loadAllGasScripts() {
    const orderedFiles = [
      'Config.gs',
      'Router.gs',
      'Code.gs',
      'Modules/CAR.gs',
      'Modules/SR.gs',
      'Modules/PAC.gs',
      'Modules/RMD.gs',
      'Modules/RTA.gs',
      'Modules/ARFI.gs',
      'Modules/EDAS.gs'
    ];
    for (const rel of orderedFiles) {
      const code = this.readGasFile(rel);
      vm.runInContext(code, this.context, { filename: rel });
    }
  }

  public readHtmlFile(filename: string): string {
    const normalized = filename.endsWith('.html') ? filename : `${filename}.html`;
    return this.readGasFile(normalized);
  }

  public renderTemplate(filename: string, locals: Record<string, any> = {}): string {
    const raw = this.readHtmlFile(filename);
    const include = (sub: string) => this.readHtmlFile(sub);
    // Support <?!= expr ?> and <?= expr ?> scriptlets
    return raw.replace(/<\?!?=([\s\S]*?)\?>/g, (match, expr) => {
      const trimmed = expr.trim();
      if (trimmed.startsWith('include(')) {
        const inner = /^include\(\s*['"]([^'"]+)['"]\s*\)/.exec(trimmed);
        if (inner) return include(inner[1]);
      }
      if (trimmed === 'initialTool') return String(locals.initialTool || 'dashboard');
      if (trimmed in locals) return String(locals[trimmed] ?? '');
      // Evaluate expression safely in sandbox if needed
      try {
        const res = vm.runInContext(trimmed, this.context);
        return res === undefined || res === null ? '' : String(res);
      } catch {
        return '';
      }
    });
  }

  public renderIndexHtml(initialTool = 'dashboard'): string {
    return this.renderTemplate('Views/Index', { initialTool });
  }

  public invoke(fnName: string, args: any[] = []): any {
    if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(fnName)) {
      throw new Error(`Nama function tidak valid: ${fnName}`);
    }
    const fn = this.context[fnName];
    if (typeof fn !== 'function') {
      throw new Error(`Function "${fnName}" tidak ditemukan di Cost Control Dashboard.`);
    }
    return fn(...args);
  }

  private getUserMap<V = string>(store: Map<string, Map<string, V>>, userKey: string): Map<string, V> {
    let m = store.get(userKey);
    if (!m) {
      m = new Map<string, V>();
      store.set(userKey, m);
    }
    return m;
  }

  public invokeLive(
    fnName: string,
    args: any[] = [],
    accessToken: string,
    userEmail: string,
    userKey = userEmail
  ): any {
    if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(fnName)) {
      throw new Error(`Nama function tidak valid: ${fnName}`);
    }
    const fn = this.context[fnName];
    if (typeof fn !== 'function') {
      throw new Error(`Function "${fnName}" tidak ditemukan di Cost Control Dashboard.`);
    }

    const live = createLiveWorkspaceServices(
      accessToken,
      userEmail,
      (bytes, contentType, name) => this.wrapBlob(bytes, contentType, name),
      userKey,
      { includeBackgroundsOnOpen: fnName === 'analyzeStoreExpenses' }
    );
    const uCache = this.getUserMap(this.userCaches, userKey);
    const uProps = this.getUserMap(this.userProperties, userKey);

    const prevSpreadsheetApp = this.context.SpreadsheetApp;
    const prevDriveApp = this.context.DriveApp;
    const prevDrive = this.context.Drive;
    const prevSession = this.context.Session;
    const prevCacheService = this.context.CacheService;
    const prevPropertiesService = this.context.PropertiesService;
    const prevUrlFetchApp = this.context.UrlFetchApp;
    const prevUtilities = this.context.Utilities;

    const getValidCache = (k: string): string | null => {
      const hit = uCache.get(k);
      if (!hit) return null;
      if (hit.expiresAt <= Date.now()) {
        uCache.delete(k);
        return null;
      }
      return hit.value;
    };
    const putValidCache = (k: string, v: string, ttlSec = 600) => {
      const clampedTtl = Math.max(1, Math.min(21600, Number(ttlSec) || 600));
      uCache.set(k, { value: String(v), expiresAt: Date.now() + clampedTtl * 1000 });
    };

    this.context.SpreadsheetApp = live.SpreadsheetApp;
    this.context.DriveApp = live.DriveApp;
    this.context.Drive = live.Drive;
    this.context.Session = {
      getEffectiveUser: () => ({ getEmail: () => userEmail }),
      getActiveUser: () => ({ getEmail: () => userEmail }),
      getScriptTimeZone: () => 'Asia/Jakarta'
    };
    this.context.CacheService = {
      getScriptCache: () => ({
        get: (k: string) => getValidCache(k),
        getAll: (keys: string[]) => {
          const out: Record<string, string> = {};
          for (const k of keys) {
            const v = getValidCache(k);
            if (v !== null) out[k] = v;
          }
          return out;
        },
        put: (k: string, v: string, ttlSec?: number) => {
          putValidCache(k, v, ttlSec);
        },
        putAll: (map: Record<string, string>, ttlSec?: number) => {
          for (const [k, v] of Object.entries(map)) putValidCache(k, v, ttlSec);
        },
        remove: (k: string) => {
          uCache.delete(k);
        },
        removeAll: (keys: string[]) => {
          keys.forEach(k => uCache.delete(k));
        }
      })
    };
    this.context.PropertiesService = {
      getScriptProperties: () => ({
        getProperty: (k: string) => uProps.get(k) ?? null,
        setProperty: (k: string, v: string) => {
          uProps.set(k, String(v));
        },
        setProperties: (obj: Record<string, string>) => {
          for (const [k, v] of Object.entries(obj)) uProps.set(k, String(v));
        },
        deleteProperty: (k: string) => {
          uProps.delete(k);
        },
        getProperties: () => Object.fromEntries(uProps.entries())
      })
    };
    this.context.UrlFetchApp = {
      fetch: (url: string, params: any = {}) => {
        const method = String(params?.method || 'GET').toUpperCase();
        const headers: Record<string, string> = { ...(params?.headers || {}) };
        let bodyText: string | undefined;
        let bodyBase64: string | undefined;
        const payload = params?.payload;

        if (payload !== undefined && payload !== null && method !== 'GET' && method !== 'HEAD') {
          if (typeof payload === 'string') {
            bodyText = payload;
            if (params?.contentType && !headers['Content-Type']) {
              headers['Content-Type'] = String(params.contentType);
            }
          } else if (Buffer.isBuffer(payload)) {
            bodyBase64 = payload.toString('base64');
          } else if (Array.isArray(payload)) {
            bodyBase64 = Buffer.from(payload).toString('base64');
          } else if (typeof payload === 'object') {
            if (String(params?.contentType || '').toLowerCase().includes('application/json')) {
              bodyText = JSON.stringify(payload);
              headers['Content-Type'] = headers['Content-Type'] || 'application/json';
            } else {
              const form = new URLSearchParams();
              for (const [k, v] of Object.entries(payload)) {
                form.append(k, v === undefined || v === null ? '' : String(v));
              }
              bodyText = form.toString();
              headers['Content-Type'] = headers['Content-Type'] || 'application/x-www-form-urlencoded';
            }
          }
        }

        const resp = httpFetchRaw(url, {
          method,
          headers,
          bodyText,
          bodyBase64
        });

        if (!params?.muteHttpExceptions && !resp.ok) {
          throw new Error(`Request failed for ${url} returned code ${resp.status}`);
        }

        return {
          getResponseCode: () => resp.status,
          getContentText: () => resp.bodyText || '',
          getContent: () => Array.from(Buffer.from(resp.bodyText || '', 'utf8')),
          getHeaders: () => resp.headers || {},
          getAllHeaders: () => resp.headers || {}
        };
      }
    };

    this.context.Utilities = {
      ...prevUtilities,
      sleep: (ms: number) => {
        const clamped = Math.max(0, Math.min(2000, Number(ms) || 0));
        if (clamped > 0) {
          Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, clamped);
        }
      }
    };

    try {
      return fn(...args);
    } finally {
      this.context.SpreadsheetApp = prevSpreadsheetApp;
      this.context.DriveApp = prevDriveApp;
      this.context.Drive = prevDrive;
      this.context.Session = prevSession;
      this.context.CacheService = prevCacheService;
      this.context.PropertiesService = prevPropertiesService;
      this.context.UrlFetchApp = prevUrlFetchApp;
      this.context.Utilities = prevUtilities;
    }
  }
}
