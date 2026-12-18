/**
 * In-memory Google Drive & Google Sheets mock store mirroring exact folder IDs,
 * spreadsheet schemas, DataValidation rules, merged cells, and Drive blobs
 * expected by CAR, SR, PAC, RMD, RTA, and ARFI.
 */

export interface MockDataValidationRule {
  criteriaType: string;
  criteriaValues: any[];
  allowInvalid: boolean;
}

export interface MockCellMeta {
  value: any;
  display?: string;
  bg?: string;
  fontColor?: string;
  fontWeight?: string;
  numberFormat?: string;
  validation?: MockDataValidationRule | null;
}

export interface MockMergeRegion {
  row: number; // 1-based
  col: number; // 1-based
  numRows: number;
  numCols: number;
}

export interface MockProtectionRecord {
  description: string;
  row: number;
  col: number;
  numRows: number;
  numCols: number;
  editors: string[];
  warningOnly: boolean;
}

export interface MockConditionalRuleRecord {
  ranges: { row: number; col: number; numRows: number; numCols: number }[];
  background: string;
  fontColor: string;
  criteriaType: string;
  criteriaValues: any[];
  formula?: string;
}

export interface MockSheetModel {
  id: number;
  name: string;
  hidden: boolean;
  rows: MockCellMeta[][];
  merges: MockMergeRegion[];
  protections: MockProtectionRecord[];
  conditionalRules: MockConditionalRuleRecord[];
}

export interface MockSpreadsheetModel {
  id: string;
  name: string;
  url: string;
  timeZone: string;
  sheets: MockSheetModel[];
}

export interface MockDriveNode {
  id: string;
  name: string;
  mimeType: string;
  parents: string[];
  modifiedTime: string;
  trashed: boolean;
  url: string;
  targetId?: string;
  targetMimeType?: string;
  blobBytes?: Buffer;
  blobMime?: string;
  sharing?: { access: string; permission: string };
}

export interface MockDriveSheetsStore {
  folders: Map<string, MockDriveNode>;
  files: Map<string, MockDriveNode>;
  spreadsheets: Map<string, MockSpreadsheetModel>;
  xlsxSources: Map<string, () => MockSpreadsheetModel>;
}

const MIME_FOLDER = 'application/vnd.google-apps.folder';
const MIME_SHEET = 'application/vnd.google-apps.spreadsheet';
const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// PNG valid (180x60, RGB) untuk gambar mock Drive & logo SR. Jangan diganti PNG rusak: pdfkit akan menggantung saat Export PDF.
const TINY_PNG_BYTES = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAALQAAAA8CAIAAABATAfQAAACzUlEQVR42u3cxVbUcRiHca5kmJ6B6Rlm5hw7sLATOxC7uwubEBBEukuJkQ6xRQxUxBZRRMUOFHGpv/8NsHDhgvO857mD97P+esn6hEr1DZP1E4XL+kfIBkR4DzwmNSjSe3CU9xBRtPfQaLn/cbl/jHxYjHx4rHzECamRcYpRcYqAk4qAeMXoeMWYBKmxicpxScrxomTlhGTlxBTlpFSRanKaakq61NQM1bQMVWCmKjBLPT1LPSNbPVOUo56Vq54tytPMydPMzdfMOyU1/7RmQYEmqEAbVKhdWKgNLtIGF2sXFWsXe7RLPLolZ3RLS3TLSnTLS6VWlOlWlutFqyr0qyv1a0RV+rVV+nXVPutrpDbU+mwUnfXZVOezuc53yzmpred9t13w3S66aNhxybBTdNmw67Jh9xXDnqsi49564756Y8g1Y0iDcX+D8cB1kengDdOhm6bDolumI42mo42m0NtmUdgdc/hdqYgm87Emc+Q9S2SzJarZEn3fclz0wBLz0BL70Br7yHrisTXusfXkE6n4p9aEZ7ZEUYstqcWW/NyW3GpLabWlvrCniV7a09vsGW32zFf2zHZ7Vrsj+7VUzhtH7ltHnqjDkd/hd+qd3+n3UgUf/ApFH/2KPjmLPzk9n52eL84zX5wlX52lom+usu+uclGnq6LTVfnDVfVT5K7uctd0uWt/uWu73We73XW/vcABDnCAAxzgAAc4wAEOcIADHOAABzjA8X9x/OnxwAEOcIADHOAABzjAAQ5wgAMc4AAHOMABDnCAAxzgAAc4ejeOnp8NDnCAAxzgAAc4wAEOcIADHOAABzjAAQ5wgAMc4AAHOMDRu3H0/DxwgAMc4AAHOMABDnCAAxzgAAc4wAEOcIADHOAABzjAAQ5wgAMc4AAHOMABDnCAAxzgAAcTDMxbgwMc4AAHOMABDnCAAxzgAAc4wAEOcIDjX3H8BcbiUvQgo+RIAAAAAElFTkSuQmCC',
  'base64'
);

// SVG-as-PNG-or-SVG helper for RTA evidence preview
function makeMockEvidenceSvgBuffer(label: string, color: string): Buffer {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="640" height="420" viewBox="0 0 640 420">' +
    '<rect width="640" height="420" fill="#0f172a"/>' +
    '<rect x="24" y="24" width="592" height="372" rx="16" fill="#1e293b" stroke="' + color + '" stroke-width="2"/>' +
    '<circle cx="170" cy="210" r="78" fill="' + color + '" opacity="0.22"/>' +
    '<circle cx="170" cy="210" r="46" fill="' + color + '" opacity="0.75"/>' +
    '<text x="285" y="185" fill="#f8fafc" font-family="Arial,sans-serif" font-size="24" font-weight="bold">' + label + '</text>' +
    '<text x="285" y="220" fill="#94a3b8" font-family="Arial,sans-serif" font-size="16">Timbangan Digital: 4.85 KG (Verified)</text>' +
    '<text x="285" y="248" fill="#38bdf8" font-family="Arial,sans-serif" font-size="14">Drive Evidence Proxy • Cost Control Dashboard</text>' +
    '</svg>';
  return Buffer.from(svg, 'utf8');
}

function cell(value: any, display?: string, bg = '#ffffff', validation: MockDataValidationRule | null = null): MockCellMeta {
  return {
    value,
    display: display !== undefined ? display : formatDefaultDisplay(value),
    bg,
    fontColor: '#0f172a',
    fontWeight: 'normal',
    numberFormat: 'General',
    validation
  };
}

function pctCell(decimalVal: number, bg = '#ffffff'): MockCellMeta {
  const pctText = (decimalVal * 100).toFixed(2) + '%';
  return {
    value: decimalVal,
    display: pctText,
    bg,
    fontColor: '#0f172a',
    fontWeight: 'normal',
    numberFormat: '0.00%',
    validation: null
  };
}

function formatDefaultDisplay(v: any): string {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) {
    const d = String(v.getDate()).padStart(2, '0');
    const m = String(v.getMonth() + 1).padStart(2, '0');
    const y = v.getFullYear();
    return `${d}/${m}/${y}`;
  }
  return String(v);
}

function padRow(cells: MockCellMeta[], minLen: number): MockCellMeta[] {
  const out = cells.slice();
  while (out.length < minLen) out.push(cell(''));
  return out;
}

function dateCell(year: number, month1: number, day: number): MockCellMeta {
  const dt = new Date(year, month1 - 1, day, 8, 0, 0);
  const d = String(day).padStart(2, '0');
  const m = String(month1).padStart(2, '0');
  return cell(dt, `${d}/${m}/${year}`);
}

/**
 * Builds a complete Store Data Analysis spreadsheet matching all tabs & exact column offsets
 * expected by CAR, SR, and ARFI.
 */
function buildStoreDataAnalysisSpreadsheet(
  id: string,
  name: string,
  storeName: string,
  year: number,
  month1: number,
  profile: string
): MockSpreadsheetModel {
  const daysInMonth = 31;
  const soWidth = 10 + daysInMonth * 3; // col index 10 + (day-1)*3
  const varWidth = 4 + daysInMonth * 5; // col index 4 + (day-1)*5
  const kitchenWidth = 7 + daysInMonth * 3; // col index 7 + (day-1)*3

  // 1) Daily - SO
  const soRows: MockCellMeta[][] = [];
  const soH0 = padRow([cell(''), cell('SKU'), cell('ITEM'), cell('SPEC'), cell('UOM UTUH'), cell('UOM POTONG')], soWidth);
  const soH1 = padRow([cell(''), cell(''), cell(''), cell(''), cell(''), cell('')], soWidth);
  for (let d = 1; d <= daysInMonth; d++) {
    const base = 10 + (d - 1) * 3;
    soH0[base] = dateCell(year, month1, d);
    soH1[base] = cell('Utuh');
    soH1[base + 1] = cell('Potong');
    soH1[base + 2] = cell('Usage');
  }
  soRows.push(soH0, soH1);

  const soItems: { catHeader?: string; sku: string; item: string; uomUtuh: string; uomPotong: string; anomalies: Record<number, [number, number, number]> }[] = [
    { catHeader: 'BAHAN BAKU', sku: 'SKU-BB-01', item: 'MANGGA HARUM MANIS', uomUtuh: 'KG', uomPotong: 'GRAM', anomalies: { 3: [12, 500, 18.5], 8: [0, 0, -2.5], 12: [14, 200, 21.0] } },
    { sku: 'SKU-BB-02', item: 'ALPUKAT MENTEGA', uomUtuh: 'KG', uomPotong: 'GRAM', anomalies: { 5: [10, 0, 16.0], 11: [0, 0, -1.8] } },
    { sku: 'SKU-BB-03', item: 'STRAWBERRY FRESH', uomUtuh: 'PACK', uomPotong: 'GRAM', anomalies: { 4: [6, 150, 9.2], 9: [5, 0, 7.5] } },
    { catHeader: 'PEMANIS', sku: 'SKU-PM-01', item: 'GULA CAIR FRUCTOSE', uomUtuh: 'JERIGEN', uomPotong: 'ML', anomalies: { 6: [2, 400, 4.5] } },
    { sku: 'SKU-PM-02', item: 'MADU HUTAN ASLI', uomUtuh: 'BOTOL', uomPotong: 'ML', anomalies: { 10: [0, 0, 2.0] } },
    { catHeader: 'PENUNJANG', sku: 'SKU-PN-01', item: 'CUP 16 OZ JUS ANTARA', uomUtuh: 'SLEEVE', uomPotong: 'PCS', anomalies: { 7: [20, 0, 180] } }
  ];

  for (const it of soItems) {
    if (it.catHeader) {
      const catRow = padRow([cell(''), cell('SKU'), cell(it.catHeader)], soWidth);
      soRows.push(catRow);
    }
    const r = padRow([
      cell(''),
      cell(it.sku),
      cell(it.item),
      cell('STD'),
      cell(it.uomUtuh),
      cell(it.uomPotong)
    ], soWidth);
    for (let d = 1; d <= 15; d++) {
      const base = 10 + (d - 1) * 3;
      const custom = it.anomalies[d];
      if (custom) {
        r[base] = cell(custom[0]);
        r[base + 1] = cell(custom[1]);
        r[base + 2] = cell(custom[2]);
      } else {
        r[base] = cell(8 + (d % 4));
        r[base + 1] = cell(250);
        r[base + 2] = cell(10.5);
      }
    }
    // Day 2 & 12 empty SO check for bojongsari
    if (profile === 'bojongsari' && it.sku === 'SKU-BB-01') {
      r[10 + (11) * 3] = cell('');
      r[10 + (11) * 3 + 1] = cell('');
      r[10 + (11) * 3 + 2] = cell(14.5);
    }
    soRows.push(r);
  }

  // 2) In, TITO (A..H + COGS J,K,L = indices 0..11)
  const inTitoRows: MockCellMeta[][] = [];
  inTitoRows.push(padRow([
    cell('DATE'), cell('KATEGORI'), cell('STORE'), cell('ITEM'), cell('UOM'), cell('QTY'), cell('SURAT JALAN'), cell('COLOR INDICATOR'),
    cell(''), cell('ITEM COGS'), cell('HARGA SATUAN'), cell('UOM HARGA')
  ], 12));

  const cogsTable: [string, number, string][] = [
    ['MANGGA HARUM MANIS', 32000, 'KG'],
    ['ALPUKAT MENTEGA', 38000, 'KG'],
    ['STRAWBERRY FRESH', 45000, 'KG'],
    ['NANAS MADU', 18000, 'KG'],
    ['SEMANGKA MERAH', 12000, 'KG'],
    ['MELON ROCK', 22000, 'KG'],
    ['JAMBU MERAH', 19000, 'KG'],
    ['JERUK PERAS', 21000, 'KG'],
    ['BUAH NAGA MERAH', 24000, 'KG'],
    ['GULA CAIR FRUCTOSE', 28000, 'KG'],
    ['CUP 16 OZ JUS ANTARA', 950, 'PCS'],
    ['ES BATU KRISTAL', 15000, 'PACK']
  ];

  const inTitoEvents: [number, string, string, string, string, number, string, string][] = [
    [3, 'IN', storeName, 'MANGGA HARUM MANIS', 'KG', 20, 'SJ-2026-1201', 'CLEAR'],
    [5, 'IN', storeName, 'ALPUKAT MENTEGA', 'KG', 15, 'SJ-2026-1202', 'CLEAR'],
    [8, 'OUT', 'BOJONGSARI', 'STRAWBERRY FRESH', 'PACK', 4, 'TITO-1203', profile === 'kelapa_dua' ? 'NOT CLEAR' : 'CLEAR'],
    [10, 'IN', storeName, 'JERUK PERAS', 'KG', 25, '', 'TO BE CONFIRM'],
    [12, 'IN', storeName, 'MANGGA HARUM MANIS', 'PCS', 12, 'SJ-2026-1209', 'ADJUST BY CC']
  ];

  const totalTitoRows = Math.max(cogsTable.length, inTitoEvents.length);
  for (let i = 0; i < totalTitoRows; i++) {
    const ev = inTitoEvents[i];
    const cogs = cogsTable[i];
    const row = padRow([], 12);
    if (ev) {
      row[0] = dateCell(year, month1, ev[0]);
      row[1] = cell(ev[1]);
      row[2] = cell(ev[2]);
      row[3] = cell(ev[3]);
      row[4] = cell(ev[4]);
      row[5] = cell(ev[5]);
      row[6] = cell(ev[6]);
      row[7] = cell(ev[7]);
    }
    if (cogs) {
      row[9] = cell(cogs[0]);
      row[10] = cell(cogs[1]);
      row[11] = cell(cogs[2]);
    }
    inTitoRows.push(row);
  }

  // 3) Variance - Usage
  const varRows: MockCellMeta[][] = [];
  const varH0 = padRow([cell('SKU'), cell('ITEM'), cell('UOM'), cell('PRICE')], varWidth);
  const varH1 = padRow([cell(''), cell(''), cell(''), cell('')], varWidth);
  for (let d = 1; d <= daysInMonth; d++) {
    const base = 4 + (d - 1) * 5;
    varH0[base] = dateCell(year, month1, d);
    varH1[base] = cell('Sys');
    varH1[base + 1] = cell('Act');
    varH1[base + 2] = cell('Selisih');
    varH1[base + 3] = cell('%');
    varH1[base + 4] = cell('Lamp');
  }
  varRows.push(varH0, varH1);

  const varData: { cat?: string; sku: string; item: string; uom: string; anomalies: Record<number, [number, number, number, number, string]> }[] = [
    {
      cat: 'BUAH POTONG',
      sku: 'BP-01',
      item: 'MANGGA HARUM MANIS',
      uom: 'KG',
      anomalies: {
        4: [12.0, 14.8, 2.8, 0.233, '🔴'],
        9: [10.0, 13.4, 3.4, 0.34, '🔴'],
        13: [11.5, 14.2, 2.7, 0.235, '🔴']
      }
    },
    {
      sku: 'BP-02',
      item: 'ALPUKAT MENTEGA',
      uom: 'KG',
      anomalies: {
        5: [9.0, 11.2, 2.2, 0.244, '🔴'],
        11: [8.5, 6.2, -2.3, -0.27, '🔴']
      }
    },
    {
      cat: 'BUAH FROZEN',
      sku: 'BF-01',
      item: 'STRAWBERRY FROZEN',
      uom: 'GRAM',
      anomalies: {
        7: [1500, 1950, 450, 0.3, '🔴'],
        14: [1600, 2100, 500, 0.3125, '🔴']
      }
    },
    {
      cat: 'BUAH PERAS',
      sku: 'BR-01',
      item: 'JERUK PERAS',
      uom: 'KG',
      anomalies: {
        6: [22.0, 27.5, 5.5, 0.25, '🔴']
      }
    },
    {
      cat: 'CEMILAN',
      sku: 'CM-01',
      item: 'SALAD BUAH CUP 300ML',
      uom: 'PCS',
      anomalies: {
        10: [15, 18, 3, 0.2, '🔴']
      }
    }
  ];

  for (const v of varData) {
    if (v.cat) {
      varRows.push(padRow([cell('SKU'), cell(v.cat), cell('UOM'), cell('STATUS')], varWidth));
    }
    const row = padRow([cell(v.sku), cell(v.item), cell(v.uom), cell('')], varWidth);
    for (let d = 1; d <= 15; d++) {
      const base = 4 + (d - 1) * 5;
      const a = v.anomalies[d];
      if (a) {
        row[base] = cell(a[0]);
        row[base + 1] = cell(a[1]);
        row[base + 2] = cell(a[2]);
        row[base + 3] = pctCell(a[3]);
        row[base + 4] = cell(a[4]);
      } else {
        row[base] = cell(10);
        row[base + 1] = cell(10);
        row[base + 2] = cell(0);
        row[base + 3] = pctCell(0);
        row[base + 4] = cell('🟢');
      }
    }
    varRows.push(row);
  }

  // 4) Penyusutan
  const penRows: MockCellMeta[][] = [];
  const penH0 = padRow([cell('SKU'), cell('ITEM'), cell('UOM'), cell('BATAS')], varWidth);
  const penH1 = padRow([cell(''), cell(''), cell(''), cell('')], varWidth);
  for (let d = 1; d <= daysInMonth; d++) {
    const base = 4 + (d - 1) * 5;
    penH0[base] = dateCell(year, month1, d);
    penH1[base] = cell('Sys');
    penH1[base + 1] = cell('Act');
    penH1[base + 2] = cell('Selisih');
    penH1[base + 3] = cell('%');
    penH1[base + 4] = cell('Lamp');
  }
  penRows.push(penH0, penH1);

  const penData: { sku: string; item: string; uom: string; anomalies: Record<number, [number, number, number, number, string]> }[] = [
    {
      sku: 'PS-01',
      item: 'SEMANGKA MERAH',
      uom: 'KG',
      anomalies: {
        4: [30.0, 26.8, -3.2, -0.1067, '🔴'],
        10: [28.0, 25.1, -2.9, -0.1036, '🔴'],
        12: [25.0, 22.9, -2.1, -0.084, '🔴']
      }
    },
    {
      sku: 'PS-02',
      item: 'MELON ROCK',
      uom: 'KG',
      anomalies: {
        6: [20.0, 17.6, -2.4, -0.12, '🔴'],
        14: [18.0, 16.3, -1.7, -0.0944, '🔴']
      }
    },
    {
      sku: 'PS-03',
      item: 'BUAH NAGA MERAH',
      uom: 'KG',
      anomalies: {
        8: [16.0, 14.5, -1.5, -0.0938, '🔴']
      }
    }
  ];

  for (const p of penData) {
    const row = padRow([cell(p.sku), cell(p.item), cell(p.uom), cell('-5%')], varWidth);
    for (let d = 1; d <= 15; d++) {
      const base = 4 + (d - 1) * 5;
      const a = p.anomalies[d];
      if (a) {
        row[base] = cell(a[0]);
        row[base + 1] = cell(a[1]);
        row[base + 2] = cell(a[2]);
        row[base + 3] = pctCell(a[3]);
        row[base + 4] = cell(a[4]);
      } else {
        row[base] = cell(20);
        row[base + 1] = cell(19.6);
        row[base + 2] = cell(-0.4);
        row[base + 3] = pctCell(-0.02);
        row[base + 4] = cell('🟢');
      }
    }
    penRows.push(row);
  }

  // 5) Cost Drivers (Col B=item, Col N index 13 = Actual)
  const cdRows: MockCellMeta[][] = [
    padRow([cell('NO'), cell('ITEM'), cell('TARGET'), ...Array(10).fill(cell('')), cell('ACTUAL')], 15),
    padRow([cell(1), cell('MANGGA HARUM MANIS'), cell(450000), ...Array(10).fill(cell('')), cell(profile === 'kelapa_dua' ? -185000 : 120000)], 15),
    padRow([cell(2), cell('ES BATU KRISTAL'), cell(200000), ...Array(10).fill(cell('')), cell(-45000)], 15)
  ];

  // 6) Process - Management (A..H)
  const pmRows: MockCellMeta[][] = [
    padRow([cell('DATE'), cell('KATEGORI'), cell('ITEM'), cell('UOM'), cell('PROCESS QTY'), cell('UOM'), cell('HASIL QTY'), cell('COLOR INDICATOR')], 8),
    padRow([dateCell(year, month1, 4), cell('PROCESS'), cell('MANGGA HARUM MANIS'), cell('KG'), cell(15), cell('KG'), cell(9.8), cell('NOT CLEAR')], 8),
    padRow([dateCell(year, month1, 9), cell('PROCESS'), cell('NANAS MADU'), cell('KG'), cell(12), cell('KG'), cell(8.5), cell('CLEAR')], 8)
  ];

  // 7) Waste - Management (A..I)
  const wmRows: MockCellMeta[][] = [
    padRow([cell('DATE'), cell('KATEGORI'), cell('ITEM'), cell('UOM'), cell('QTY'), cell('EVIDENCE'), cell('COLOR INDICATOR'), cell('REMARK'), cell('INFO')], 9),
    padRow([dateCell(year, month1, 5), cell('WASTE'), cell('STRAWBERRY FRESH'), cell('KG'), cell(1.8), cell('https://drive.google.com/file/d/MockWasteEvidence000000001/view'), cell('NOT CLEAR'), cell('Busuk penyimpanan'), cell('Perlu pengecekan chiller')], 9),
    padRow([dateCell(year, month1, 11), cell('WASTE'), cell('JAMBU MERAH'), cell('KG'), cell(2.4), cell('https://drive.google.com/file/d/MockWasteEvidence000000002/view'), cell('CLEAR'), cell('Sortir penerimaan'), cell('Sudah disetujui AM')], 9)
  ];

  // 8) Kitchen Supplies - SO
  const ksRows: MockCellMeta[][] = [];
  const ksH0 = padRow([cell('SKU'), cell('ITEM'), cell('UOM'), cell('MIN'), cell('SPEC'), cell('CAT'), cell('NOTE')], kitchenWidth);
  const ksH1 = padRow([cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell('')], kitchenWidth);
  const ksH2 = padRow([cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell('')], kitchenWidth);
  for (let d = 1; d <= daysInMonth; d++) {
    const base = 7 + (d - 1) * 3;
    ksH0[base] = dateCell(year, month1, d);
    ksH1[base] = cell('End Stock');
    ksH1[base + 1] = cell('Usage');
    ksH1[base + 2] = cell('Status');
  }
  ksRows.push(ksH0, ksH1, ksH2);

  const ksItems: [string, string, string, Record<number, [number, number]>][] = [
    ['KS-01', 'SARUNG TANGAN PLASTIK', 'PACK', { 6: [-1, 3], 12: [2, -2] }],
    ['KS-02', 'TISSUE DAPUR ROLL', 'ROLL', { 9: [4, -1] }],
    ['KS-03', 'SABUN CUCI FOOD GRADE', 'BOTOL', {}]
  ];
  for (const [sku, item, uom, anom] of ksItems) {
    const row = padRow([cell(sku), cell(item), cell(uom)], kitchenWidth);
    for (let d = 1; d <= 15; d++) {
      const base = 7 + (d - 1) * 3;
      const custom = anom[d];
      row[base] = cell(custom ? custom[0] : 5);
      row[base + 1] = cell(custom ? custom[1] : 1);
      row[base + 2] = cell('OK');
    }
    ksRows.push(row);
  }

  return {
    id,
    name,
    url: `https://docs.google.com/spreadsheets/d/${id}/edit`,
    timeZone: 'Asia/Jakarta',
    sheets: [
      { id: 101, name: 'Daily - SO', hidden: false, rows: soRows, merges: [], protections: [], conditionalRules: [] },
      { id: 102, name: 'In, TITO', hidden: false, rows: inTitoRows, merges: [], protections: [], conditionalRules: [] },
      { id: 103, name: 'Variance - Usage', hidden: false, rows: varRows, merges: [], protections: [], conditionalRules: [] },
      { id: 104, name: 'Penyusutan', hidden: false, rows: penRows, merges: [], protections: [], conditionalRules: [] },
      { id: 105, name: 'Cost Drivers', hidden: false, rows: cdRows, merges: [], protections: [], conditionalRules: [] },
      { id: 106, name: 'Process - Management', hidden: false, rows: pmRows, merges: [], protections: [], conditionalRules: [] },
      { id: 107, name: 'Waste - Management', hidden: false, rows: wmRows, merges: [], protections: [], conditionalRules: [] },
      { id: 108, name: 'Kitchen Supplies - SO', hidden: false, rows: ksRows, merges: [], protections: [], conditionalRules: [] }
    ]
  };
}

/**
 * Builds monthly Finding workbook expected by SR and ARFI (`STORE HANDLE`, `REGION 1`, `REGION 2`).
 */
function buildFindingSpreadsheet(id: string, name: string, year: number, month1: number): MockSpreadsheetModel {
  const valKlasifikasi: MockDataValidationRule = {
    criteriaType: 'VALUE_IN_LIST',
    criteriaValues: [['VARIANCE', 'PENYUSUTAN', 'KITCHEN', 'IN/TITO', 'WASTE', 'PROCESS']],
    allowInvalid: true
  };
  const valSheet: MockDataValidationRule = {
    criteriaType: 'VALUE_IN_LIST',
    criteriaValues: [['VARIANCE - USAGE', 'PENYUSUTAN', 'KITCHEN SUPPLIES - SO', 'IN, TITO', 'WASTE - MANAGEMENT', 'PROCESS - MANAGEMENT', 'DAILY - SO']],
    allowInvalid: true
  };
  const valItem: MockDataValidationRule = {
    criteriaType: 'VALUE_IN_LIST',
    criteriaValues: [['MANGGA HARUM MANIS', 'ALPUKAT MENTEGA', 'STRAWBERRY FROZEN', 'SEMANGKA MERAH', 'MELON ROCK', 'JERUK PERAS', 'BUAH NAGA MERAH', 'SALAD BUAH CUP 300ML', 'SARUNG TANGAN PLASTIK', 'TISSUE DAPUR ROLL']],
    allowInvalid: true
  };
  const valStatus: MockDataValidationRule = {
    criteriaType: 'VALUE_IN_LIST',
    criteriaValues: [['NEED FOLLOW UP', 'OPEN', 'ON PROGRESS', 'DONE', 'ADJUST BY CC', 'CLEAR', 'NOT CLEAR']],
    allowInvalid: true
  };
  const valFollowUp: MockDataValidationRule = {
    criteriaType: 'VALUE_IN_LIST',
    criteriaValues: [['CHECK ULANG SO', 'KONFIRMASI STORE', 'ADJUST BY CC', 'SUDAH DIADJUST', 'ESKALASI AM']],
    allowInvalid: true
  };

  const makeRegionRows = (stores: string[]): MockCellMeta[][] => {
    const header = padRow([
      cell('DATA DATE'), cell('DATE CONFIRM'), cell('DUE DATE'), cell('STORE'),
      cell('KLASIFIKASI'), cell('FINDING SHEET'), cell('ITEM'), cell('STATUS'), cell('FOLLOW UP'), cell('EVIDENCE')
    ], 10);

    const makeFindingRow = (day: number, store: string, klas: string, sheetName: string, item: string, status: string, followUp: string, evidence = '') => padRow([
      dateCell(year, month1, day),
      dateCell(year, month1, day + 1),
      dateCell(year, month1, day + 3),
      cell(store),
      cell(klas, undefined, '#ffffff', valKlasifikasi),
      cell(sheetName, undefined, '#ffffff', valSheet),
      cell(item, undefined, '#ffffff', valItem),
      cell(status, undefined, '#ffffff', valStatus),
      cell(followUp, undefined, '#ffffff', valFollowUp),
      cell(evidence)
    ], 10);

    const rows: MockCellMeta[][] = [header];
    if (stores.includes('KELAPA DUA')) {
      rows.push(
        makeFindingRow(4, 'KELAPA DUA', 'VARIANCE', 'VARIANCE - USAGE', 'MANGGA HARUM MANIS', 'CLEAR', 'ADJUST BY CC'),
        makeFindingRow(5, 'KELAPA DUA', 'VARIANCE', 'VARIANCE - USAGE', 'ALPUKAT MENTEGA', 'NOT CLEAR', 'KONFIRMASI STORE'),
        makeFindingRow(4, 'KELAPA DUA', 'PENYUSUTAN', 'PENYUSUTAN', 'SEMANGKA MERAH', 'ON PROGRESS', 'CHECK ULANG SO')
      );
    }
    if (stores.includes('BOJONGSARI')) {
      rows.push(
        makeFindingRow(3, 'BOJONGSARI', 'VARIANCE', 'VARIANCE - USAGE', 'ALPUKAT MENTEGA', 'CLEAR', 'ADJUST BY CC'),
        makeFindingRow(6, 'BOJONGSARI', 'KITCHEN', 'KITCHEN SUPPLIES - SO', 'SARUNG TANGAN PLASTIK', 'NOT CLEAR', 'KONFIRMASI STORE')
      );
    }
    if (stores.includes('JATIASIH')) {
      rows.push(
        makeFindingRow(5, 'JATIASIH', 'PENYUSUTAN', 'PENYUSUTAN', 'MELON ROCK', 'NOT CLEAR', 'KONFIRMASI STORE'),
        makeFindingRow(7, 'JATIASIH', 'VARIANCE', 'VARIANCE - USAGE', 'STRAWBERRY FROZEN', 'CLEAR', 'ADJUST BY CC')
      );
    }
    if (stores.includes('SERANG L&D')) {
      rows.push(
        makeFindingRow(4, 'SERANG L&D', 'PENYUSUTAN', 'PENYUSUTAN', 'BUAH NAGA MERAH', 'CLEAR', 'ADJUST BY CC'),
        makeFindingRow(6, 'SERANG L&D', 'VARIANCE', 'VARIANCE - USAGE', 'JERUK PERAS', 'NOT CLEAR', 'KONFIRMASI STORE')
      );
    }
    return rows;
  };

  const storeHandleRows: MockCellMeta[][] = [
    padRow([cell('NO'), cell('REGION 1'), cell('REGION 2')], 4),
    padRow([cell(1), cell('KELAPA DUA'), cell('JATIASIH')], 4),
    padRow([cell(2), cell('BOJONGSARI'), cell('SERANG L&D')], 4)
  ];

  return {
    id,
    name,
    url: `https://docs.google.com/spreadsheets/d/${id}/edit`,
    timeZone: 'Asia/Jakarta',
    sheets: [
      { id: 201, name: 'STORE HANDLE', hidden: false, rows: storeHandleRows, merges: [], protections: [], conditionalRules: [] },
      { id: 202, name: 'REGION 1', hidden: false, rows: makeRegionRows(['KELAPA DUA', 'BOJONGSARI']), merges: [], protections: [], conditionalRules: [] },
      { id: 203, name: 'REGION 2', hidden: false, rows: makeRegionRows(['JATIASIH', 'SERANG L&D']), merges: [], protections: [], conditionalRules: [] }
    ]
  };
}

/**
 * Builds Petty Cash spreadsheet for PAC.
 */
function buildPacSpreadsheet(id: string, name: string, multiplier: number): MockSpreadsheetModel {
  const mkMonthSheet = (sheetId: number, monthName: string, mNum: number, rowsSpec: [number, string, string, number, number, string][]): MockSheetModel => {
    const rows: MockCellMeta[][] = [
      padRow([cell(`PETTY CASH ${name} — ${monthName} 2026`), ...Array(10).fill(cell(''))], 11),
      padRow([cell('TANGGAL'), cell('RINCIAN'), cell('KETERANGAN'), cell('HARGA'), cell('QTY'), cell('UANG MASUK'), cell('UANG KELUAR'), cell(''), cell(''), cell('KATEGORI'), cell('')], 11)
    ];
    for (const [day, rincian, ket, harga, qty, kat] of rowsSpec) {
      const unitHarga = Math.round(harga * multiplier);
      const total = unitHarga * qty;
      rows.push(padRow([
        dateCell(2026, mNum, day),
        cell(rincian),
        cell(ket),
        cell(unitHarga),
        cell(qty),
        cell(0),
        cell(total),
        cell(''),
        cell(''),
        cell(kat),
        cell('')
      ], 11));
    }
    return { id: sheetId, name: monthName, hidden: false, rows, merges: [], protections: [], conditionalRules: [] };
  };

  const desRows: [number, string, string, number, number, string][] = [
    [2, 'ES BATU KRISTAL 10 PACK', 'Tambahan weekend', 18000, 10, 'OPERASIONAL'],
    [4, 'PLASTIK KRESEK TAKEAWAY', 'Stok mingguan kasir', 26000, 4, 'PACKAGING'],
    [7, 'GAS LPG 12KG', 'Dapur potong', 215000, 1, 'UTILITAS'],
    [9, 'ES BATU KRISTAL 8 PACK', 'Pemesanan susulan', 18000, 8, 'OPERASIONAL'],
    [12, 'GALON AIR MINERAL', 'Isi ulang pantry', 21000, 6, 'PANTRY'],
    [15, 'TISU NAPKIN KASIR', 'Kebutuhan meja', 14500, 12, 'PACKAGING'],
    [19, 'SABUN CUCI FOOD GRADE', 'Sanitasi alat blender', 42000, 3, 'KEBERSIHAN'],
    [23, 'ES BATU KRISTAL 12 PACK', 'Libur Natal', 18000, 12, 'OPERASIONAL']
  ];

  const novRows: [number, string, string, number, number, string][] = [
    [3, 'ES BATU KRISTAL 10 PACK', 'Stok awal November', 17500, 10, 'OPERASIONAL'],
    [8, 'PLASTIK KRESEK TAKEAWAY', 'Stok kasir', 25000, 4, 'PACKAGING'],
    [14, 'GAS LPG 12KG', 'Dapur potong', 210000, 1, 'UTILITAS'],
    [21, 'GALON AIR MINERAL', 'Isi ulang', 21000, 5, 'PANTRY'],
    [26, 'LAP MICROFIBER BLENDER', 'Ganti baru', 19000, 4, 'KEBERSIHAN']
  ];

  const oktRows: [number, string, string, number, number, string][] = [
    [5, 'ES BATU KRISTAL 8 PACK', 'Stok Oktober', 17500, 8, 'OPERASIONAL'],
    [11, 'KERTAS THERMAL STRUK 80MM', 'Kasir utama', 16500, 10, 'ATK'],
    [18, 'GAS LPG 12KG', 'Dapur potong', 210000, 1, 'UTILITAS']
  ];

  const rekapRows: MockCellMeta[][] = [
    padRow([cell('REKAP PETTY CASH'), cell('TOTAL')], 4)
  ];

  return {
    id,
    name,
    url: `https://docs.google.com/spreadsheets/d/${id}/edit`,
    timeZone: 'Asia/Jakarta',
    sheets: [
      mkMonthSheet(301, 'DESEMBER', 12, desRows),
      mkMonthSheet(302, 'NOVEMBER', 11, novRows),
      mkMonthSheet(303, 'OKTOBER', 10, oktRows),
      { id: 304, name: 'REKAP', hidden: false, rows: rekapRows, merges: [], protections: [], conditionalRules: [] }
    ]
  };
}

/**
 * Builds RMD Master Bahan Baku workbook converted from .xlsx.
 */
function buildRmdSpreadsheet(id: string): MockSpreadsheetModel {
  const header = padRow([
    cell('Code'), cell('Nama Item'), cell('UOM'), cell('Isi'), cell('Kategori'), cell('Harga'), cell('1 Dus Isi'), cell('Supplier')
  ], 8);

  const mkRows = (extraIssue: boolean): MockCellMeta[][] => {
    const r: MockCellMeta[][] = [
      header,
      padRow([cell('RM-001'), cell('MANGGA HARUM MANIS GRADE A'), cell('KG'), cell('1'), cell('BUAH POTONG'), cell('32000'), cell('-'), cell('PT SEGAR NUSANTARA')], 8),
      padRow([cell('RM-002'), cell('ALPUKAT MENTEGA PILIHAN'), cell('KG'), cell('1'), cell('BUAH POTONG'), cell('38000'), cell('-'), cell('CV AGRO JAYA')], 8),
      padRow([cell('RM-003'), cell('CUP 16 OZ JUS ANTARA'), cell('DUS'), cell('50'), cell('PACKAGING'), cell('475000'), cell('1000'), cell('PT KEMAS PRIMA')], 8),
      padRow([cell('RM-004'), cell('STRAWBERRY FROZEN 1KG'), cell('PACK'), cell('1'), cell('BUAH FROZEN'), cell('45000'), cell('-'), cell('PT BERRY INDO')], 8),
      padRow([cell('RM-005'), cell('SEDOTAN STERIL HITAM'), cell('DUS'), cell('250'), cell('PACKAGING'), cell('185000'), cell(''), cell('PT KEMAS PRIMA')], 8), // Missing 1 Dus Isi for DUS
      padRow([cell('RM-006'), cell('MADU HUTAN BOTOL 500ML'), cell('BOTOL'), cell('500'), cell('PEMANIS'), cell('64000'), cell('-'), cell('')], 8) // Missing supplier
    ];
    if (extraIssue) {
      r.push(
        padRow([cell('RM-002'), cell('ALPUKAT MENTEGA LOKAL'), cell('KG'), cell('1'), cell('BUAH POTONG'), cell('35000'), cell('-'), cell('CV AGRO JAYA')], 8), // Duplicate code
        padRow([cell('RM-007'), cell('BUAH NAGA MERAH'), cell('KG'), cell('1'), cell('BUAH POTONG'), cell('0'), cell('-'), cell('PT SEGAR NUSANTARA')], 8) // Price 0
      );
    }
    return r;
  };

  return {
    id,
    name: 'CACHE_MASTER_BAHAN_BAKU (jangan dihapus)',
    url: `https://docs.google.com/spreadsheets/d/${id}/edit`,
    timeZone: 'Asia/Jakarta',
    sheets: [
      { id: 401, name: 'Laporan_Cek', hidden: false, rows: [padRow([cell('INFO')], 2)], merges: [], protections: [], conditionalRules: [] },
      { id: 402, name: 'Riwayat_Item', hidden: false, rows: [padRow([cell('HISTORY')], 2)], merges: [], protections: [], conditionalRules: [] },
      { id: 403, name: 'November 2026', hidden: false, rows: mkRows(false), merges: [], protections: [], conditionalRules: [] },
      { id: 404, name: 'Desember 2026', hidden: false, rows: mkRows(true), merges: [], protections: [], conditionalRules: [] }
    ]
  };
}

/**
 * Builds RTA spreadsheet (`1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc`, tab `RETUR BUAH`).
 */
function buildRtaSpreadsheet(): MockSpreadsheetModel {
  const id = '1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc';
  const header = padRow([
    cell('Timestamp'), cell('Area'), cell('Kategori Pengajuan'), cell('Nama Outlet'),
    cell('Nama PIC'), cell('Jabatan'), cell('Tanggal PO'), cell('Tanggal Kedatangan'),
    cell('Buah / Bahan Baku Retur'), cell('QTY Retur (Sebelumnya)'), cell('QTY'), cell('Alasan Detail'),
    cell('Upload Foto Buah'), cell('Alasan Retur'), cell('Bukti Pendukung (Retur)'),
    cell('Nama PIC Issue'), cell('Jabatan Issue'), cell('Tanggal PO Issue'), cell('Tanggal Kedatangan Issue'),
    cell('Buah Issue'), cell('Kategori Issue'), cell('Deskripsi Permasalahan'), cell('Bukti Pendukung'),
    cell('Follow Up Purchasing'), cell('Approval'), cell('Progress Status')
  ], 26);

  const r1 = padRow([
    cell(new Date(2026, 11, 12, 9, 30), '12/12/2026 09:30'),
    cell('JABODETABEK 1'),
    cell('Retur Buah'),
    cell('KELAPA DUA'),
    cell('Raka Pratama'),
    cell('Store Leader'),
    cell(new Date(2026, 11, 11), '11/12/2026'),
    cell(new Date(2026, 11, 12), '12/12/2026'),
    cell('MANGGA HARUM MANIS'),
    cell('0 KG'),
    cell('4.85 KG'),
    cell('Buah memar & terlalu lembek di bagian dasar peti'),
    cell('https://drive.google.com/file/d/MockRtaEvidencePhoto0000001/view'),
    cell('Kualitas Tidak Sesuai Standar'),
    cell('https://drive.google.com/file/d/MockRtaEvidencePhoto0000002/view'),
    cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''),
    cell('Potong nota supplier batch PO-1211'),
    cell(true),
    cell('Selesai Dipotong Nota')
  ], 26);

  const r2 = padRow([
    cell(new Date(2026, 11, 14, 11, 15), '14/12/2026 11:15'),
    cell('JABODETABEK 1'),
    cell('Retur + Issue'),
    cell('BOJONGSARI'),
    cell('Sinta Dewi'),
    cell('PIC Kitchen'),
    cell(new Date(2026, 11, 13), '13/12/2026'),
    cell(new Date(2026, 11, 14), '14/12/2026'),
    cell('STRAWBERRY FRESH'),
    cell('2 PACK'),
    cell('3 PACK'),
    cell('Sebagian berjamur saat dibuka dari box pendingin'),
    cell('https://drive.google.com/file/d/MockRtaEvidencePhoto0000002/view'),
    cell('Berjamur / Busuk'),
    cell(''),
    cell('Sinta Dewi'),
    cell('PIC Kitchen'),
    cell(new Date(2026, 11, 13), '13/12/2026'),
    cell(new Date(2026, 11, 14), '14/12/2026'),
    cell('STRAWBERRY FRESH'),
    cell('Cold Chain Delivery'),
    cell('Suhu box pengiriman di atas 12C saat tiba'),
    cell('https://drive.google.com/file/d/MockRtaEvidencePhoto0000001/view'),
    cell('Menunggu konfirmasi tukar guling dari PT Berry Indo'),
    cell(false),
    cell('Proses Konfirmasi Supplier')
  ], 26);

  const r3 = padRow([
    cell(new Date(2026, 11, 15, 14, 5), '15/12/2026 14:05'),
    cell('JABODETABEK 2'),
    cell('Issue Kualitas'),
    cell('JATIASIH'),
    cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''), cell(''),
    cell('Dimas Wijaya'),
    cell('Store Leader'),
    cell(new Date(2026, 11, 14), '14/12/2026'),
    cell(new Date(2026, 11, 15), '15/12/2026'),
    cell('ALPUKAT MENTEGA'),
    cell('Belum Matang Merata'),
    cell('Tingkat kematangan baru 30%, belum siap diolah hari ini'),
    cell('https://drive.google.com/file/d/MockRtaEvidencePhoto0000001/view'),
    cell(''),
    cell(false),
    cell('Baru Dilaporkan')
  ], 26);

  return {
    id,
    name: '2. Response Retur',
    url: `https://docs.google.com/spreadsheets/d/${id}/edit`,
    timeZone: 'Asia/Jakarta',
    sheets: [
      { id: 501, name: 'RETUR BUAH', hidden: false, rows: [header, r1, r2, r3], merges: [], protections: [], conditionalRules: [] }
    ]
  };
}

export function createMockDriveSheetsStore(): MockDriveSheetsStore {
  const folders = new Map<string, MockDriveNode>();
  const files = new Map<string, MockDriveNode>();
  const spreadsheets = new Map<string, MockSpreadsheetModel>();
  const xlsxSources = new Map<string, () => MockSpreadsheetModel>();

  const addFolder = (id: string, name: string, parents: string[]) => {
    folders.set(id, {
      id,
      name,
      mimeType: MIME_FOLDER,
      parents,
      modifiedTime: '2026-12-16T08:00:00.000Z',
      trashed: false,
      url: `https://drive.google.com/drive/folders/${id}`
    });
  };

  const addSpreadsheet = (model: MockSpreadsheetModel, parents: string[], modifiedTime = '2026-12-16T09:00:00.000Z') => {
    spreadsheets.set(model.id, model);
    files.set(model.id, {
      id: model.id,
      name: model.name,
      mimeType: MIME_SHEET,
      parents,
      modifiedTime,
      trashed: false,
      url: model.url
    });
  };

  // 1) Data Analysis Root (1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB)
  const DATA_ROOT = '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB';
  addFolder(DATA_ROOT, 'DATA ANALYSIS', []);
  addFolder('MockYearFolder202600000000001', '2026', [DATA_ROOT]);
  addFolder('MockYearFolder202500000000001', '2025', [DATA_ROOT]);
  addFolder('MockMonthFolder2026Desember01', '2026 - Desember', ['MockYearFolder202600000000001']);
  addFolder('MockMonthFolder2026November01', '2026 - November', ['MockYearFolder202600000000001']);
  addFolder('MockMonthFolder2025Desember01', '2025 - Desember', ['MockYearFolder202500000000001']);

  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026KelapaDua0001', 'DATA ANALYSIS - KELAPA DUA', 'KELAPA DUA', 2026, 12, 'kelapa_dua'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026Bojongsari001', '32. Data Analysis - 2026 - Desember - Bojong Sari', 'BOJONGSARI', 2026, 12, 'bojongsari'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026Jatiasih00001', 'DATA ANALYSIS - JATIASIH', 'JATIASIH', 2026, 12, 'jatiasih'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026SerangLd00001', 'DATA ANALYSIS L&D - SERANG', 'SERANG', 2026, 12, 'serang'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026CopyCar000001', 'Copy of DATA ANALYSIS - CAR', 'CAR', 2026, 12, 'car_copy'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026PacCopy000001', 'DATA ANALYSIS - PAC (1)', 'PAC', 2026, 12, 'pac_copy'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026NonStore00001', 'Laporan Harian Januari', 'LAPORAN', 2026, 12, 'non_store'),
    ['MockMonthFolder2026Desember01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2026MonthOnly0001', 'DATA ANALYSIS - MEI', 'MEI', 2026, 12, 'month_only'),
    ['MockMonthFolder2026Desember01']
  );
  files.set('MockStoreDes2026CarXlsx000001', {
    id: 'MockStoreDes2026CarXlsx000001',
    name: 'DATA ANALYSIS - CAR.xlsx',
    mimeType: MIME_XLSX,
    parents: ['MockMonthFolder2026Desember01'],
    modifiedTime: '2026-12-16T08:45:00.000Z',
    trashed: false,
    url: 'https://drive.google.com/file/d/MockStoreDes2026CarXlsx000001/view'
  });
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreNov2026KelapaDua0001', 'DATA ANALYSIS - KELAPA DUA', 'KELAPA DUA', 2026, 11, 'kelapa_dua'),
    ['MockMonthFolder2026November01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreNov2026Bojongsari001', 'DATA ANALYSIS - BOJONGSARI', 'BOJONGSARI', 2026, 11, 'bojongsari'),
    ['MockMonthFolder2026November01']
  );
  addSpreadsheet(
    buildStoreDataAnalysisSpreadsheet('MockStoreDes2025KelapaDua0001', 'DATA ANALYSIS - KELAPA DUA', 'KELAPA DUA', 2025, 12, 'kelapa_dua'),
    ['MockMonthFolder2025Desember01']
  );

  // 2) Finding Root (1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v)
  const FINDING_ROOT = '1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v';
  addFolder(FINDING_ROOT, 'FINDING COST CONTROL', []);
  addFolder('MockFindingYear2026000000001', '2026', [FINDING_ROOT]);
  addFolder('MockFindingYear2025000000001', '2025', [FINDING_ROOT]);
  addFolder('MockFindingMonth2026Des00001', '2026 - Desember', ['MockFindingYear2026000000001']);
  addFolder('MockFindingMonth2026Nov00001', '2026 - November', ['MockFindingYear2026000000001']);
  addFolder('MockFindingMonth2025Des00001', '2025 - Desember', ['MockFindingYear2025000000001']);

  addSpreadsheet(
    buildFindingSpreadsheet('MockFindingDesember202600001', 'FINDING DESEMBER 2026', 2026, 12),
    ['MockFindingMonth2026Des00001']
  );
  addSpreadsheet(
    buildFindingSpreadsheet('MockFindingNovember202600001', 'FINDING NOVEMBER 2026', 2026, 11),
    ['MockFindingMonth2026Nov00001']
  );
  addSpreadsheet(
    buildFindingSpreadsheet('MockFindingDesember202500001', 'FINDING DESEMBER 2025', 2025, 12),
    ['MockFindingMonth2025Des00001']
  );

  // 3) SR Logo Folder (1hBk4y9QBeW9YkpbPK-pogoH3AZki7Qib)
  const LOGO_FOLDER = '1hBk4y9QBeW9YkpbPK-pogoH3AZki7Qib';
  addFolder(LOGO_FOLDER, 'LOGO JUS ANTARA', []);
  files.set('MockSrLogoImageFile000000001', {
    id: 'MockSrLogoImageFile000000001',
    name: 'logo_jus_antara.png',
    mimeType: 'image/png',
    parents: [LOGO_FOLDER],
    modifiedTime: '2026-12-01T08:00:00.000Z',
    trashed: false,
    url: 'https://drive.google.com/file/d/MockSrLogoImageFile000000001/view',
    blobBytes: TINY_PNG_BYTES,
    blobMime: 'image/png'
  });

  // 4) PAC Petty Cash Folder (16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK)
  const PAC_FOLDER = '16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK';
  addFolder(PAC_FOLDER, 'PETTY CASH STORES', []);
  addSpreadsheet(buildPacSpreadsheet('MockPacFileKelapaDua0000001', '1. LAPORAN CASH JA - KELAPA DUA', 1.0), [PAC_FOLDER]);
  addSpreadsheet(buildPacSpreadsheet('MockPacFileBojongsari000001', '2. LAPORAN CASH JA - BOJONGSARI', 0.88), [PAC_FOLDER]);
  addSpreadsheet(buildPacSpreadsheet('MockPacFileJatiasih00000001', '3. LAPORAN CASH JA - JATIASIH', 1.15), [PAC_FOLDER]);

  // 5) RMD Source XLSX (1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5)
  const RMD_XLSX_ID = '1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5';
  files.set(RMD_XLSX_ID, {
    id: RMD_XLSX_ID,
    name: 'MASTER_BAHAN_BAKU_2026.xlsx',
    mimeType: MIME_XLSX,
    parents: [],
    modifiedTime: '2026-12-16T07:30:00.000Z',
    trashed: false,
    url: `https://drive.google.com/file/d/${RMD_XLSX_ID}/view`
  });
  xlsxSources.set(RMD_XLSX_ID, () => buildRmdSpreadsheet('MockRmdConvertedSheet0000001'));

  // 6) RTA Spreadsheet (1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc)
  addSpreadsheet(buildRtaSpreadsheet(), []);

  // Mock evidence image blobs for RTA
  files.set('MockRtaEvidencePhoto0000001', {
    id: 'MockRtaEvidencePhoto0000001',
    name: 'bukti_retur_timbangan_1.svg',
    mimeType: 'image/svg+xml',
    parents: [],
    modifiedTime: '2026-12-12T09:30:00.000Z',
    trashed: false,
    url: 'https://drive.google.com/file/d/MockRtaEvidencePhoto0000001/view',
    blobBytes: makeMockEvidenceSvgBuffer('Mangga Harum Manis — Retur #01', '#06b6d4'),
    blobMime: 'image/svg+xml'
  });
  files.set('MockRtaEvidencePhoto0000002', {
    id: 'MockRtaEvidencePhoto0000002',
    name: 'bukti_retur_strawberry_2.svg',
    mimeType: 'image/svg+xml',
    parents: [],
    modifiedTime: '2026-12-14T11:15:00.000Z',
    trashed: false,
    url: 'https://drive.google.com/file/d/MockRtaEvidencePhoto0000002/view',
    blobBytes: makeMockEvidenceSvgBuffer('Strawberry Fresh — Cold Chain Issue', '#3b82f6'),
    blobMime: 'image/svg+xml'
  });

  return { folders, files, spreadsheets, xlsxSources };
}
