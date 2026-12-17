/**
 * ============================================================================
 * MODULE: ARFI (Auto Recap Findings Identification)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var ARFI_Module = (function () {
// --- SOURCE: ARFI/Code.gs ---
/**
- ARFI - AUTOMATICALLY RECAP FINDINGS IDENTIFICATION
- Source: Data Analysis root / TAHUN / BULAN / "DATA ANALYSIS - NAMA STORE"
- Target: Finding root / TAHUN / file Finding bulanan (REGION 1 & REGION 2)
 *
- Catatan setup:
- - Jalankan setupCheck() sekali dari editor untuk memeriksa akses folder.
- - Untuk file XLSX, aktifkan Advanced Google Service: Drive API.
 */
const AUTO_FINDING_CFG = {
  DATA_ANALYSIS_ROOT_ID: '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB',
  FINDING_ROOT_ID: '1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v',
  FILE_PREFIX: 'DATA ANALYSIS - ', // tidak lagi dipakai untuk menyaring file
  DUE_DATE_OFFSET_DAYS: 2,
  HIGHLIGHT_COLOR: '#ea4335',
  LOCK_PREFIX: 'ARFI_LOCK',
  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Jakarta'
};

const VALID_MODES = ['ALL', 'BOTH', 'PENYUSUTAN', 'VARIANCE', 'KITCHEN'];

const DEFAULT_DATA_SHEETS = [
  'Daily - SO',
  'In, TITO',
  'Waste - Management',
  'Penyusutan',
  'Variance - Usage',
  'Kitchen Supplies - SO'
];

const MONTHS = [
  {value:1, name:'Januari', aliases:['JANUARI','JANUARY','JAN']},
  {value:2, name:'Februari', aliases:['FEBRUARI','FEBRUARY','FEB']},
  {value:3, name:'Maret', aliases:['MARET','MARCH','MAR']},
  {value:4, name:'April', aliases:['APRIL','APR']},
  {value:5, name:'Mei', aliases:['MEI','MAY']},
  {value:6, name:'Juni', aliases:['JUNI','JUNE','JUN']},
  {value:7, name:'Juli', aliases:['JULI','JULY','JUL']},
  {value:8, name:'Agustus', aliases:['AGUSTUS','AUGUST','AGU','AUG']},
  {value:9, name:'September', aliases:['SEPTEMBER','SEP','SEPT']},
  {value:10, name:'Oktober', aliases:['OKTOBER','OCTOBER','OKT','OCT']},
  {value:11, name:'November', aliases:['NOVEMBER','NOV']},
  {value:12, name:'Desember', aliases:['DESEMBER','DECEMBER','DES','DEC']}
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('FindingSidebar')
    .setTitle('ARFI - Automatically Recap Findings Identification')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupCheck() {
  const dataRoot = DriveApp.getFolderById(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID);
  const findingRoot = DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID);
  Logger.log('Data Analysis root: ' + dataRoot.getName());
  Logger.log('Finding root: ' + findingRoot.getName());
  return {dataAnalysisRoot:dataRoot.getName(), findingRoot:findingRoot.getName()};
}

/**
- ============================================================================
- 1. OPSI APLIKASI (TAHUN, BULAN, STORE, DAFTAR SHEET) UNTUK DROPDOWN
- ============================================================================
 */
function getAppOptions(year, month) {
  const years = getAvailableYears_();
  const now = new Date();
  let selectedYear = String(year || '');
  if (!selectedYear) {
    selectedYear = years.indexOf(String(now.getFullYear())) > -1
      ? String(now.getFullYear())
      : (years.length ? years[years.length - 1] : String(now.getFullYear()));
  }

  const availability = getMonthAvailability_(selectedYear);
  let selectedMonth = Number(month || 0);
  if (!selectedMonth) {
    selectedMonth = (Number(selectedYear) === now.getFullYear()) ? now.getMonth() + 1 : 12;
    const a = availability[selectedMonth];
    if (!(a && (a.data || a.finding))) {
      for (let m = 12; m >= 1; m--) {
        if (availability[m].data && availability[m].finding) { selectedMonth = m; break; }
      }
      if (!availability[selectedMonth].data) {
        for (let m = 12; m >= 1; m--) {
          if (availability[m].data) { selectedMonth = m; break; }
        }
      }
    }
  }

  const monthsOut = MONTHS.map(function(m) {
    return {value:m.value, name:m.name, hasData:availability[m.value].data, hasFinding:availability[m.value].finding};
  });
  const base = {
    years:years, months:monthsOut, selectedYear:selectedYear, selectedMonth:selectedMonth,
    stores:[], unmatchedHandle:[], availableSheets:DEFAULT_DATA_SHEETS.slice(),
    findingFileName:'', findingFileId:'',
    warning:'', findingWarning:'', dataWarning:''
  };

  let findingInfo = null;
  let regionMap = {};
  try {
    findingInfo = findMonthlyFindingFile_(selectedYear, selectedMonth);
  } catch (err) {
    base.findingWarning = err.message;
  }

  if (findingInfo) {
    base.findingFileName = findingInfo.name;
    base.findingFileId = findingInfo.id;
    try {
      const findingSs = SpreadsheetApp.openById(findingInfo.id);
      regionMap = buildStoreRegionMap_(findingSs);
    } catch (err) {
      base.findingWarning = err.message;
    }
  } else if (!base.findingWarning) {
    base.findingWarning = 'File Finding ' + monthLabel_(selectedMonth) + ' ' + selectedYear +
      ' belum ditemukan di folder Finding/' + selectedYear + ' (file harus berformat Google Sheets dan namanya memuat nama bulan).';
  }

  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, selectedYear, selectedMonth);
  if (!sourceMonthFolders.length) {
    base.dataWarning = 'Folder Data Analysis untuk ' + monthLabel_(selectedMonth) + ' ' + selectedYear + ' belum ditemukan (struktur: Tahun > Bulan).';
    base.warning = base.findingWarning || base.dataWarning;
    return base;
  }

  const built = buildStoreEntries_(sourceMonthFolders, regionMap);
  base.stores = built.entries.map(function(e) {
    return {name:e.name, region:e.region, fileName:e.fileName, matched:e.matched, isGoogleSheet:e.info.isGoogleSheet};
  });
  base.unmatchedHandle = findingInfo ? built.unmatchedHandle : [];

  // Ambil daftar sheet dari salah satu file Google Sheets Data Analysis bulan terpilih
  const sampleGs = built.entries.find(function(e) { return e.info && e.info.isGoogleSheet; });
  if (sampleGs) {
    try {
      const sampleSs = SpreadsheetApp.openById(sampleGs.info.id);
      const sheetNames = sampleSs.getSheets()
        .filter(function(sh) { return !sh.isSheetHidden(); })
        .map(function(sh) { return sh.getName(); });
      if (sheetNames.length > 0) {
        base.availableSheets = sheetNames;
      }
    } catch (e) {}
  }

  if (!base.stores.length) {
    base.dataWarning = 'Tidak ada file spreadsheet di folder ' + monthLabel_(selectedMonth) + ' ' + selectedYear + '.';
  }
  try {
    const info = describeMonthFolders_(sourceMonthFolders);
    if (info.folderNames.length > 1) {
      base.dataWarning = (base.dataWarning ? base.dataWarning + ' ' : '') + info.folderNames.length +
        ' folder cocok bulan ini dan semuanya dibaca: ' + info.folderNames.join('; ') + '.';
    }
    const skipped = info.skipped;
    if (skipped.length) {
      base.dataWarning = (base.dataWarning ? base.dataWarning + ' ' : '') + skipped.length +
        ' item di folder bulan ini tidak terbaca sebagai file store: ' +
        skipped.slice(0, 8).join('; ') + (skipped.length > 8 ? '; ...' : '') + '.';
    }
  } catch (e) {}

  base.warning = [base.findingWarning, base.dataWarning].filter(Boolean).join(' ');
  return base;
}

/**
- ============================================================================
- 1A. AUTO RECAP (TULIS KE FILE FINDING)
- ============================================================================
 */
function runAutoFindingFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const selectedStores = Array.isArray(payload.selectedStores) ? payload.selectedStores : [];
  const startDay = parseInt(payload.startDay, 10);
  const endDay = parseInt(payload.endDay, 10);
  const targetMode = String(payload.targetMode || 'ALL').toUpperCase();
  const targetSheet = String(payload.targetSheet || 'AUTO').toUpperCase();
  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!selectedStores.length) throw new Error('Pilih minimal 1 store terlebih dahulu.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > daysInMonth || startDay > endDay) {
    throw new Error('Rentang tanggal tidak valid. Bulan terpilih memiliki ' + daysInMonth + ' hari.');
  }
  if (VALID_MODES.indexOf(targetMode) < 0) throw new Error('Mode pemeriksaan tidak valid.');
  if (['AUTO','REGION 1','REGION 2'].indexOf(targetSheet) < 0) throw new Error('Sheet tujuan tidak valid.');
  return executeAutoFinding(year, month, startDay, endDay, selectedStores, targetMode, targetSheet);
}

function executeAutoFinding(year, month, startDay, endDay, targetStores, targetMode, targetSheet) {
  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
  if (!sourceMonthFolders.length) throw new Error('Folder Data Analysis untuk ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan. Periksa struktur folder Tahun > Bulan.');
  const findingInfo = findMonthlyFindingFile_(year, month);
  if (!findingInfo) throw new Error('File Finding bulanan ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan di folder Finding/' + year + '.');

  const masterSs = SpreadsheetApp.openById(findingInfo.id);
  const fullRegionMap = buildStoreRegionMap_(masterSs);
  const built = buildStoreEntries_(sourceMonthFolders, fullRegionMap);
  const entryByName = {};
  built.entries.forEach(function(e) { entryByName[e.name] = e; });

  const storesToProcess = targetStores.map(function(s){return String(s || '').trim().toUpperCase();})
    .filter(function(s){return !!entryByName[s];});
  if (!storesToProcess.length) throw new Error('Store yang dipilih tidak ditemukan di folder Data Analysis bulan ini. Muat ulang daftar store.');

  const today = new Date();
  const confirmDay = today.getDate();
  const daysInSelectedMonth = new Date(Number(year), Number(month), 0).getDate();
  const dueDay = Math.min(confirmDay + AUTO_FINDING_CFG.DUE_DATE_OFFSET_DAYS, daysInSelectedMonth);
  const sheetR1 = masterSs.getSheetByName('REGION 1');
  const sheetR2 = masterSs.getSheetByName('REGION 2');
  if (!sheetR1 || !sheetR2) throw new Error("File Finding harus memiliki sheet 'REGION 1' dan 'REGION 2'.");

  cleanupOrphanBlankItemRows_(sheetR1);
  cleanupOrphanBlankItemRows_(sheetR2);
  const dropdownLookup = {'REGION 1':getRecapDropdownLookup_(sheetR1, 7),'REGION 2':getRecapDropdownLookup_(sheetR2, 7)};
  const colLookup = {
    'REGION 1':{E:getRecapDropdownLookup_(sheetR1, 5), F:getRecapDropdownLookup_(sheetR1, 6), H:getRecapDropdownLookup_(sheetR1, 8)},
    'REGION 2':{E:getRecapDropdownLookup_(sheetR2, 5), F:getRecapDropdownLookup_(sheetR2, 6), H:getRecapDropdownLookup_(sheetR2, 8)}
  };
  const existingKeys = {'REGION 1':getExistingFindingKeys_(sheetR1),'REGION 2':getExistingFindingKeys_(sheetR2)};
  const newRows = {'REGION 1':[],'REGION 2':[]};
  const warnings = [];
  const newArrivalNotes = [];
  let scannedCount = 0;

  storesToProcess.forEach(function(storeName) {
    const entry = entryByName[storeName];
    const targetRegion = targetSheet === 'AUTO' ? entry.region : targetSheet;
    if (!targetRegion) { warnings.push(storeName + ' (tidak terdaftar di STORE HANDLE; pilih sheet tujuan manual)'); return; }
    const opened = openStoreSpreadsheet_(entry.info);
    if (!opened || !opened.ss) { warnings.push(storeName + ' (gagal membuka file; XLSX memerlukan Drive API)'); return; }
    try {
      scannedCount++;
      const scanOut = collectStoreFindings_(opened.ss, storeName, startDay, endDay, targetMode);
      scanOut.newArrivals.forEach(function(note){newArrivalNotes.push(note);});
      scanOut.findings.forEach(function(f) {
        let resolvedItem = resolveDropdownItem_(f.rawItem, f.findingSheet, f.category, dropdownLookup[targetRegion], f.uom);
        // Item yang belum ada di dropdown tetap direkam (ditandai saat penulisan)
        if (!resolvedItem) {
          resolvedItem = f.uom ? f.rawItem + ' (' + f.uom + ')' : resolveDropdownItem_(f.rawItem, f.findingSheet, f.category, null, f.uom);
        }
        const uniqueKey = [f.dataDate,storeName,normalizeKey_(f.findingSheet),normalizeKey_(f.klasifikasi),normalizeKey_(resolvedItem)].join('|');
        if (existingKeys[targetRegion][uniqueKey]) return;
        const cl = colLookup[targetRegion];
        const rawStatus = f.status || 'NOT CLEAR';
        const klasOut = resolveColumnValue_(f.klasifikasi, cl.E);
        const sheetOut = resolveColumnValue_(f.findingSheet, cl.F);
        const statusOut = resolveColumnValue_(rawStatus, cl.H);
        if (klasOut === null || sheetOut === null || statusOut === null) {
          warnings.push(storeName + ' Tgl ' + f.dataDate + ': nilai "' + (klasOut === null ? f.klasifikasi : (sheetOut === null ? f.findingSheet : rawStatus)) + '" tidak ada di dropdown ' + targetRegion + ' (kolom ' + (klasOut === null ? 'E' : (sheetOut === null ? 'F' : 'H')) + ')');
          return;
        }
        existingKeys[targetRegion][uniqueKey] = true;
        newRows[targetRegion].push([f.dataDate,confirmDay,dueDay,storeName,klasOut,sheetOut,resolvedItem,statusOut,'','']);
      });
    } catch (err) {
      warnings.push(storeName + ' (error: ' + err.message + ')');
    } finally {
      if (opened.tempId) { try { DriveApp.getFileById(opened.tempId).setTrashed(true); } catch (e) {} }
    }
  });

  [['REGION 1', sheetR1], ['REGION 2', sheetR2]].forEach(function(p) {
    try {
      appendRecapRows_(p[1], sortRowsByDate_(newRows[p[0]], storesToProcess), warnings);
    } catch (err) {
      warnings.push('Gagal menulis ke ' + p[0] + ': ' + err.message);
      newRows[p[0]] = [];
    }
  });
  SpreadsheetApp.flush();
  return {year:year, month:monthLabel_(month), findingFileName:findingInfo.name, targetSheet:targetSheet,
    processedCount:scannedCount, selectedCount:storesToProcess.length, startDay:startDay, endDay:endDay,
    region1Added:newRows['REGION 1'].length, region2Added:newRows['REGION 2'].length,
    missingFiles:warnings, newArrivalNotes:newArrivalNotes};
}

/**
- ============================================================================
- HELPER KHUSUS AUTO RECAP (DROPDOWN & PENULISAN)
- ============================================================================
 */
// Daftar nilai dari sebuah rule dropdown (list manual ATAU list dari range). null = bukan dropdown.
function getRuleValues_(rule) {
  if (!rule) return null;
  const type = rule.getCriteriaType();
  const args = rule.getCriteriaValues();
  let values = null;
  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    values = args[0];
  } else if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    values = [].concat.apply([], args[0].getDisplayValues());
  }
  return values ? values.map(String).filter(function(v) { return v.trim() !== ''; }) : null;
}

// Baca dropdown dari baris yang AKAN ditulis (bukan dari baris 2/10).
function getRecapDropdownLookup_(sheet, col) {
  const row = Math.min(findLastFilledDataRow_(sheet) + 1, sheet.getMaxRows());
  const rule = sheet.getRange(row, col).getDataValidation();
  const values = getRuleValues_(rule);
  if (!values) return getItemDropdownLookup_(sheet, col);
  const info = { strict: !rule.getAllowInvalid(), exactMap: {}, list: values };
  values.forEach(function(v) { info.exactMap[normalizeKey_(v)] = v; });
  return info;
}

// Sama seperti appendRowsAfterLastData_, tetapi tiap sel D-H dicek dulu ke dropdown-nya
// sehingga satu item yang tidak terdaftar tidak menggagalkan seluruh rekap.
function appendRecapRows_(sheet, rows, warnings) {
  if (!sheet || rows.length === 0) return;
  const startRow = findLastFilledDataRow_(sheet) + 1;
  const endRow = startRow + rows.length - 1;
  if (endRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), endRow - sheet.getMaxRows());
  }

  const range = sheet.getRange(startRow, 1, rows.length, rows[0].length);
  const rules = range.getDataValidations();
  const cache = {};
  const unlisted = {};

  const output = rows.map(function(row, i) {
    const out = row.slice();
    for (let c = 3; c <= 7; c++) {
      const rule = rules[i][c];
      const values = getRuleValues_(rule);
      if (!values || out[c] === '' || values.indexOf(String(out[c])) > -1) continue;

      const key = normalizeKey_(out[c]);
      if (!cache[c + '|' + key]) {
        cache[c + '|' + key] = values.filter(function(v) { return normalizeKey_(v) === key; });
      }
      const match = cache[c + '|' + key];
      if (match.length) { out[c] = match[0]; continue; }

      // Tidak ada di dropdown: sel ini diizinkan menerima nilai (muncul tanda peringatan)
      if (!rule.getAllowInvalid()) {
        sheet.getRange(startRow + i, c + 1).setDataValidation(rule.copy().setAllowInvalid(true).build());
      }
      const label = '"' + out[c] + '" (kolom ' + columnToLetter_(c + 1) + ')';
      if (!unlisted[label]) unlisted[label] = [];
      unlisted[label].push(startRow + i);
    }
    return out;
  });

  range.setValues(output);
  SpreadsheetApp.flush(); // agar error penulisan tertangkap di try/catch pemanggil

  Object.keys(unlisted).forEach(function(label) {
    warnings.push(sheet.getName() + ': ' + label + ' belum ada di dropdown, tetap direkam di baris ' + unlisted[label].join(', '));
  });
}

/**
- ============================================================================
- 1B. AUTO FINDING - HIGHLIGHT TEMUAN LANGSUNG DI FILE DATA ANALYSIS (#ea4335)
- ============================================================================
 */
function runAutoHighlightFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const selectedStores = Array.isArray(payload.selectedStores) ? payload.selectedStores : [];
  const startDay = parseInt(payload.startDay, 10);
  const endDay = parseInt(payload.endDay, 10);
  const targetMode = String(payload.targetMode || 'ALL').toUpperCase();

  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!selectedStores.length) throw new Error('Pilih minimal 1 store terlebih dahulu.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > daysInMonth || startDay > endDay) {
    throw new Error('Rentang tanggal tidak valid. Bulan terpilih memiliki ' + daysInMonth + ' hari.');
  }
  if (VALID_MODES.indexOf(targetMode) < 0) throw new Error('Mode pemeriksaan tidak valid.');

  return executeAutoHighlight(year, month, startDay, endDay, selectedStores, targetMode);
}

function executeAutoHighlight(year, month, startDay, endDay, targetStores, targetMode) {
  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
  if (!sourceMonthFolders.length) {
    throw new Error('Folder Data Analysis untuk ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan. Periksa struktur folder Tahun > Bulan.');
  }

  let regionMap = {};
  try {
    const findingInfo = findMonthlyFindingFile_(year, month);
    if (findingInfo) {
      regionMap = buildStoreRegionMap_(SpreadsheetApp.openById(findingInfo.id));
    }
  } catch (e) {}

  const built = buildStoreEntries_(sourceMonthFolders, regionMap);
  const entryByName = {};
  built.entries.forEach(function(e) { entryByName[e.name] = e; });

  const storesToProcess = targetStores.map(function(s) { return String(s || '').trim().toUpperCase(); })
    .filter(function(s) { return !!entryByName[s]; });
  if (!storesToProcess.length) {
    throw new Error('Store yang dipilih tidak ditemukan di folder Data Analysis bulan ini. Muat ulang daftar store.');
  }

  const warnings = [];
  const newArrivalNotes = [];
  const storeDetails = [];
  let scannedCount = 0;
  let totalVarCells = 0;
  let totalPenCells = 0;
  let totalKitCells = 0;
  let totalVarFindings = 0;
  let totalPenFindings = 0;
  let totalKitFindings = 0;

  storesToProcess.forEach(function(storeName) {
    const entry = entryByName[storeName];
    if (!entry.info.isGoogleSheet) {
      warnings.push(storeName + ' (file berformat Excel .xlsx tidak dapat di-highlight langsung; konversi ke Google Sheets terlebih dahulu)');
      return;
    }

    let storeSs = null;
    try {
      storeSs = SpreadsheetApp.openById(entry.info.id);
    } catch (err) {
      warnings.push(storeName + ' (gagal membuka file: ' + err.message + ')');
      return;
    }

    try {
      scannedCount++;
      const hlOut = highlightStoreFindings_(storeSs, storeName, startDay, endDay, targetMode);
      totalVarCells += hlOut.varianceCells;
      totalPenCells += hlOut.penyusutanCells;
      totalKitCells += hlOut.kitchenCells;
      totalVarFindings += hlOut.varianceFindings;
      totalPenFindings += hlOut.penyusutanFindings;
      totalKitFindings += hlOut.kitchenFindings;
      hlOut.newArrivals.forEach(function(note) { newArrivalNotes.push(note); });

      const storeTotalCells = hlOut.varianceCells + hlOut.penyusutanCells + hlOut.kitchenCells;
      if (storeTotalCells > 0) {
        const parts = [];
        if (hlOut.varianceFindings > 0) parts.push(hlOut.varianceFindings + ' variance');
        if (hlOut.penyusutanFindings > 0) parts.push(hlOut.penyusutanFindings + ' penyusutan');
        if (hlOut.kitchenFindings > 0) parts.push(hlOut.kitchenFindings + ' kitchen SO');
        storeDetails.push(storeName + ': ' + storeTotalCells + ' sel (' + parts.join(', ') + ')');
      }
    } catch (err) {
      warnings.push(storeName + ' (error: ' + err.message + ')');
    }
  });

  SpreadsheetApp.flush();

  return {
    year: year,
    month: monthLabel_(month),
    processedCount: scannedCount,
    selectedCount: storesToProcess.length,
    startDay: startDay,
    endDay: endDay,
    varianceCells: totalVarCells,
    penyusutanCells: totalPenCells,
    kitchenCells: totalKitCells,
    totalCells: totalVarCells + totalPenCells + totalKitCells,
    varianceFindings: totalVarFindings,
    penyusutanFindings: totalPenFindings,
    kitchenFindings: totalKitFindings,
    storeDetails: storeDetails,
    missingFiles: warnings,
    newArrivalNotes: newArrivalNotes
  };
}

function highlightStoreFindings_(storeSs, storeName, startDay, endDay, targetMode) {
  const checkPen = (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'PENYUSUTAN');
  const checkVar = (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'VARIANCE');
  const checkKit = (targetMode === 'ALL' || targetMode === 'KITCHEN');
  const newArrivals = [];
  let penyusutanCells = 0;
  let penyusutanFindings = 0;
  let varianceCells = 0;
  let varianceFindings = 0;
  let kitchenCells = 0;
  let kitchenFindings = 0;

  if (checkPen) {
    const shPen = findSheetFlexible_(storeSs, 'Penyusutan');
    if (shPen && shPen.getLastRow() >= 4) {
      const penRange = shPen.getDataRange();
      const penData = penRange.getValues();
      const penDisplay = penRange.getDisplayValues();
      const penCellA1s = [];

      for (let r = 0; r < penData.length; r++) {
        if (rowHasAdjustByCC_(penData[r])) continue;

        const colA = normalizeKey_(penData[r][0]);
        const rawItem = String(penData[r][1] || '').trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (colA === 'SKU' || itemUpper === 'BUAH POTONG' || itemUpper === 'BUAH PERAS' || itemUpper === 'TOTAL') {
          continue;
        }

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const actCol  = 5 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const pctCol  = 7 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= penData[r].length) break;

          const sys  = toNumberOrNull_(penData[r][sysCol]);
          const act  = toNumberOrNull_(penData[r][actCol]);
          const qty  = toNumberOrNull_(penData[r][qtyCol]);
          const pct  = toPercentPointsOrNull_(penDisplay[r][pctCol], penData[r][pctCol]);
          const lamp = String(penData[r][lampCol] || '').trim();

          if (lamp.indexOf('\u26AA') > -1) continue;
          if (qty === null) continue;

          const isLampRed = lamp.indexOf('🔴') > -1;

          if (isLampRed && qty === 0 && (pct === 0 || pct === null)) {
            if ((sys !== null && sys !== 0) || (act !== null && act !== 0)) {
              newArrivals.push(storeName + ' | Tgl ' + d + ' : ' + rawItem + ' (Utuh)');
            }
            continue;
          }

          if (isLampRed && pct !== null && Math.round(Math.abs(pct) * 100) / 100 === 100) continue;
          if (isLampRed && pct === 0) continue;

          const isPlusAnomaly   = (qty > 0);
          const isRedPctAnomaly = (isLampRed && pct !== null && Math.abs(pct) > 6);

          if (isPlusAnomaly || isRedPctAnomaly) {
            const rowNum = r + 1;
            penCellA1s.push(columnToLetter_(qtyCol + 1) + rowNum);
            penCellA1s.push(columnToLetter_(pctCol + 1) + rowNum);
            penyusutanFindings++;
          }
        }
      }

      if (penCellA1s.length > 0) {
        shPen.getRangeList(penCellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
        penyusutanCells = penCellA1s.length;
      }
    }
  }

  if (checkVar) {
    const shVar = findSheetFlexible_(storeSs, 'Variance - Usage');
    if (shVar && shVar.getLastRow() >= 4) {
      const varData = shVar.getDataRange().getValues();
      const varCellA1s = [];
      let currentCategory = '';
      const knownCategories = [
        'BUAH POTONG',
        'BUAH FROZEN',
        'BUAH PERAS',
        'CEMILAN',
        'NEW PRODUCT DEVELOPMENT'
      ];

      for (let r = 0; r < varData.length; r++) {
        const sku = normalizeKey_(varData[r][0]);
        const rawItem = String(varData[r][1] || '').trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (sku === 'SKU' || knownCategories.indexOf(itemUpper) > -1 || itemUpper === 'TOTAL') {
          if (knownCategories.indexOf(itemUpper) > -1) {
            currentCategory = itemUpper;
          }
          continue;
        }
        if (!currentCategory || rowHasAdjustByCC_(varData[r])) continue;

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= varData[r].length) break;

          const sys  = toNumberOrNull_(varData[r][sysCol]);
          const qty  = toNumberOrNull_(varData[r][qtyCol]);
          const lamp = String(varData[r][lampCol] || '').trim();

          if (lamp.indexOf('\u26AA') > -1) continue;
          if (qty === null) continue;
          if (sys === 0) continue;

          if (isVarianceAnomaly_(currentCategory, itemUpper, qty, lamp)) {
            const rowNum = r + 1;
            varCellA1s.push(columnToLetter_(qtyCol + 1) + rowNum);
            varianceFindings++;
          }
        }
      }

      if (varCellA1s.length > 0) {
        shVar.getRangeList(varCellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
        varianceCells = varCellA1s.length;
      }
    }
  }

  if (checkKit) {
    const shKit = findSheetFlexible_(storeSs, 'Kitchen Supplies - SO');
    if (shKit && shKit.getLastRow() >= 5) {
      const kitData = shKit.getDataRange().getValues();
      const kitCellA1s = [];

      for (let r = 0; r < kitData.length; r++) {
        if (rowHasAdjustByCC_(kitData[r])) continue;

        const colA = normalizeKey_(kitData[r][0]);
        const rawItem = String(kitData[r][1] || '').trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (colA === 'SKU' || itemUpper === 'KITCHEN SUPPLIES' || itemUpper === 'TOTAL') {
          continue;
        }

        for (let d = startDay; d <= endDay; d++) {
          const usageCol = 8 + (d - 1) * 3;
          if (usageCol >= kitData[r].length) break;

          const usage = toNumberOrNull_(kitData[r][usageCol]);
          if (usage === null) continue;

          if (usage < 0) {
            const rowNum = r + 1;
            kitCellA1s.push(columnToLetter_(usageCol + 1) + rowNum);
            kitchenFindings++;
          }
        }
      }

      if (kitCellA1s.length > 0) {
        shKit.getRangeList(kitCellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
        kitchenCells = kitCellA1s.length;
      }
    }
  }

  return {
    penyusutanCells: penyusutanCells,
    penyusutanFindings: penyusutanFindings,
    varianceCells: varianceCells,
    varianceFindings: varianceFindings,
    kitchenCells: kitchenCells,
    kitchenFindings: kitchenFindings,
    newArrivals: newArrivals
  };
}

/**
- ============================================================================
- 1B-2. AUTO UPDATE STATUS - PERBARUI STATUS FINDING (ON PROGRESS / NOT CLEAR)
- Aturan:
-   Semua baris dicek ulang ke data store (tanpa menulis ulang rekap), sesuai filter:
-   Masih masuk threshold/batasan            -> Not Clear
-   Sudah tidak masuk threshold, belum due    -> Clear + On Time
-   Sudah tidak masuk threshold, lewat due    -> Clear + Over Due
- Rule temuan memakai collectStoreFindings_ yang sama dengan Auto Recap.
- ============================================================================
 */
function runAutoUpdateStatusFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const selectedStores = Array.isArray(payload.selectedStores) ? payload.selectedStores : [];
  const startDay = parseInt(payload.startDay, 10);
  const endDay = parseInt(payload.endDay, 10);
  const targetMode = String(payload.targetMode || 'ALL').toUpperCase();

  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!selectedStores.length) throw new Error('Pilih minimal 1 store terlebih dahulu.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > daysInMonth || startDay > endDay) {
    throw new Error('Rentang tanggal tidak valid. Bulan terpilih memiliki ' + daysInMonth + ' hari.');
  }
  if (VALID_MODES.indexOf(targetMode) < 0) throw new Error('Mode pemeriksaan tidak valid.');

  return executeAutoUpdateStatus(year, month, startDay, endDay, selectedStores, targetMode);
}

function executeAutoUpdateStatus(year, month, startDay, endDay, targetStores, targetMode) {
  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
  if (!sourceMonthFolders.length) throw new Error('Folder Data Analysis untuk ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan. Periksa struktur folder Tahun > Bulan.');
  const findingInfo = findMonthlyFindingFile_(year, month);
  if (!findingInfo) throw new Error('File Finding bulanan ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan di folder Finding/' + year + '.');

  const masterSs = SpreadsheetApp.openById(findingInfo.id);
  const built = buildStoreEntries_(sourceMonthFolders, buildStoreRegionMap_(masterSs));
  const entryByName = {};
  built.entries.forEach(function(e) { entryByName[e.name] = e; });

  const storesToProcess = targetStores.map(function(s) { return String(s || '').trim().toUpperCase(); })
    .filter(function(s) { return !!entryByName[s]; });
  if (!storesToProcess.length) throw new Error('Store yang dipilih tidak ditemukan di folder Data Analysis bulan ini. Muat ulang daftar store.');
  const storeSet = {};
  storesToProcess.forEach(function(s) { storeSet[s] = true; });

  const regionSheets = {'REGION 1': masterSs.getSheetByName('REGION 1'), 'REGION 2': masterSs.getSheetByName('REGION 2')};
  if (!regionSheets['REGION 1'] || !regionSheets['REGION 2']) throw new Error("File Finding harus memiliki sheet 'REGION 1' dan 'REGION 2'.");

  // Sheet finding yang ikut diperiksa sesuai pilihan mode
  const allowedFindingSheets = {};
  const dataSheetNameByFinding = {};
  if (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'PENYUSUTAN') {
    allowedFindingSheets['PENYUSUTAN'] = true; dataSheetNameByFinding['PENYUSUTAN'] = 'Penyusutan';
  }
  if (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'VARIANCE') {
    allowedFindingSheets['ANALYSIS USAGE'] = true; dataSheetNameByFinding['ANALYSIS USAGE'] = 'Variance - Usage';
  }
  if (targetMode === 'ALL' || targetMode === 'KITCHEN') {
    allowedFindingSheets['KITCHEN SUPPLIES SO'] = true; dataSheetNameByFinding['KITCHEN SUPPLIES SO'] = 'Kitchen Supplies - SO';
  }

  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const warnings = [];
  const dropdown = {};
  Object.keys(regionSheets).forEach(function(rg) {
    dropdown[rg] = {
      item: getItemDropdownLookup_(regionSheets[rg]),
      status: getItemDropdownLookup_(regionSheets[rg], 8),
      flag: getItemDropdownLookup_(regionSheets[rg], 9)
    };
  });

  // 1) Kumpulkan baris finding yang berstatus On Progress / Not Clear
  const rowsByStore = {};
  let checkedRows = 0;
  Object.keys(regionSheets).forEach(function(rg) {
    const sh = regionSheets[rg];
    const last = findLastFilledDataRow_(sh);
    if (last < 2) return;
    const vals = sh.getRange(2, 1, last - 1, 10).getValues();
    vals.forEach(function(r, i) {
      const item = String(r[6] || '').trim();
      if (!item) return;
      const store = String(r[3] || '').trim().toUpperCase();
      if (!storeSet[store]) return;
      const day = (r[0] instanceof Date && !isNaN(r[0])) ? r[0].getDate() : parseInt(r[0], 10);
      if (isNaN(day) || day < startDay || day > endDay) return;
      const fsKey = normalizeKey_(r[5]);
      if (!allowedFindingSheets[fsKey]) return;
      const st = normalizeKey_(r[7]);
      if (st !== 'ON PROGRESS' && st !== 'NOT CLEAR') return;

      let due = null;
      if (r[2] instanceof Date && !isNaN(r[2])) {
        due = new Date(r[2].getFullYear(), r[2].getMonth(), r[2].getDate());
      } else {
        const dn = parseInt(r[2], 10);
        if (!isNaN(dn)) due = new Date(Number(year), Number(month) - 1, dn);
      }
      if (!due) { warnings.push(store + ' Tgl ' + day + ': "' + item + '" due date kosong/tidak terbaca, dilewati'); return; }

      checkedRows++;
      (rowsByStore[store] = rowsByStore[store] || []).push({
        region: rg, sheetRow: i + 2, day: day, store: store, item: item,
        key: [day, store, fsKey, normalizeKey_(r[4]), normalizeKey_(item)].join('|'),
        fsKey: fsKey, status: st, overdue: todayStart.getTime() > due.getTime()
      });
    });
  });

  // 2) Tentukan status baru tiap baris & pastikan highlight merah #ea4335 tetap terjaga di file Data Analysis
  const updates = [];
  let toNotClear = 0, toOnTime = 0, toOverdue = 0, unchanged = 0, processedCount = 0;
  const storeDetails = [];

  Object.keys(rowsByStore).forEach(function(storeName) {
    const rows = rowsByStore[storeName];
    const entry = entryByName[storeName];
    const counts = {nc: 0, ot: 0, od: 0};
    const needData = rows.length > 0; // semua baris dicek ulang, termasuk yang sudah lewat due date

    let thresholdByRegion = null;
    let sheetOk = {};
    if (needData) {
      let opened = null;
      try {
        opened = openStoreSpreadsheet_(entry.info);
        if (!opened || !opened.ss) {
          warnings.push(storeName + ' (gagal membuka file; baris dilewati. XLSX memerlukan Drive API)');
        } else {
          const out = collectStoreFindings_(opened.ss, storeName, startDay, endDay, targetMode);
          Object.keys(dataSheetNameByFinding).forEach(function(k) {
            sheetOk[k] = !!findSheetFlexible_(opened.ss, dataSheetNameByFinding[k]);
            if (!sheetOk[k]) warnings.push(storeName + ' (sheet "' + dataSheetNameByFinding[k] + '" tidak ditemukan, baris terkait dilewati)');
          });
          thresholdByRegion = {};
          Object.keys(regionSheets).forEach(function(rg) {
            const set = {};
            out.findings.forEach(function(f) {
              const resolved = resolveDropdownItem_(f.rawItem, f.findingSheet, f.category, dropdown[rg].item, f.uom);
              if (!resolved) return;
              set[[f.dataDate, storeName, normalizeKey_(f.findingSheet), normalizeKey_(f.klasifikasi), normalizeKey_(resolved)].join('|')] = true;
            });
            thresholdByRegion[rg] = set;
          });

          // Pastikan setiap item temuan yang diperiksa di Auto Update Status (baik Not Clear maupun Clear)
          // tetap berwarna merah #ea4335 di file Data Analysis store (jika berformat Google Sheets)
          if (entry.info.isGoogleSheet) {
            preserveDataAnalysisHighlights_(opened.ss, rows, dropdown, sheetOk);
          }

          processedCount++;
        }
      } catch (err) {
        thresholdByRegion = null;
        warnings.push(storeName + ' (error: ' + err.message + ')');
      } finally {
        if (opened && opened.tempId) { try { DriveApp.getFileById(opened.tempId).setTrashed(true); } catch (e) {} }
      }
    }

    rows.forEach(function(x) {
      let newStatus, flag = null;
      if (!thresholdByRegion || !sheetOk[x.fsKey]) return; // data tidak terbaca, jangan ubah
      if (thresholdByRegion[x.region][x.key]) {
        newStatus = 'Not Clear';                       // masih masuk threshold
      } else {
        newStatus = 'Clear';                           // sudah tidak masuk threshold
        flag = x.overdue ? 'Over Due' : 'On Time';     // lewat due date -> Over Due, belum -> On Time
      }
      if (newStatus === 'Not Clear' && x.status === 'NOT CLEAR') { unchanged++; return; }

      const dd = dropdown[x.region];
      const statusOut = resolveColumnValue_(newStatus, dd.status);
      const flagOut = flag ? resolveColumnValue_(flag, dd.flag) : null;
      if (statusOut === null || (flag && flagOut === null)) {
        warnings.push(storeName + ' Tgl ' + x.day + ': nilai "' + (statusOut === null ? newStatus : flag) + '" tidak ada di dropdown ' + x.region + ' (kolom ' + (statusOut === null ? 'H' : 'I') + ')');
        return;
      }
      updates.push({sheet: regionSheets[x.region], row: x.sheetRow, status: statusOut, flag: flagOut});
      if (newStatus === 'Not Clear') { toNotClear++; counts.nc++; }
      else if (flag === 'On Time') { toOnTime++; counts.ot++; }
      else { toOverdue++; counts.od++; }
    });

    const changed = counts.nc + counts.ot + counts.od;
    if (changed > 0) {
      const parts = [];
      if (counts.nc) parts.push(counts.nc + ' Not Clear');
      if (counts.ot) parts.push(counts.ot + ' Clear On Time');
      if (counts.od) parts.push(counts.od + ' Clear Over Due');
      storeDetails.push(storeName + ': ' + changed + ' baris (' + parts.join(', ') + ')');
    }
  });

  // 3) Tulis ke sheet Finding (hanya kolom H, dan I bila Clear)
  const grouped = {};
  updates.forEach(function(u) {
    const id = u.sheet.getName();
    (grouped[id] = grouped[id] || {sheet: u.sheet, one: [], two: []})[u.flag ? 'two' : 'one'].push(u);
  });
  Object.keys(grouped).forEach(function(id) {
    const g = grouped[id];
    [['one', 1], ['two', 2]].forEach(function(p) {
      const list = g[p[0]].sort(function(a, b) { return a.row - b.row; });
      let i = 0;
      while (i < list.length) {
        let j = i;
        while (j + 1 < list.length && list[j + 1].row === list[j].row + 1) j++;
        const block = list.slice(i, j + 1).map(function(u) { return p[1] === 1 ? [u.status] : [u.status, u.flag]; });
        g.sheet.getRange(list[i].row, 8, block.length, p[1]).setValues(block);
        i = j + 1;
      }
    });
  });
  SpreadsheetApp.flush();

  return {
    year: year, month: monthLabel_(month), findingFileName: findingInfo.name,
    processedCount: processedCount, selectedCount: storesToProcess.length,
    startDay: startDay, endDay: endDay, checkedRows: checkedRows,
    toNotClear: toNotClear, toClearOnTime: toOnTime, toClearOverdue: toOverdue, unchanged: unchanged,
    totalChanged: toNotClear + toOnTime + toOverdue,
    storeDetails: storeDetails, missingFiles: warnings
  };
}

/**
 * Helper khusus Auto Update Status:
 * Memastikan setiap item temuan yang diperiksa di Auto Update Status (baik Not Clear maupun Clear)
 * tetap memiliki highlight merah #ea4335 pada sel targetnya di file Data Analysis store
 * (dan menghapus Conditional Formatting yang menimpa sel tersebut menjadi putih jika ada).
 */
function preserveDataAnalysisHighlights_(storeSs, rows, dropdown, sheetOk) {
  const bySheet = {
    'PENYUSUTAN': [],
    'ANALYSIS USAGE': [],
    'KITCHEN SUPPLIES SO': []
  };
  rows.forEach(function(x) {
    if (sheetOk[x.fsKey] && bySheet[x.fsKey]) {
      bySheet[x.fsKey].push(x);
    }
  });

  // 1. Sheet Penyusutan (kolom QTY & %)
  if (bySheet['PENYUSUTAN'].length > 0) {
    const shPen = findSheetFlexible_(storeSs, 'Penyusutan');
    if (shPen && shPen.getLastRow() >= 4) {
      const penData = shPen.getDataRange().getValues();
      const rowMap = {};
      let penCategory = 'BUAH POTONG';
      for (let r = 0; r < penData.length; r++) {
        if (rowHasAdjustByCC_(penData[r])) continue;
        const colA = normalizeKey_(penData[r][0]);
        const rawItem = String(penData[r][1] || '').trim();
        const itemUpper = normalizeKey_(rawItem);
        if (!rawItem) continue;
        if (colA === 'SKU' || itemUpper === 'BUAH POTONG' || itemUpper === 'BUAH PERAS' || itemUpper === 'TOTAL') {
          if (itemUpper === 'BUAH POTONG' || itemUpper === 'BUAH PERAS') penCategory = itemUpper;
          continue;
        }
        const entry = { rowNum: r + 1, rawItem: rawItem, category: penCategory, colLen: penData[r].length };
        (rowMap[itemUpper] = rowMap[itemUpper] || []).push(entry);
      }

      const cellA1s = [];
      const targetCoords = [];
      bySheet['PENYUSUTAN'].forEach(function(x) {
        const itemNorm = normalizeKey_(x.item);
        const strippedNorm = normalizeKey_(x.item.replace(/\s*\([^)]*\)\s*$/, ''));
        const candidates = rowMap[strippedNorm] || rowMap[itemNorm] || [];
        candidates.forEach(function(ent) {
          const resolved = resolveDropdownItem_(ent.rawItem, 'PENYUSUTAN', ent.category, dropdown[x.region].item, '');
          if (normalizeKey_(resolved) !== itemNorm && strippedNorm !== normalizeKey_(ent.rawItem)) return;
          const qtyCol = 6 + (x.day - 1) * 5;
          const pctCol = 7 + (x.day - 1) * 5;
          if (pctCol >= ent.colLen) return;
          cellA1s.push(columnToLetter_(qtyCol + 1) + ent.rowNum);
          cellA1s.push(columnToLetter_(pctCol + 1) + ent.rowNum);
          targetCoords.push({ row: ent.rowNum, col: qtyCol + 1 });
          targetCoords.push({ row: ent.rowNum, col: pctCol + 1 });
        });
      });

      if (cellA1s.length > 0) {
        removeOverlappingWhiteCfRules_(shPen, targetCoords);
        shPen.getRangeList(cellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
      }
    }
  }

  // 2. Sheet Variance - Usage (kolom QTY)
  if (bySheet['ANALYSIS USAGE'].length > 0) {
    const shVar = findSheetFlexible_(storeSs, 'Variance - Usage');
    if (shVar && shVar.getLastRow() >= 4) {
      const varData = shVar.getDataRange().getValues();
      const rowMap = {};
      let currentCategory = '';
      const knownCategories = ['BUAH POTONG', 'BUAH FROZEN', 'BUAH PERAS', 'CEMILAN', 'NEW PRODUCT DEVELOPMENT'];
      for (let r = 0; r < varData.length; r++) {
        const sku = normalizeKey_(varData[r][0]);
        const rawItem = String(varData[r][1] || '').trim();
        const itemUpper = normalizeKey_(rawItem);
        if (!rawItem) continue;
        if (sku === 'SKU' || knownCategories.indexOf(itemUpper) > -1 || itemUpper === 'TOTAL') {
          if (knownCategories.indexOf(itemUpper) > -1) currentCategory = itemUpper;
          continue;
        }
        if (!currentCategory || rowHasAdjustByCC_(varData[r])) continue;
        const entry = { rowNum: r + 1, rawItem: rawItem, category: currentCategory, colLen: varData[r].length };
        (rowMap[itemUpper] = rowMap[itemUpper] || []).push(entry);
      }

      const cellA1s = [];
      const targetCoords = [];
      bySheet['ANALYSIS USAGE'].forEach(function(x) {
        const itemNorm = normalizeKey_(x.item);
        const strippedNorm = normalizeKey_(x.item.replace(/\s*\([^)]*\)\s*$/, ''));
        const candidates = rowMap[strippedNorm] || rowMap[itemNorm] || [];
        candidates.forEach(function(ent) {
          const resolved = resolveDropdownItem_(ent.rawItem, 'ANALYSIS - USAGE', ent.category, dropdown[x.region].item, '');
          if (normalizeKey_(resolved) !== itemNorm && strippedNorm !== normalizeKey_(ent.rawItem)) return;
          const qtyCol = 6 + (x.day - 1) * 5;
          if (qtyCol >= ent.colLen) return;
          cellA1s.push(columnToLetter_(qtyCol + 1) + ent.rowNum);
          targetCoords.push({ row: ent.rowNum, col: qtyCol + 1 });
        });
      });

      if (cellA1s.length > 0) {
        removeOverlappingWhiteCfRules_(shVar, targetCoords);
        shVar.getRangeList(cellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
      }
    }
  }

  // 3. Sheet Kitchen Supplies - SO (kolom USAGE)
  if (bySheet['KITCHEN SUPPLIES SO'].length > 0) {
    const shKit = findSheetFlexible_(storeSs, 'Kitchen Supplies - SO');
    if (shKit && shKit.getLastRow() >= 5) {
      const kitData = shKit.getDataRange().getValues();
      const rowMap = {};
      for (let r = 0; r < kitData.length; r++) {
        if (rowHasAdjustByCC_(kitData[r])) continue;
        const colA = normalizeKey_(kitData[r][0]);
        const rawItem = String(kitData[r][1] || '').trim();
        const uom = String(kitData[r][2] || '').trim();
        const itemUpper = normalizeKey_(rawItem);
        if (!rawItem) continue;
        if (colA === 'SKU' || itemUpper === 'KITCHEN SUPPLIES' || itemUpper === 'TOTAL') continue;
        const entry = { rowNum: r + 1, rawItem: rawItem, uom: uom, colLen: kitData[r].length };
        (rowMap[itemUpper] = rowMap[itemUpper] || []).push(entry);
      }

      const cellA1s = [];
      const targetCoords = [];
      bySheet['KITCHEN SUPPLIES SO'].forEach(function(x) {
        const itemNorm = normalizeKey_(x.item);
        const strippedNorm = normalizeKey_(x.item.replace(/\s*\([^)]*\)\s*$/, ''));
        const candidates = rowMap[strippedNorm] || rowMap[itemNorm] || [];
        candidates.forEach(function(ent) {
          const resolved = resolveDropdownItem_(ent.rawItem, 'Kitchen Supplies - SO', 'KITCHEN SUPPLIES', dropdown[x.region].item, ent.uom);
          if (normalizeKey_(resolved) !== itemNorm && strippedNorm !== normalizeKey_(ent.rawItem)) return;
          const usageCol = 8 + (x.day - 1) * 3;
          if (usageCol >= ent.colLen) return;
          cellA1s.push(columnToLetter_(usageCol + 1) + ent.rowNum);
          targetCoords.push({ row: ent.rowNum, col: usageCol + 1 });
        });
      });

      if (cellA1s.length > 0) {
        removeOverlappingWhiteCfRules_(shKit, targetCoords);
        shKit.getRangeList(cellA1s).setBackground(AUTO_FINDING_CFG.HIGHLIGHT_COLOR);
      }
    }
  }
}

/**
 * Menghapus aturan Conditional Formatting yang menimpa warna background sel target menjadi putih (#ffffff)
 * tanpa menyentuh sel lain di dalam range Conditional Formatting tersebut.
 */
function removeOverlappingWhiteCfRules_(sheet, targetCoords) {
  if (!sheet || !targetCoords || !targetCoords.length) return;
  const rules = sheet.getConditionalFormatRules();
  if (!rules || !rules.length) return;

  const targetSet = {};
  targetCoords.forEach(function(c) {
    targetSet[c.row + ':' + c.col] = true;
  });

  let changed = false;
  const nextRules = [];

  rules.forEach(function(rule) {
    const boolCond = rule.getBooleanCondition();
    const bg = boolCond ? String(boolCond.getBackground() || '').toLowerCase() : '';
    const isWhiteBg = (bg === '#ffffff' || bg === '#fff' || bg === 'white');
    if (!isWhiteBg) {
      nextRules.push(rule);
      return;
    }

    const oldRanges = rule.getRanges();
    const keptRanges = [];
    let ruleModified = false;

    oldRanges.forEach(function(rng) {
      const r1 = rng.getRow(), r2 = rng.getLastRow();
      const c1 = rng.getColumn(), c2 = rng.getLastColumn();
      let hasHit = false;
      for (let i = 0; i < targetCoords.length; i++) {
        const tc = targetCoords[i];
        if (tc.row >= r1 && tc.row <= r2 && tc.col >= c1 && tc.col <= c2) {
          hasHit = true;
          break;
        }
      }
      if (!hasHit) {
        keptRanges.push(rng);
        return;
      }

      ruleModified = true;
      for (let r = r1; r <= r2; r++) {
        let segStart = null;
        for (let c = c1; c <= c2 + 1; c++) {
          const isTarget = (c <= c2) && !!targetSet[r + ':' + c];
          if (!isTarget && c <= c2) {
            if (segStart === null) segStart = c;
          } else if (segStart !== null) {
            keptRanges.push(sheet.getRange(r, segStart, 1, c - segStart));
            segStart = null;
          }
        }
      }
    });

    if (!ruleModified) {
      nextRules.push(rule);
    } else {
      changed = true;
      if (keptRanges.length > 0) {
        nextRules.push(rule.copy().setRanges(keptRanges).build());
      }
    }
  });

  if (changed) {
    sheet.setConditionalFormatRules(nextRules);
  }
}

/**
- ============================================================================
- 1C. AUTO LOCK - KUNCI / BUKA KUNCI BARIS & KOLOM TANGGAL DI FILE STORE
- ============================================================================
 */
function runAutoLockFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const selectedStores = Array.isArray(payload.selectedStores) ? payload.selectedStores : [];
  const selectedSheets = Array.isArray(payload.selectedSheets) ? payload.selectedSheets : [];
  const startDay = parseInt(payload.startDay, 10);
  const endDay = parseInt(payload.endDay, 10);
  const lockAction = String(payload.lockAction || 'LOCK').toUpperCase();

  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!selectedStores.length) throw new Error('Pilih minimal 1 store terlebih dahulu.');
  if (!selectedSheets.length) throw new Error('Pilih minimal 1 sheet Data Analysis terlebih dahulu.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > daysInMonth || startDay > endDay) {
    throw new Error('Rentang tanggal tidak valid. Bulan terpilih memiliki ' + daysInMonth + ' hari.');
  }
  if (lockAction !== 'LOCK' && lockAction !== 'UNLOCK') {
    throw new Error('Aksi kunci tidak valid (gunakan LOCK atau UNLOCK).');
  }

  return executeAutoLock(year, month, startDay, endDay, selectedStores, selectedSheets, lockAction);
}

function executeAutoLock(year, month, startDay, endDay, targetStores, targetSheets, lockAction) {
  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
  if (!sourceMonthFolders.length) {
    throw new Error('Folder Data Analysis untuk ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan.');
  }

  let regionMap = {};
  try {
    const findingInfo = findMonthlyFindingFile_(year, month);
    if (findingInfo) {
      regionMap = buildStoreRegionMap_(SpreadsheetApp.openById(findingInfo.id));
    }
  } catch (e) {}

  const built = buildStoreEntries_(sourceMonthFolders, regionMap);
  const entryByName = {};
  built.entries.forEach(function(e) { entryByName[e.name] = e; });

  const storesToProcess = targetStores.map(function(s) { return String(s || '').trim().toUpperCase(); })
    .filter(function(s) { return !!entryByName[s]; });
  if (!storesToProcess.length) {
    throw new Error('Store yang dipilih tidak ditemukan di folder Data Analysis bulan ini.');
  }

  const me = Session.getEffectiveUser();
  const warnings = [];
  const storeDetails = [];
  let processedStores = 0;
  let totalSheetsAffected = 0;
  let totalRangesAffected = 0;

  storesToProcess.forEach(function(storeName) {
    const entry = entryByName[storeName];
    if (!entry.info.isGoogleSheet) {
      warnings.push(storeName + ' (file berformat Excel .xlsx tidak dapat dikunci; konversi ke Google Sheets terlebih dahulu)');
      return;
    }

    let storeSs = null;
    try {
      storeSs = SpreadsheetApp.openById(entry.info.id);
    } catch (err) {
      warnings.push(storeName + ' (gagal membuka file: ' + err.message + ')');
      return;
    }

    try {
      processedStores++;
      let storeSheetsCount = 0;
      let storeRangesCount = 0;
      const sheetNotes = [];

      targetSheets.forEach(function(sheetName) {
        const sheet = findSheetFlexible_(storeSs, sheetName);
        if (!sheet) {
          warnings.push(storeName + ': sheet "' + sheetName + '" tidak ditemukan');
          return;
        }

        const res = (lockAction === 'LOCK')
          ? lockSheetByDates_(sheet, Number(year), Number(month), startDay, endDay, me)
          : unlockSheetByDates_(sheet, Number(year), Number(month), startDay, endDay);

        if (res.warning) {
          warnings.push(storeName + ' (' + sheet.getName() + '): ' + res.warning);
          return;
        }

        if (res.count > 0) {
          storeSheetsCount++;
          storeRangesCount += res.count;
          sheetNotes.push(sheet.getName() + ' (' + res.count + ')');
        }
      });

      totalSheetsAffected += storeSheetsCount;
      totalRangesAffected += storeRangesCount;

      if (storeRangesCount > 0) {
        const verb = (lockAction === 'LOCK') ? 'dikunci' : 'dibuka';
        storeDetails.push(storeName + ': ' + storeRangesCount + ' rentang ' + verb + ' [' + sheetNotes.join(', ') + ']');
      }
    } catch (err) {
      warnings.push(storeName + ' (error: ' + err.message + ')');
    }
  });

  SpreadsheetApp.flush();

  return {
    year: year,
    month: monthLabel_(month),
    lockAction: lockAction,
    processedCount: processedStores,
    selectedCount: storesToProcess.length,
    startDay: startDay,
    endDay: endDay,
    sheetsAffected: totalSheetsAffected,
    rangesAffected: totalRangesAffected,
    storeDetails: storeDetails,
    missingFiles: warnings
  };
}

/**
 * Mengunci baris atau kolom tanggal (startDay..endDay) pada satu sheet agar hanya Cost Control/Owner yang bisa mengedit.
 */
function lockSheetByDates_(sheet, year, month, startDay, endDay, effectiveUser) {
  const layout = detectSheetDateLayout_(sheet, year, month);
  if (!layout) {
    return { count: 0, warning: 'struktur tanggal (kolom/baris) tidak terdeteksi' };
  }

  const existingProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  const existingByTag = {};
  existingProtections.forEach(function(p) {
    const desc = String(p.getDescription() || '');
    if (desc.indexOf(AUTO_FINDING_CFG.LOCK_PREFIX + '|') === 0) {
      existingByTag[desc] = p;
    }
  });

  const maxRows = sheet.getMaxRows();
  const maxCols = sheet.getMaxColumns();
  let lockedCount = 0;

  for (let d = startDay; d <= endDay; d++) {
    const targetRanges = [];

    if (layout.type === 'HORIZONTAL' && layout.dayMap[d]) {
      const span = layout.dayMap[d];
      const numCols = Math.max(1, span.endCol - span.startCol + 1);
      targetRanges.push({
        tag: AUTO_FINDING_CFG.LOCK_PREFIX + '|d=' + d + '|c=' + span.startCol + '-' + span.endCol,
        range: sheet.getRange(1, span.startCol, maxRows, numCols)
      });
    } else if (layout.type === 'VERTICAL' && layout.dayMap[d] && layout.dayMap[d].length) {
      layout.dayMap[d].forEach(function(blk) {
        targetRanges.push({
          tag: AUTO_FINDING_CFG.LOCK_PREFIX + '|d=' + d + '|r=' + blk.startRow + '-' + (blk.startRow + blk.numRows - 1),
          range: sheet.getRange(blk.startRow, 1, blk.numRows, maxCols)
        });
      });
    }

    targetRanges.forEach(function(item) {
      let prot = existingByTag[item.tag];
      if (!prot) {
        prot = item.range.protect().setDescription(item.tag);
      }
      if (effectiveUser) {
        try { prot.addEditor(effectiveUser); } catch (e) {}
      }
      const editors = prot.getEditors();
      const toRemove = editors.filter(function(u) {
        return !effectiveUser || u.getEmail() !== effectiveUser.getEmail();
      });
      if (toRemove.length > 0) {
        try { prot.removeEditors(toRemove); } catch (e) {}
      }
      if (prot.canDomainEdit()) {
        try { prot.setDomainEdit(false); } catch (e) {}
      }
      lockedCount++;
    });
  }

  return { count: lockedCount, warning: '' };
}

/**
 * Membuka kunci proteksi ARFI untuk rentang tanggal (startDay..endDay) pada satu sheet.
 */
function unlockSheetByDates_(sheet, year, month, startDay, endDay) {
  const layout = detectSheetDateLayout_(sheet, year, month);
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  let unlockedCount = 0;

  protections.forEach(function(p) {
    const desc = String(p.getDescription() || '');
    if (desc.indexOf(AUTO_FINDING_CFG.LOCK_PREFIX + '|') !== 0) return;

    const m = desc.match(/\|d=(\d{1,2})(?:\||$)/);
    if (m) {
      const d = parseInt(m[1], 10);
      if (d >= startDay && d <= endDay) {
        p.remove();
        unlockedCount++;
      }
      return;
    }

    // Fallback: cek irisan range jika tag lama tidak memiliki |d=
    if (layout) {
      const r = p.getRange();
      for (let d = startDay; d <= endDay; d++) {
        if (layout.type === 'HORIZONTAL' && layout.dayMap[d]) {
          const span = layout.dayMap[d];
          if (r.getColumn() <= span.endCol && r.getLastColumn() >= span.startCol) {
            p.remove();
            unlockedCount++;
            break;
          }
        } else if (layout.type === 'VERTICAL' && layout.dayMap[d]) {
          const hit = layout.dayMap[d].some(function(blk) {
            return r.getRow() <= (blk.startRow + blk.numRows - 1) && r.getLastRow() >= blk.startRow;
          });
          if (hit) {
            p.remove();
            unlockedCount++;
            break;
          }
        }
      }
    }
  });

  return { count: unlockedCount, warning: '' };
}

/**
 * Mendeteksi otomatis apakah sheet memakai kolom tanggal horizontal (1..31 ke samping)
 * atau baris tanggal vertikal (1..31 ke bawah).
 */
function detectSheetDateLayout_(sheet, year, month) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return null;

  // 1. Cek tata letak HORIZONTAL (header tanggal pada baris 1..6)
  const headerRows = Math.min(6, lastRow);
  const headerRange = sheet.getRange(1, 1, headerRows, lastCol);
  const headerVals = headerRange.getValues();
  const headerMerges = headerRange.getMergedRanges();
  const mergeSpanAt = {};

  headerMerges.forEach(function(m) {
    mergeSpanAt[(m.getRow() - 1) + ':' + (m.getColumn() - 1)] = {
      startCol: m.getColumn(),
      endCol: m.getLastColumn()
    };
  });

  let bestRow = -1;
  let bestRowDays = {};
  let bestRowUniqueCount = 0;

  for (let r = 0; r < headerRows; r++) {
    const rowDays = {};
    let uniqueCount = 0;
    for (let c = 0; c < lastCol; c++) {
      const dayNum = parseSheetDayValue_(headerVals[r][c], year, month);
      if (dayNum !== null && !rowDays[dayNum]) {
        const span = mergeSpanAt[r + ':' + c];
        rowDays[dayNum] = {
          colIdx: c,
          startCol: span ? span.startCol : (c + 1),
          endCol: span ? span.endCol : null
        };
        uniqueCount++;
      }
    }
    if (uniqueCount > bestRowUniqueCount) {
      bestRowUniqueCount = uniqueCount;
      bestRow = r;
      bestRowDays = rowDays;
    }
  }

  if (bestRowUniqueCount >= 3) {
    // Lengkapi endCol jika header tanggal tidak di-merge
    const orderedDays = Object.keys(bestRowDays).map(Number).sort(function(a, b) {
      return bestRowDays[a].startCol - bestRowDays[b].startCol;
    });
    const dayMap = {};
    for (let i = 0; i < orderedDays.length; i++) {
      const d = orderedDays[i];
      const cur = bestRowDays[d];
      let endCol = cur.endCol;
      if (!endCol) {
        if (i + 1 < orderedDays.length) {
          endCol = bestRowDays[orderedDays[i + 1]].startCol - 1;
        } else if (i > 0) {
          const prevWidth = dayMap[orderedDays[i - 1]].endCol - dayMap[orderedDays[i - 1]].startCol + 1;
          endCol = Math.min(lastCol, cur.startCol + prevWidth - 1);
        } else {
          endCol = cur.startCol;
        }
      }
      dayMap[d] = { startCol: cur.startCol, endCol: Math.max(cur.startCol, endCol) };
    }
    return { type: 'HORIZONTAL', dayMap: dayMap };
  }

  // 2. Cek tata letak VERTIKAL (tanggal pada kolom A, B, atau C mulai baris 2)
  if (lastRow < 2) return null;
  const checkCols = Math.min(3, lastCol);
  const colRange = sheet.getRange(1, 1, lastRow, checkCols);
  const colVals = colRange.getValues();
  const colMerges = colRange.getMergedRanges();

  // Ekspansi nilai merge vertikal
  colMerges.forEach(function(m) {
    const topVal = colVals[m.getRow() - 1][m.getColumn() - 1];
    for (let r = m.getRow() - 1; r < m.getLastRow(); r++) {
      for (let c = m.getColumn() - 1; c < m.getLastColumn(); c++) {
        colVals[r][c] = topVal;
      }
    }
  });

  let bestCol = -1;
  let bestColHits = 0;

  for (let c = 0; c < checkCols; c++) {
    let hits = 0;
    for (let r = 1; r < lastRow; r++) {
      if (parseSheetDayValue_(colVals[r][c], year, month) !== null) {
        hits++;
      }
    }
    if (hits > bestColHits) {
      bestColHits = hits;
      bestCol = c;
    }
  }

  if (bestCol >= 0 && bestColHits >= 1) {
    const rawRowsByDay = {};
    for (let r = 1; r < lastRow; r++) {
      const dayNum = parseSheetDayValue_(colVals[r][bestCol], year, month);
      if (dayNum !== null) {
        if (!rawRowsByDay[dayNum]) rawRowsByDay[dayNum] = [];
        rawRowsByDay[dayNum].push(r + 1); // 1-based row
      }
    }

    const dayMap = {};
    Object.keys(rawRowsByDay).forEach(function(k) {
      const rows = rawRowsByDay[k];
      const blocks = [];
      let start = rows[0];
      let prev = rows[0];
      for (let i = 1; i < rows.length; i++) {
        if (rows[i] === prev + 1) {
          prev = rows[i];
        } else {
          blocks.push({ startRow: start, numRows: prev - start + 1 });
          start = rows[i];
          prev = rows[i];
        }
      }
      blocks.push({ startRow: start, numRows: prev - start + 1 });
      dayMap[Number(k)] = blocks;
    });

    return { type: 'VERTICAL', dayMap: dayMap };
  }

  return null;
}

function parseSheetDayValue_(val, year, month) {
  if (val === '' || val === null || val === undefined) return null;
  if (val instanceof Date && !isNaN(val.getTime())) {
    if (year && val.getFullYear() !== Number(year)) return null;
    if (month && (val.getMonth() + 1) !== Number(month)) return null;
    return val.getDate();
  }
  if (typeof val === 'number' && Number.isFinite(val)) {
    if (Math.floor(val) === val && val >= 1 && val <= 31) return val;
    return null;
  }
  const s = String(val).trim().toUpperCase();
  const m = s.match(/^(?:TGL\.?\s*|TANGGAL\s*)?(\d{1,2})$/);
  if (m) {
    const n = parseInt(m[1], 10);
    if (n >= 1 && n <= 31) return n;
  }
  return null;
}

function columnToLetter_(column) {
  let temp = '';
  let letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

/**
- ============================================================================
- 2. FOLDER, BULAN & FILE (TAHUN > BULAN > FILE STORE)
- ============================================================================
 */
function getAvailableYears_() {
  const set = {};
  [AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID,AUTO_FINDING_CFG.FINDING_ROOT_ID].forEach(function(id) {
    const it = DriveApp.getFolderById(id).getFolders();
    while (it.hasNext()) { const name = it.next().getName().trim(); if (/^20\d{2}$/.test(name)) set[name] = true; }
  });
  return Object.keys(set).sort();
}

function monthLabel_(month) { return MONTHS[Number(month)-1].name; }
function normalizeFolderName_(name) { return normalizeKey_(name).replace(/\s+/g,''); }

function monthTextMatches_(text, month) {
  const m = MONTHS[month-1];
  const tokens = normalizeKey_(text).split(' ').filter(Boolean);
  const aliases = m.aliases.map(normalizeKey_);
  const two = ('0'+month).slice(-2);
  return tokens.some(function(t) {
    if (t === String(month) || t === two) return true;
    return aliases.some(function(a) {
      return t === a || (a.length >= 4 && t.indexOf(a) === 0);
    });
  });
}
function folderMatchesMonth_(folderName, month) { return monthTextMatches_(folderName, month); }

function findChildFolderByName_(parent, name) {
  const it = parent.getFolders(); const target = normalizeFolderName_(name);
  while (it.hasNext()) { const f = it.next(); if (normalizeFolderName_(f.getName()) === target) return f; }
  return null;
}

function findMonthFolders_(rootId, year, month) {
  const out = [];
  const root = DriveApp.getFolderById(rootId);
  const yearFolder = findChildFolderByName_(root, year);
  if (!yearFolder) return out;
  const it = yearFolder.getFolders();
  while (it.hasNext()) { const f = it.next(); if (folderMatchesMonth_(f.getName(), month)) out.push(f); }
  return out;
}

function collectFilesDeep_(folder, depth, files, seen, others, folderNames) {
  const fit = folder.getFiles();
  while (fit.hasNext()) {
    const f = fit.next(); const id = f.getId();
    if (seen[id]) continue; seen[id] = true;
    const mt = f.getMimeType();
    const isSheet = mt===MimeType.GOOGLE_SHEETS || mt===MimeType.MICROSOFT_EXCEL ||
      mt==='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || mt==='application/vnd.ms-excel';
    if (isSheet) files.push(f);
    else others.push(f.getName() + ' [' + mt.replace('application/vnd.google-apps.','gdrive:') + ']');
  }
  if (depth <= 0) return;
  const dit = folder.getFolders();
  while (dit.hasNext()) {
    const sub = dit.next();
    folderNames.push(folder.getName() + '/' + sub.getName());
    collectFilesDeep_(sub, depth - 1, files, seen, others, folderNames);
  }
}

function readMonthFolders_(monthFolders) {
  const files = [], seen = {}, others = [], folderNames = [];
  monthFolders.forEach(function(mf) {
    folderNames.push(mf.getName());
    collectFilesDeep_(mf, 2, files, seen, others, folderNames);
  });
  return {files:files, skipped:others, folderNames:folderNames};
}

function getSpreadsheetFilesInFolder_(folder) {
  const out=[]; const it=folder.getFiles();
  while(it.hasNext()) { const f=it.next(); const mt=f.getMimeType();
    if(mt===MimeType.GOOGLE_SHEETS || mt===MimeType.MICROSOFT_EXCEL || mt==='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || mt==='application/vnd.ms-excel') out.push(f);
  }
  return out;
}

function getMonthAvailability_(year) {
  const out = {};
  MONTHS.forEach(function(m) { out[m.value] = {data:false, finding:false}; });

  const dataYear = findChildFolderByName_(DriveApp.getFolderById(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID), year);
  if (dataYear) {
    const names = [];
    const it = dataYear.getFolders();
    while (it.hasNext()) names.push(it.next().getName());
    MONTHS.forEach(function(m) {
      out[m.value].data = names.some(function(n){ return folderMatchesMonth_(n, m.value); });
    });
  }

  const findingYear = findChildFolderByName_(DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID), year);
  if (findingYear) {
    const fileNames = getSpreadsheetFilesInFolder_(findingYear)
      .filter(function(f){return f.getMimeType()===MimeType.GOOGLE_SHEETS;})
      .map(function(f){return f.getName().replace(/\.xlsx?$/i,'');});
    const folderNames = [];
    const it2 = findingYear.getFolders();
    while (it2.hasNext()) folderNames.push(it2.next().getName());
    MONTHS.forEach(function(m) {
      out[m.value].finding =
        fileNames.some(function(n){ return monthTextMatches_(n, m.value); }) ||
        folderNames.some(function(n){ return folderMatchesMonth_(n, m.value); });
    });
  }
  return out;
}

function findMonthlyFindingFile_(year, month) {
  const root=DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID);
  const yearFolder=findChildFolderByName_(root, year);
  if(!yearFolder) return null;

  let candidates=getSpreadsheetFilesInFolder_(yearFolder).filter(function(f){
    return monthTextMatches_(f.getName().replace(/\.xlsx?$/i,''), month);
  });
  const monthFolders=yearFolder.getFolders();
  while(monthFolders.hasNext()) {
    const monthFolder=monthFolders.next();
    if(folderMatchesMonth_(monthFolder.getName(),month)) candidates=candidates.concat(getSpreadsheetFilesInFolder_(monthFolder));
  }
  candidates=candidates.filter(function(f){return f.getMimeType()===MimeType.GOOGLE_SHEETS;});
  if(!candidates.length) return null;

  if(candidates.length>1) {
    const named=candidates.filter(function(f){return normalizeKey_(f.getName()).indexOf('FINDING')>-1;});
    if(named.length) candidates=named;
  }
  if(candidates.length>1) {
    throw new Error('Nama file Finding bulan ' + monthLabel_(month) + ' ' + year + ' ambigu. Pastikan hanya ada satu file yang namanya mencantumkan bulan tersebut.');
  }
  const f=candidates[0];
  return {id:f.getId(),name:f.getName(),mimeType:f.getMimeType(),isGoogleSheet:true};
}

function extractStoreName_(fileName, protectedTokens) {
  protectedTokens = protectedTokens || {};
  const base = String(fileName || '').replace(/\.(xlsx?|xlsm)$/i,'').trim().replace(/^\d{1,3}\s*[.)]\s*/, '');
  const tokens = base.split(/[\s\-\u2013\u2014:_]+/).filter(Boolean);

  const monthTokens = {};
  MONTHS.forEach(function(m) {
    m.aliases.forEach(function(a) { monthTokens[normalizeKey_(a)] = true; });
  });
  const wrapperWords = {DATA:1, ANALYSIS:1, ANALISIS:1, ANALISA:1, COPY:1, OF:1, SALINAN:1, DARI:1};

  const isNoise = function(t) {
    const k = normalizeKey_(t);
    if (!k) return true;
    if (protectedTokens[k]) return false;
    if (/^20\d{2}$/.test(k) || monthTokens[k] || wrapperWords[k]) return true;
    const glued = k.match(/^([A-Z]+)(20\d{2})$/);
    return !!(glued && monthTokens[glued[1]]);
  };

  while (tokens.length && isNoise(tokens[0])) tokens.shift();
  while (tokens.length && isNoise(tokens[tokens.length - 1])) tokens.pop();
  const name = tokens.join(' ').trim();
  return name || null;
}

function compactKey_(name) {
  return normalizeKey_(name).replace(/ /g, '');
}

function storeMatchKey_(name) {
  return normalizeKey_(name).split(' ').filter(Boolean).sort().join(' ');
}

function buildStoreEntries_(monthFolders, regionMap) {
  regionMap = regionMap || {};
  const handleByCompact = {}, handleByTokens = {}, protectedTokens = {};
  Object.keys(regionMap).forEach(function(n) {
    const h = {name:n, region:regionMap[n]};
    handleByCompact[compactKey_(n)] = h;
    handleByTokens[storeMatchKey_(n)] = h;
    normalizeKey_(n).split(' ').forEach(function(t) { if (t) protectedTokens[t] = true; });
  });

  const byKey = {};
  readMonthFolders_(monthFolders).files.forEach(function(f) {
    const raw = extractStoreName_(f.getName(), protectedTokens);
    if (!raw) return;
    const compact = compactKey_(raw);
    if (!compact) return;
    const h = handleByCompact[compact] || handleByTokens[storeMatchKey_(raw)] || null;
    const key = h ? 'H:' + h.name : 'F:' + compact;
    const isGs = (f.getMimeType() === MimeType.GOOGLE_SHEETS);
    if (byKey[key] && (byKey[key].info.isGoogleSheet || !isGs)) return;
    byKey[key] = {
      h:h, label:raw.toUpperCase(),
      info:{id:f.getId(), name:f.getName(), mimeType:f.getMimeType(), isGoogleSheet:isGs}
    };
  });

  const claimed = {};
  const entries = Object.keys(byKey).map(function(k) {
    const e = byKey[k]; const h = e.h;
    if (h) claimed[h.name] = true;
    return {name: h ? h.name : e.label, region: h ? h.region : '', matched: !!h,
      fileName: e.info.name, info: e.info};
  }).sort(function(a, b) { return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0); });

  const unmatchedHandle = Object.keys(regionMap).filter(function(n) { return !claimed[n]; }).sort();
  return {entries: entries, unmatchedHandle: unmatchedHandle};
}

function describeMonthFolders_(monthFolders) {
  const r = readMonthFolders_(monthFolders);
  return {folderNames:r.folderNames, skipped:r.skipped};
}

function openStoreSpreadsheet_(fileInfo) {
  if(fileInfo.isGoogleSheet) return {ss:SpreadsheetApp.openById(fileInfo.id),tempId:null};
  if(typeof Drive!=='undefined' && Drive.Files) {
    try { const temp=Drive.Files.copy({title:'[TEMP] '+fileInfo.name,mimeType:MimeType.GOOGLE_SHEETS},fileInfo.id);
      return {ss:SpreadsheetApp.openById(temp.id),tempId:temp.id};
    } catch(e) { return null; }
  }
  return null;
}

/**
- ============================================================================
- 3. RULE ENGINE (SAMA UNTUK AUTO RECAP & AUTO FINDING)
- ============================================================================
 */
function collectStoreFindings_(storeSs, storeName, startDay, endDay, targetMode) {
  const findings = [];
  const newArrivals = [];

  const checkPen = (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'PENYUSUTAN');
  const checkVar = (targetMode === 'ALL' || targetMode === 'BOTH' || targetMode === 'VARIANCE');
  const checkKit = (targetMode === 'ALL' || targetMode === 'KITCHEN');

  if (checkPen) {
    const shPen = findSheetFlexible_(storeSs, "Penyusutan");
    if (shPen && shPen.getLastRow() >= 4) {
      const penRange = shPen.getDataRange();
      const penData = penRange.getValues();
      const penDisplay = penRange.getDisplayValues();
      let penCategory = "BUAH POTONG";

      for (let r = 0; r < penData.length; r++) {
        if (rowHasAdjustByCC_(penData[r])) continue;

        const colA = normalizeKey_(penData[r][0]);
        const rawItem = String(penData[r][1] || "").trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (colA === "SKU" || itemUpper === "BUAH POTONG" || itemUpper === "BUAH PERAS" || itemUpper === "TOTAL") {
          if (itemUpper === "BUAH POTONG" || itemUpper === "BUAH PERAS") {
            penCategory = itemUpper;
          }
          continue;
        }

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const actCol  = 5 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const pctCol  = 7 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= penData[r].length) break;

          const sys  = toNumberOrNull_(penData[r][sysCol]);
          const act  = toNumberOrNull_(penData[r][actCol]);
          const qty  = toNumberOrNull_(penData[r][qtyCol]);
          const pct  = toPercentPointsOrNull_(penDisplay[r][pctCol], penData[r][pctCol]);
          const lamp = String(penData[r][lampCol] || "").trim();

          if (lamp.indexOf("\u26AA") > -1) continue;
          if (qty === null) continue;

          const isLampRed = lamp.indexOf("🔴") > -1;

          if (isLampRed && qty === 0 && (pct === 0 || pct === null)) {
            if ((sys !== null && sys !== 0) || (act !== null && act !== 0)) {
              newArrivals.push(storeName + " | Tgl " + d + " : " + rawItem + " (Utuh)");
            }
            continue;
          }

          if (isLampRed && pct !== null && Math.round(Math.abs(pct) * 100) / 100 === 100) continue;
          if (isLampRed && pct === 0) continue;

          const isPlusAnomaly   = (qty > 0);
          const isRedPctAnomaly = (isLampRed && pct !== null && Math.abs(pct) > 6);

          if (isPlusAnomaly || isRedPctAnomaly) {
            findings.push({
              dataDate: d,
              klasifikasi: "ANOMALI DATA",
              findingSheet: "PENYUSUTAN",
              rawItem: rawItem,
              category: penCategory,
              status: "On Progress"
            });
          }
        }
      }
    }
  }

  if (checkVar) {
    const shVar = findSheetFlexible_(storeSs, "Variance - Usage");
    if (shVar && shVar.getLastRow() >= 4) {
      const varData = shVar.getDataRange().getValues();
      let currentCategory = "";
      const knownCategories = [
        "BUAH POTONG",
        "BUAH FROZEN",
        "BUAH PERAS",
        "CEMILAN",
        "NEW PRODUCT DEVELOPMENT"
      ];

      for (let r = 0; r < varData.length; r++) {
        const sku = normalizeKey_(varData[r][0]);
        const rawItem = String(varData[r][1] || "").trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (sku === "SKU" || knownCategories.indexOf(itemUpper) > -1 || itemUpper === "TOTAL") {
          if (knownCategories.indexOf(itemUpper) > -1) {
            currentCategory = itemUpper;
          }
          continue;
        }
        if (!currentCategory || rowHasAdjustByCC_(varData[r])) continue;

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= varData[r].length) break;

          const sys  = toNumberOrNull_(varData[r][sysCol]);
          const qty  = toNumberOrNull_(varData[r][qtyCol]);
          const lamp = String(varData[r][lampCol] || "").trim();

          if (lamp.indexOf("\u26AA") > -1) continue;
          if (qty === null) continue;
          if (sys === 0) continue;

          if (isVarianceAnomaly_(currentCategory, itemUpper, qty, lamp)) {
            findings.push({
              dataDate: d,
              klasifikasi: "DATA VARIANCE ±",
              findingSheet: "ANALYSIS - USAGE",
              rawItem: rawItem,
              category: currentCategory,
              status: "On Progress"
            });
          }
        }
      }
    }
  }

  if (checkKit) {
    const shKit = findSheetFlexible_(storeSs, "Kitchen Supplies - SO");
    if (shKit && shKit.getLastRow() >= 5) {
      const kitData = shKit.getDataRange().getValues();

      for (let r = 0; r < kitData.length; r++) {
        if (rowHasAdjustByCC_(kitData[r])) continue;

        const colA = normalizeKey_(kitData[r][0]);
        const rawItem = String(kitData[r][1] || "").trim();
        const uom = String(kitData[r][2] || "").trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (colA === "SKU" || itemUpper === "KITCHEN SUPPLIES" || itemUpper === "TOTAL") {
          continue;
        }

        for (let d = startDay; d <= endDay; d++) {
          const usageCol = 8 + (d - 1) * 3;
          if (usageCol >= kitData[r].length) break;

          const usage = toNumberOrNull_(kitData[r][usageCol]);
          if (usage === null) continue;

          if (usage < 0) {
            findings.push({
              dataDate: d,
              klasifikasi: "Kesalahan Penginputan",
              findingSheet: "Kitchen Supplies - SO",
              rawItem: rawItem,
              uom: uom,
              category: "KITCHEN SUPPLIES",
              status: "On Progress"
            });
          }
        }
      }
    }
  }

  return { findings: findings, newArrivals: newArrivals };
}

function isVarianceAnomaly_(category, itemUpper, qty, lamp) {
  const absQty = Math.abs(qty);
  const isLampRed = lamp.indexOf("🔴") > -1;

  switch (category) {
    case "BUAH POTONG":
    case "BUAH FROZEN":
      if (absQty > 2) return true;
      if (absQty >= 1 && isLampRed) return true;
      return false;

    case "BUAH PERAS":
      if (absQty > 0.5) return true;
      if (absQty >= 0.5 && isLampRed) return true;
      return false;

    case "CEMILAN":
      if (itemUpper === "SINGKONG") return absQty >= 87.5;
      if (itemUpper === "KENTANG GORENG") return absQty >= 200;
      return (qty !== 0) && isLampRed;

    case "NEW PRODUCT DEVELOPMENT":
      if (itemUpper === "KURMA") return (absQty >= 50) || isLampRed;
      if (itemUpper === "AIR KELAPA") return (absQty >= 200) || isLampRed;
      if (itemUpper === "DAGING KELAPA") return (absQty >= 0.1) || isLampRed;
      if (itemUpper === "BAKMIE" || itemUpper === "BAKSO" || itemUpper === "TAHU WALIK") {
        return (qty !== 0) && isLampRed;
      }
      return false;

    default:
      return false;
  }
}

/**
- ============================================================================
- 4. PEMETAAN ITEM SESUAI DATA VALIDATION KOLOM G MASTER FINDING
- ============================================================================
 */
function getItemDropdownLookup_(sheet, col) {
  col = col || 7;
  const info = { strict: false, exactMap: {}, list: [] };
  if (!sheet) return info;

  const checkRows = [2, 10, Math.max(2, findLastFilledDataRow_(sheet))];
  let rule = null;

  for (let i = 0; i < checkRows.length; i++) {
    if (checkRows[i] <= sheet.getMaxRows()) {
      const r = sheet.getRange(checkRows[i], col).getDataValidation();
      if (r && r.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
        rule = r;
        break;
      }
    }
  }

  if (!rule) return info;

  const criteriaVals = rule.getCriteriaValues();
  const allowedList = (criteriaVals && Array.isArray(criteriaVals[0])) ? criteriaVals[0] : [];
  info.strict = !rule.getAllowInvalid();

  allowedList.forEach(function(val) {
    const clean = String(val || "").trim();
    if (!clean) return;
    info.list.push(clean);
    info.exactMap[normalizeKey_(clean)] = clean;
  });

  return info;
}

function resolveColumnValue_(value, dropdownInfo) {
  if (!dropdownInfo || !dropdownInfo.list.length) return value;
  const exact = dropdownInfo.exactMap[normalizeKey_(value)];
  if (exact) return exact;
  return dropdownInfo.strict ? null : value;
}

function resolveDropdownItem_(rawItem, findingSheet, category, dropdownInfo, uom) {
  const cleanRaw = String(rawItem || "").trim();
  if (!cleanRaw) return "";

  const cleanUom = String(uom || "").trim();
  const itemUpper = normalizeKey_(cleanRaw);
  const sheetNorm = normalizeKey_(findingSheet);
  const isGramCemilan = (category === "CEMILAN" && (itemUpper === "SINGKONG" || itemUpper === "KENTANG GORENG"));
  const candidates = [];

  if (sheetNorm === "KITCHEN SUPPLIES SO") {
    candidates.push(cleanRaw);
    if (cleanUom) {
      candidates.push(cleanRaw + " (" + cleanUom + ")");
    }
  } else if (findingSheet === "PENYUSUTAN") {
    candidates.push(cleanRaw + " (Utuh)");
    candidates.push(cleanRaw);
    candidates.push(cleanRaw + " (Potong)");
  } else if (findingSheet === "ANALYSIS - USAGE") {
    if (itemUpper === "PISANG") {
      candidates.push(cleanRaw + " (Utuh)");
      candidates.push(cleanRaw + " (Potong)");
      candidates.push(cleanRaw);
    } else if (category === "BUAH POTONG" || category === "BUAH FROZEN") {
      candidates.push(cleanRaw + " (Potong)");
      candidates.push(cleanRaw);
    } else if (category === "BUAH PERAS") {
      candidates.push(cleanRaw + " (Air)");
      candidates.push(cleanRaw + " Potong");
      candidates.push(cleanRaw + " (Utuh)");
      candidates.push(cleanRaw);
    } else if (category === "CEMILAN") {
      if (isGramCemilan) {
        candidates.push(cleanRaw + " (Gram)");
        candidates.push(cleanRaw);
      } else {
        candidates.push(cleanRaw + " (Pcs)");
        candidates.push(cleanRaw);
      }
    } else if (category === "NEW PRODUCT DEVELOPMENT") {
      if (itemUpper === "BAKMIE" || itemUpper === "BAKSO" || itemUpper === "TAHU WALIK") {
        candidates.push(cleanRaw + " (Pcs)");
        candidates.push(cleanRaw);
      } else if (itemUpper === "DAGING KELAPA") {
        candidates.push(cleanRaw + " (Kg)");
        candidates.push(cleanRaw);
      } else if (itemUpper === "KURMA") {
        candidates.push(cleanRaw + " (Gram)");
        candidates.push(cleanRaw);
      } else {
        candidates.push(cleanRaw);
        candidates.push(cleanRaw + " (Pack)");
        candidates.push(cleanRaw + " (Pcs)");
        candidates.push(cleanRaw + " (Gram)");
        candidates.push(cleanRaw + " (Ml)");
        candidates.push(cleanRaw + " (Kg)");
        candidates.push(cleanRaw + " (Potong)");
      }
    } else {
      candidates.push(cleanRaw);
      candidates.push(cleanRaw + " (Pcs)");
      candidates.push(cleanRaw + " (Gram)");
      candidates.push(cleanRaw + " (Kg)");
      candidates.push(cleanRaw + " (Ml)");
      candidates.push(cleanRaw + " (Potong)");
      candidates.push(cleanRaw + " (Utuh)");
    }
  } else {
    candidates.push(cleanRaw);
  }

  if (!dropdownInfo || dropdownInfo.list.length === 0) {
    return candidates[0];
  }

  for (let i = 0; i < candidates.length; i++) {
    const key = normalizeKey_(candidates[i]);
    if (dropdownInfo.exactMap[key]) {
      return dropdownInfo.exactMap[key];
    }
  }

  const baseKey = normalizeKey_(cleanRaw);
  let preferredSuffix = sheetNorm === "KITCHEN SUPPLIES SO" ? "" : "POTONG";
  if (findingSheet === "PENYUSUTAN" || itemUpper === "PISANG") {
    preferredSuffix = "UTUH";
  } else if (category === "CEMILAN") {
    preferredSuffix = isGramCemilan ? "GRAM" : "PCS";
  } else if (category === "NEW PRODUCT DEVELOPMENT") {
    if (itemUpper === "BAKMIE" || itemUpper === "BAKSO" || itemUpper === "TAHU WALIK") {
      preferredSuffix = "PCS";
    } else if (itemUpper === "DAGING KELAPA") {
      preferredSuffix = "KG";
    } else if (itemUpper === "KURMA") {
      preferredSuffix = "GRAM";
    }
  }

  const partialMatches = dropdownInfo.list.filter(function(opt) {
    const optKey = normalizeKey_(opt);
    return optKey === baseKey || optKey.indexOf(baseKey + " ") === 0;
  });

  if (partialMatches.length > 0) {
    if (preferredSuffix) {
      for (let j = 0; j < partialMatches.length; j++) {
        if (normalizeKey_(partialMatches[j]).indexOf(preferredSuffix) > -1) {
          return partialMatches[j];
        }
      }
    }
    return partialMatches[0];
  }

  return dropdownInfo.strict ? "" : candidates[0];
}

/**
- ============================================================================
- 5. HELPER FUNCTIONS (FILE .XLSX & PENULISAN BARIS AKTUAL)
- ============================================================================
 */
function findSheetFlexible_(spreadsheet, targetName) {
  const sheets = spreadsheet.getSheets();
  const targetNorm = normalizeKey_(targetName);

  for (let i = 0; i < sheets.length; i++) {
    if (normalizeKey_(sheets[i].getName()) === targetNorm) {
      return sheets[i];
    }
  }
  for (let i = 0; i < sheets.length; i++) {
    if (normalizeKey_(sheets[i].getName()).indexOf(targetNorm) > -1) {
      return sheets[i];
    }
  }
  return null;
}

function cleanupOrphanBlankItemRows_(sheet) {
  if (!sheet) return;
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return;

  const vals = sheet.getRange(1, 1, maxRow, 10).getValues();
  for (let r = vals.length - 1; r >= 1; r--) {
    const hasMeta = String(vals[r][0] || "").trim() !== "" || String(vals[r][3] || "").trim() !== "";
    const hasItem = String(vals[r][6] || "").trim() !== "";
    if (!hasMeta && !hasItem) continue;
    if (hasMeta && !hasItem) {
      sheet.getRange(r + 1, 1, 1, 10).clearContent();
    } else {
      break;
    }
  }
}

function findLastFilledDataRow_(sheet) {
  if (!sheet) return 1;
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return 1;

  const vals = sheet.getRange(1, 1, maxRow, 7).getValues();
  for (let r = vals.length - 1; r >= 1; r--) {
    const hasItem = String(vals[r][6] || "").trim() !== "";
    if (hasItem) {
      return r + 1;
    }
  }
  return 1;
}

function sortRowsByDate_(rows, storeOrder) {
  storeOrder = storeOrder || [];
  const rank = {};
  storeOrder.forEach(function(s, i) { rank[String(s)] = i; });
  const storeRank = function(r) {
    const k = String(r[3]);
    return Object.prototype.hasOwnProperty.call(rank, k) ? rank[k] : storeOrder.length;
  };
  const groupRank = function(r) {
    const s = normalizeKey_(r[5]);
    if (s === 'ANALYSIS USAGE') return 0;
    if (s === 'PENYUSUTAN') return 1;
    return 2;
  };
  return rows.map(function(r, i) { return {r:r, i:i}; })
    .sort(function(a, b) {
      const ra = storeRank(a.r), rb = storeRank(b.r);
      if (ra !== rb) return ra - rb;
      const sa = String(a.r[3]), sb = String(b.r[3]);
      if (sa !== sb) return sa < sb ? -1 : 1;
      const ga = groupRank(a.r), gb = groupRank(b.r);
      if (ga !== gb) return ga - gb;
      const da = Number(a.r[0]), db = Number(b.r[0]);
      if (da !== db) return da - db;
      return a.i - b.i;
    })
    .map(function(x) { return x.r; });
}

function appendRowsAfterLastData_(sheet, rows) {
  if (!sheet || rows.length === 0) return;
  const validRows = rows.filter(function(r) {
    return String(r[6] || "").trim() !== "";
  });
  if (validRows.length === 0) return;

  const lastDataRow = findLastFilledDataRow_(sheet);
  const startRow = lastDataRow + 1;

  if (startRow + validRows.length - 1 > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), (startRow + validRows.length - 1) - sheet.getMaxRows());
  }

  sheet.getRange(startRow, 1, validRows.length, validRows[0].length).setValues(validRows);
}

function getExistingFindingKeys_(sheet) {
  const keys = {};
  const lastDataRow = findLastFilledDataRow_(sheet);
  if (lastDataRow < 2) return keys;

  const data = sheet.getRange(2, 1, lastDataRow - 1, 7).getValues();
  data.forEach(function(r) {
    const item = String(r[6] || "").trim();
    if (!item) return;
    const dStr = (r[0] instanceof Date && !isNaN(r[0])) ? String(r[0].getDate()) : String(r[0] || "").trim();
    const k = [
      dStr,
      String(r[3] || "").trim().toUpperCase(),
      normalizeKey_(r[5]),
      normalizeKey_(r[4]),
      normalizeKey_(item)
    ].join("|");
    keys[k] = true;
  });
  return keys;
}

function buildStoreRegionMap_(masterSs) {
  const sheet = masterSs.getSheetByName("STORE HANDLE");
  if (!sheet) throw new Error("Sheet 'STORE HANDLE' tidak ditemukan di file Master Finding.");

  const data = sheet.getDataRange().getValues();
  let colR1 = 1;
  let colR2 = 2;

  for (let c = 0; c < Math.min(3, data.length); c++) {
    for (let col = 0; col < data[c].length; col++) {
      const h = String(data[c][col] || "").trim().toUpperCase();
      if (h === "REGION 1") colR1 = col;
      if (h === "REGION 2") colR2 = col;
    }
  }

  const map = {};
  for (let r = 1; r < data.length; r++) {
    const reg1 = String(data[r][colR1] || "").trim().toUpperCase();
    const reg2 = String(data[r][colR2] || "").trim().toUpperCase();
    if (reg1 && reg1 !== "REGION 1") map[reg1] = "REGION 1";
    if (reg2 && reg2 !== "REGION 2") map[reg2] = "REGION 2";
  }
  return map;
}

function rowHasAdjustByCC_(row) {
  return row.join(" ").toUpperCase().indexOf("ADJUST BY CC") > -1;
}

function toNumberOrNull_(val) {
  if (val === "" || val === null || val === undefined) return null;
  if (typeof val === "number") return Number.isFinite(val) ? val : null;
  const cleaned = String(val).replace(/[\u00A0\s]/g, "").replace(",", ".");
  if (!cleaned) return null;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : null;
}

function toPercentPointsOrNull_(display, raw) {
  const s = String(display === undefined || display === null ? "" : display).trim();
  if (s) {
    const n = toNumberOrNull_(s.replace(/%/g, ""));
    if (n !== null) return n;
  }
  return toNumberOrNull_(raw);
}

function normalizeKey_(s) {
  return String(s || "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
}

// --- SOURCE: ARFI/QuickAdjust.gs ---
/**
 * ============================================================================
 * 1D. QUICK ADJUST - INPUT TEMUAN ADJUST + SCREENSHOT (CTRL+V) KE MASTER FINDING
 * Terintegrasi langsung dengan folder root & helper ARFI di Code.gs
 * ============================================================================
 */
const QUICK_ADJUST_CFG = {
  // Opsional: Isi Client ID Imgur jika ingin link Evidence berformat https://i.imgur.com/...
  // Jika dikosongkan (""), screenshot otomatis disimpan ke folder Google Drive & dibuatkan link.
  IMGUR_CLIENT_ID: '',
  DRIVE_FOLDER_NAME: 'Evidence Finding CC'
};

/**
 * Mengambil daftar dropdown (Klasifikasi, Finding Sheet, Item, Status, Follow Up)
 * langsung dari Data Validation Master Finding bulan terpilih.
 */
function getQuickAdjustDropdowns(year, month) {
  const out = {
    klasifikasiList: [
      '-',
      'Tidak Ada Evidence Pendukung',
      'Kurang Input',
      'Qty Tidak Sesuai',
      'Kesalahan Penginputan',
      'System Minus',
      'Data Variance ±',
      'Tidak Input Data',
      'Penginputan Data Tidak Komprehensif',
      'Kesalahan Penginputan UOM',
      'Tidak Input Hasil',
      'Evidence Tidak Sesuai'
    ],
    findingSheetList: [
      '-',
      'Daily SO',
      'IN',
      'Penyusutan',
      'Process - Management',
      'Waste- Management',
      'Kitchen Supplies - SO',
      'Analysis - Usage',
      'TITO',
      'Cost Drivers'
    ],
    itemList: [],
    statusList: ['Clear', 'On Progress', 'Not Clear'],
    followUpList: [
      '-',
      'On Time',
      'No Follow Up',
      'Over Due',
      'Adjusment',
      'Need Confirm',
      'Follow Up'
    ]
  };

  try {
    const findingInfo = findMonthlyFindingFile_(String(year), Number(month));
    if (!findingInfo) return out;

    const masterSs = SpreadsheetApp.openById(findingInfo.id);
    const refSheet = masterSs.getSheetByName('REGION 2') || masterSs.getSheetByName('REGION 1');
    if (!refSheet) return out;

    const readColValidation = function(colIdx) {
      const lastDataRow = findLastFilledDataRow_(refSheet);
      const probeRows = [
        Math.min(lastDataRow + 1, refSheet.getMaxRows()),
        Math.max(2, lastDataRow),
        10,
        2
      ];
      for (let i = 0; i < probeRows.length; i++) {
        const r = probeRows[i];
        if (r >= 2 && r <= refSheet.getMaxRows()) {
          const rule = refSheet.getRange(r, colIdx).getDataValidation();
          const vals = getRuleValues_(rule);
          if (vals && vals.length) return vals;
        }
      }
      const fallback = getItemDropdownLookup_(refSheet, colIdx);
      return (fallback && fallback.list) ? fallback.list : [];
    };

    const kList = readColValidation(5); // Kolom E: KLASIFIKASI
    const fList = readColValidation(6); // Kolom F: FINDING SHEET
    const iList = readColValidation(7); // Kolom G: ITEM
    const sList = readColValidation(8); // Kolom H: STATUS
    const uList = readColValidation(9); // Kolom I: FOLLOW UP

    if (kList.length) out.klasifikasiList = kList;
    if (fList.length) out.findingSheetList = fList;
    if (iList.length) out.itemList = iList;
    if (sList.length) out.statusList = sList;
    if (uList.length) out.followUpList = uList;
  } catch (e) {
    // Gunakan daftar default jika file bulan terpilih belum tersedia
  }

  return out;
}

/**
 * Dipanggil dari Tab 5 (Quick Adjust) di FindingSidebar.html
 */
function runQuickAdjustFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const store = String(payload.store || '').trim().toUpperCase();
  const dataDate = parseInt(payload.dataDate, 10);
  const dateConfirm = payload.dateConfirm ? parseInt(payload.dateConfirm, 10) : new Date().getDate();
  const klasifikasiRaw = String(payload.klasifikasi || '').trim();
  const findingSheetRaw = String(payload.findingSheet || '').trim();
  const itemRaw = String(payload.item || '').trim();
  const statusRaw = String(payload.status || 'Clear').trim();
  const followUpRaw = String(payload.followUp || 'Adjusment').trim();
  const targetSheetOpt = String(payload.targetSheet || 'AUTO').trim().toUpperCase();
  const imageBase64 = String(payload.imageBase64 || '').trim();
  const autoMarkStoreSheet = Boolean(payload.autoMarkStoreSheet);

  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!store) throw new Error('Nama Store wajib dipilih.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(dataDate) || dataDate < 1 || dataDate > daysInMonth) {
    throw new Error('Data Date harus antara 1 s.d. ' + daysInMonth + '.');
  }
  if (!klasifikasiRaw) throw new Error('Klasifikasi wajib dipilih.');
  if (!findingSheetRaw) throw new Error('Finding Sheet wajib diisi.');
  if (!itemRaw) throw new Error('Nama Item wajib diisi.');

  const findingInfo = findMonthlyFindingFile_(year, month);
  if (!findingInfo) {
    throw new Error('File Finding ' + monthLabel_(month) + ' ' + year + ' belum ditemukan di folder Finding.');
  }

  const masterSs = SpreadsheetApp.openById(findingInfo.id);
  const regionMap = buildStoreRegionMap_(masterSs);
  const targetRegion = (targetSheetOpt === 'REGION 1' || targetSheetOpt === 'REGION 2')
    ? targetSheetOpt
    : regionMap[store];

  if (!targetRegion) {
    throw new Error('Store "' + store + '" belum terdaftar di STORE HANDLE. Pilih sheet tujuan REGION 1 atau REGION 2 secara manual.');
  }

  const targetSheet = masterSs.getSheetByName(targetRegion);
  if (!targetSheet) {
    throw new Error('Sheet "' + targetRegion + '" tidak ditemukan di file Finding.');
  }

  // 1. Upload screenshot dari clipboard (jika ditempel) menjadi link Evidence
  let evidenceUrl = '';
  if (imageBase64) {
    const safeItem = itemRaw.replace(/[^a-zA-Z0-9]+/g, '_');
    const fileName = 'Adjust_' + store + '_' + safeItem + '_Tgl' + dataDate + '.png';
    evidenceUrl = uploadQuickAdjustEvidence_(imageBase64, fileName);
  }

  // 2. Cocokkan nilai dengan Data Validation di Master Finding agar tidak muncul tanda merah invalid
  const colE = getItemDropdownLookup_(targetSheet, 5);
  const colF = getItemDropdownLookup_(targetSheet, 6);
  const colG = getItemDropdownLookup_(targetSheet, 7);
  const colH = getItemDropdownLookup_(targetSheet, 8);
  const colI = getItemDropdownLookup_(targetSheet, 9);

  const finalKlasifikasi = resolveColumnValue_(klasifikasiRaw, colE) || klasifikasiRaw;
  const finalFindingSheet = resolveColumnValue_(findingSheetRaw, colF) || findingSheetRaw;
  const finalItem = resolveDropdownItem_(itemRaw, finalFindingSheet, '', colG, '') || itemRaw;
  const finalStatus = resolveColumnValue_(statusRaw, colH) || statusRaw;
  const finalFollowUp = resolveColumnValue_(followUpRaw, colI) || followUpRaw;

  // Due Date dikosongkan untuk temuan yang langsung Adjusment / Clear
  const isDirectAdjust = finalFollowUp.toLowerCase().indexOf('adjus') > -1 || finalStatus.toUpperCase() === 'CLEAR';
  const dueDate = isDirectAdjust ? '' : Math.min(dateConfirm + AUTO_FINDING_CFG.DUE_DATE_OFFSET_DAYS, daysInMonth);

  // 3. Tulis ke baris kosong berikutnya setelah item terakhir di REGION 1 / REGION 2
  cleanupOrphanBlankItemRows_(targetSheet);
  const lastDataRow = findLastFilledDataRow_(targetSheet);
  const insertRow = lastDataRow + 1;

  if (insertRow > targetSheet.getMaxRows()) {
    targetSheet.insertRowsAfter(targetSheet.getMaxRows(), 1);
  }

  const rowValues = [[
    dataDate,           // A: DATA DATE
    dateConfirm,        // B: DATE CONFIRM
    dueDate,            // C: DUE DATE
    store,              // D: STORE
    finalKlasifikasi,   // E: KLASIFIKASI
    finalFindingSheet,  // F: FINDING SHEET
    finalItem,          // G: ITEM
    finalStatus,        // H: STATUS
    finalFollowUp,      // I: FOLLOW UP
    evidenceUrl         // J: EVIDENCE
  ]];

  const writeRange = targetSheet.getRange(insertRow, 1, 1, 10);
  writeRange.setValues(rowValues);

  // Salin format & dropdown dari baris data di atasnya agar tampilan seragam
  if (lastDataRow >= 2) {
    const templateRange = targetSheet.getRange(lastDataRow, 1, 1, 10);
    templateRange.copyTo(writeRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    templateRange.copyTo(writeRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  }

  // 4. Opsional: Otomatis tandai ADJUST BY CC (#ff9900) di file Data Analysis Store
  let storeMarkNote = '';
  if (autoMarkStoreSheet) {
    storeMarkNote = tryMarkAdjustByCcInStore_(year, month, store, finalFindingSheet, dataDate, itemRaw);
  }

  SpreadsheetApp.flush();

  return {
    findingFileId: findingInfo.id,
    findingFileName: findingInfo.name,
    region: targetRegion,
    row: insertRow,
    store: store,
    item: finalItem,
    evidenceUrl: evidenceUrl,
    storeMarkNote: storeMarkNote
  };
}

/**
 * Mengunggah gambar Base64 (hasil Ctrl+V) ke Imgur (jika Client ID diisi) atau Google Drive
 */
function uploadQuickAdjustEvidence_(base64DataUrl, fileName) {
  const parts = base64DataUrl.split(',');
  const mimeMatch = parts[0].match(/:(.*?);/);
  const mimeType = mimeMatch ? mimeMatch[1] : 'image/png';
  const rawBase64 = parts.length > 1 ? parts[1] : parts[0];

  if (QUICK_ADJUST_CFG.IMGUR_CLIENT_ID) {
    const resp = UrlFetchApp.fetch('https://api.imgur.com/3/image', {
      method: 'post',
      headers: { Authorization: 'Client-ID ' + QUICK_ADJUST_CFG.IMGUR_CLIENT_ID },
      payload: { image: rawBase64, type: 'base64', name: fileName },
      muteHttpExceptions: true
    });
    const json = JSON.parse(resp.getContentText());
    if (json && json.success && json.data && json.data.link) {
      return json.data.link;
    }
  }

  const blob = Utilities.newBlob(Utilities.base64Decode(rawBase64), mimeType, fileName);
  const existing = DriveApp.getFoldersByName(QUICK_ADJUST_CFG.DRIVE_FOLDER_NAME);
  const folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(QUICK_ADJUST_CFG.DRIVE_FOLDER_NAME);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

/**
 * Mencari baris item & tanggal di file Data Analysis Store lalu menandai ADJUST BY CC (Oranye)
 */
function tryMarkAdjustByCcInStore_(year, month, storeName, findingSheet, dataDate, itemRaw) {
  try {
    const folders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
    if (!folders.length) return '';
    const built = buildStoreEntries_(folders, {});
    const entry = built.entries.find(function(e) { return e.name === storeName; });
    if (!entry || !entry.info.isGoogleSheet) return '';

    const storeSs = SpreadsheetApp.openById(entry.info.id);
    const sheetNameMap = {
      'PROCESS - MANAGEMENT': 'Process - Management',
      'ANALYSIS - USAGE': 'Variance - Usage',
      'PENYUSUTAN': 'Penyusutan',
      'IN': 'In, TITO',
      'TITO': 'In, TITO',
      'WASTE - MANAGEMENT': 'Waste - Management',
      'KITCHEN SUPPLIES - SO': 'Kitchen Supplies - SO',
      'DAILY - SO': 'Daily - SO'
    };
    const targetStoreSheetName = sheetNameMap[normalizeKey_(findingSheet)] || findingSheet;
    const sh = findSheetFlexible_(storeSs, targetStoreSheetName);
    if (!sh || sh.getLastRow() < 2) return '';

    const data = sh.getDataRange().getValues();
    const baseItemNorm = normalizeKey_(String(itemRaw).replace(/\s*\([^)]*\)/g, ''));

    // Cari kolom COLOR INDICATOR dan kolom ITEM / DATE
    let indCol = -1, itemCol = -1, dateCol = -1;
    for (let r = 0; r < Math.min(4, data.length); r++) {
      for (let c = 0; c < data[r].length; c++) {
        const h = normalizeKey_(data[r][c]);
        if (h.indexOf('INDICATOR') > -1) indCol = c;
        if (itemCol === -1 && h === 'ITEM') itemCol = c;
        if (dateCol === -1 && h === 'DATE') dateCol = c;
      }
    }
    if (indCol === -1 || itemCol === -1) return '';

    for (let r = 1; r < data.length; r++) {
      const rowItemNorm = normalizeKey_(String(data[r][itemCol] || '').replace(/\s*\([^)]*\)/g, ''));
      if (!rowItemNorm || rowItemNorm !== baseItemNorm) continue;

      if (dateCol > -1) {
        const dVal = data[r][dateCol];
        const rowDay = (dVal instanceof Date) ? dVal.getDate() : parseInt(String(dVal || '').trim(), 10);
        if (!isNaN(rowDay) && rowDay !== dataDate) continue;
      }

      const cell = sh.getRange(r + 1, indCol + 1);
      cell.setValue('ADJUST BY CC');
      cell.setBackground('#ff9900');
      cell.setFontColor('#000000');
      cell.setFontWeight('bold');
      return 'Baris di ' + sh.getName() + ' (baris ' + (r + 1) + ') ikut ditandai ADJUST BY CC.';
    }
  } catch (e) {}
  return '';
}

  return {
    setupCheck: setupCheck,
    getAppOptions: getAppOptions,
    getQuickAdjustDropdowns: getQuickAdjustDropdowns,
    runQuickAdjustFromSidebar: runQuickAdjustFromSidebar,
    runAutoFindingFromSidebar: runAutoFindingFromSidebar,
    runAutoHighlightFromSidebar: runAutoHighlightFromSidebar,
    runAutoUpdateStatusFromSidebar: runAutoUpdateStatusFromSidebar,
    runAutoLockFromSidebar: runAutoLockFromSidebar,
    executeAutoFinding: executeAutoFinding,
    executeAutoHighlight: executeAutoHighlight,
    executeAutoUpdateStatus: executeAutoUpdateStatus,
    executeAutoLock: executeAutoLock
  };
})();

function setupCheck() {
  return ARFI_Module.setupCheck();
}

function getAppOptions(year, month) {
  return ARFI_Module.getAppOptions(year, month);
}

function getQuickAdjustDropdowns(year, month) {
  return ARFI_Module.getQuickAdjustDropdowns(year, month);
}

function runQuickAdjustFromSidebar(payload) {
  return ARFI_Module.runQuickAdjustFromSidebar(payload);
}

function runAutoFindingFromSidebar(payload) {
  return ARFI_Module.runAutoFindingFromSidebar(payload);
}

function runAutoHighlightFromSidebar(payload) {
  return ARFI_Module.runAutoHighlightFromSidebar(payload);
}

function runAutoUpdateStatusFromSidebar(payload) {
  return ARFI_Module.runAutoUpdateStatusFromSidebar(payload);
}

function runAutoLockFromSidebar(payload) {
  return ARFI_Module.runAutoLockFromSidebar(payload);
}

function executeAutoFinding(year, month, startDay, endDay, targetStores, targetMode, targetSheet) {
  return ARFI_Module.executeAutoFinding(year, month, startDay, endDay, targetStores, targetMode, targetSheet);
}

function executeAutoHighlight(year, month, startDay, endDay, targetStores, targetMode) {
  return ARFI_Module.executeAutoHighlight(year, month, startDay, endDay, targetStores, targetMode);
}

function executeAutoUpdateStatus(year, month, startDay, endDay, targetStores, targetMode) {
  return ARFI_Module.executeAutoUpdateStatus(year, month, startDay, endDay, targetStores, targetMode);
}

function executeAutoLock(year, month, startDay, endDay, targetStores, targetSheets, lockAction) {
  return ARFI_Module.executeAutoLock(year, month, startDay, endDay, targetStores, targetSheets, lockAction);
}
