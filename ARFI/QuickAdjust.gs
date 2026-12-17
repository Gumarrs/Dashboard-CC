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