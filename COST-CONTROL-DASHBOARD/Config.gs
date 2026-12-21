/**
 * ============================================================================
 * COST CONTROL DASHBOARD — GLOBAL REGISTRY & CONFIGURATION
 * ============================================================================
 * Menyimpan metadata terpusat seluruh tools tanpa mengubah ID Spreadsheet,
 * ID Folder Drive, nama sheet, maupun konstanta internal di masing-masing modul.
 */
var DASHBOARD_CONFIG = {
  appName: 'Cost Control Dashboard',
  appSubtitle: 'Jusantara · Cost Control Division',
  version: '1.0.0',
  categories: [
    { id: 'ALL', label: 'Semua' },
    { id: 'ANALISIS', label: 'Analisis' },
    { id: 'LAPORAN', label: 'Laporan' },
    { id: 'FINDING', label: 'Finding' },
    { id: 'INVENTORY', label: 'Inventory' }
  ],
  preservedIds: {
    dataAnalysisRootFolderId: '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB',
    findingRootFolderId: '1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v',
    srLogoFolderId: '1hBk4y9QBeW9YkpbPK-pogoH3AZki7Qib',
    pacPettyCashFolderId: '16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK',
    rmdSourceXlsxId: '1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5',
    rtaSpreadsheetId: '1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc',
    carWhatsAppRecipient: '6289656676683',
    edasEsbRootFolderId: '1ZemH0r-lFMJlWocXXvBABLDnGjJWB5_4',
    edasRumusRootFolderId: '1OzM5nfO5fkpwmFVnkGPV-p0486MC7fC7'
  },
  tools: [
    {
      id: 'car',
      code: 'CAR',
      name: 'Comprehensive Anomaly Review (CAR)',
      shortName: 'CAR Audit',
      category: 'ANALISIS',
      badge: 'Analisis',
      accent: '#8b5cf6',
      description: 'Analisis anomali Daily SO, In/TITO, Variance, & Penyusutan menyeluruh.',
      moduleFile: 'Modules/CAR.gs',
      sourceLabel: 'Folder Data Analysis (1d6SIwk4...)',
      entryFunctions: ['getDriveTree', 'getStores', 'checkSheetAnomaly', 'checkCriticalStore', 'cekSetup'],
      capabilities: ['Daily SO', 'In / TITO', 'Variance & Penyusutan', 'Critical Store', 'WhatsApp Report']
    },
    {
      id: 'sr',
      code: 'SR',
      name: 'Statement Report (SR)',
      shortName: 'Statement Report',
      category: 'LAPORAN',
      badge: 'Laporan',
      accent: '#10b981',
      description: 'Laporan weekly statement store terlengkap beserta lampiran PDF & Word.',
      moduleFile: 'Modules/SR.gs',
      sourceLabel: 'Data Analysis + Finding Folder',
      entryFunctions: ['getInitData', 'getMonthList', 'getAvailableStores', 'warmFindingCache', 'generateWeeklyStatement', 'getLogoDataUri', 'exportPdf'],
      capabilities: ['Statement Builder', 'Finding Tracker', 'Lampiran Kerugian', 'Export PDF & Word']
    },
    {
      id: 'arfi',
      code: 'ARFI',
      name: 'Automatically Recap Finding Identification (ARFI)',
      shortName: 'ARFI Engine',
      category: 'FINDING',
      badge: 'Finding',
      accent: '#eab308',
      description: 'Recap temuan otomatis, auto highlight, update status, lock, & Quick Adjust.',
      moduleFile: 'Modules/ARFI.gs',
      sourceLabel: 'Finding Root (1nSNdRVz...)',
      entryFunctions: ['getAppOptions', 'getQuickAdjustDropdowns', 'runQuickAdjustFromSidebar', 'runAutoFindingFromSidebar', 'runAutoHighlightFromSidebar', 'runAutoUpdateStatusFromSidebar', 'runAutoLockFromSidebar'],
      capabilities: ['Auto Recap', 'Auto Highlight', 'Update Status', 'Lock / Unlock', 'Quick Adjust']
    },
    {
      id: 'pac',
      code: 'PAC',
      name: 'Petty Cash Analytics & Control (PAC)',
      shortName: 'Petty Cash',
      category: 'LAPORAN',
      badge: 'Laporan',
      accent: '#f59e0b',
      description: 'Kontrol pengeluaran petty cash multi-bulan per store lebih mudah.',
      moduleFile: 'Modules/PAC.gs',
      sourceLabel: 'Folder Petty Cash (16K8_7r8...)',
      entryFunctions: ['getStoreList', 'analyzeStoreExpenses'],
      capabilities: ['Multi-Month Audit', 'Peak Expense', 'Similarity Grouping', 'Filter Tanggal & Item']
    },
    {
      id: 'rta',
      code: 'RTA',
      name: 'Return Tracking Approval (RTA)',
      shortName: 'Retur Buah',
      category: 'FINDING',
      badge: 'Finding',
      accent: '#ec4899',
      description: 'Tracking approval retur buah, SLA penyelesaian, & pratinjau bukti foto.',
      moduleFile: 'Modules/RTA.gs',
      sourceLabel: 'Sheet RETUR BUAH (1_xUcuuO...)',
      entryFunctions: ['getData', 'getImageBase64'],
      capabilities: ['Approval Pipeline', 'SLA Tracking', 'Photo Evidence Proxy']
    },
    {
      id: 'rmd',
      code: 'RMD',
      name: 'Raw Material Diagnostic (RMD)',
      shortName: 'Raw Material',
      category: 'INVENTORY',
      badge: 'Inventory',
      accent: '#f97316',
      description: 'Diagnosa master bahan baku lintas bulan & deteksi kelengkapan data.',
      moduleFile: 'Modules/RMD.gs',
      sourceLabel: 'File XLSX (1UAQ6Me5...)',
      entryFunctions: ['getStart', 'getAllData', 'pasangTrigger'],
      capabilities: ['XLSX Auto-Sync', 'Cross-Month Compare', 'Diagnostic Grid']
    },
    {
      id: 'edas',
      code: 'EDAS',
      name: 'Esb to Data Analysis Synchronize (EDAS)',
      shortName: 'EDAS Sync',
      category: 'ANALISIS',
      badge: 'Analisis',
      accent: '#06b6d4',
      description: 'Sinkronisasi otomatis data ESB Offline & Online melalui Master Rumus ke Data Analysis.',
      moduleFile: 'Modules/EDAS.gs',
      sourceLabel: 'ESB Root (1ZemH0r...) + Rumus + DA',
      entryFunctions: ['getInitialConfig', 'getDaMonths', 'getStoresForDaMonth', 'checkExistingDaData', 'checkDataAnalysisFiles', 'processStoreBatch'],
      capabilities: ['Offline & Online Sync', 'Master Rumus Engine', 'Duplicate & Existing Check', 'Batch Parallel Worker']
    }
  ]
};
