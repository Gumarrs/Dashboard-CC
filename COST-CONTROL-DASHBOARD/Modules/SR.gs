/**
 * ============================================================================
 * MODULE: SR (Statement Generator)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var SR_Module = (function () {
// --- SOURCE: SR/Code.gs ---
/**
 * ============================================================================
 * STATEMENT COST CONTROL GENERATOR
 * Sumber data : Folder Google Drive (Tahun > Bulan > file spreadsheet yang namanya memuat nama STORE)
 * Sumber finding : Folder Finding (Tahun > "2026 - November"), sheet sesuai CONFIG.FINDING_SHEETS
 * ============================================================================
 */

const CONFIG = {
  // Folder data analysis: root > 2025 / 2026 > "2026 - Januari" > file spreadsheet per store
  // Nama store DIAMBIL OTOMATIS dari nama file (bagian setelah "Data Analysis", tahun & bulan dibuang), mis.:
  //   "DATA ANALYSIS - KELAPA DUA"                        -> KELAPA DUA
  //   "DATA ANALYSIS L&D - SERANG"                        -> SERANG (L&D)
  //   "32. Data Analysis - 2026 - Desember - Bojong Sari" -> BOJONG SARI
  // Store baru cukup ditaruh file-nya di folder bulan; tidak perlu didaftarkan di kode.
  ROOT_FOLDER_ID: "1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB",

  // Folder finding: root > 2026 > file spreadsheet "2026 - November"
  FINDING_ROOT_FOLDER_ID: "1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v",
  FINDING_SHEETS: ["REGION 1", "REGION 2"]
};

const MONTH_LABEL = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
                     "Agustus", "September", "Oktober", "November", "Desember"];
const MONTH_ALIAS = [["JANUARI", "JANUARY"], ["FEBRUARI", "FEBRUARY"], ["MARET", "MARCH"], ["APRIL"],
                     ["MEI", "MAY"], ["JUNI", "JUNE"], ["JULI", "JULY"], ["AGUSTUS", "AUGUST"],
                     ["SEPTEMBER"], ["OKTOBER", "OCTOBER"], ["NOVEMBER"], ["DESEMBER", "DECEMBER"]];
const LD_SUFFIX = " (L&D)";

function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  // Data dropdown (tahun, bulan, store) langsung ditanam di halaman -> tidak perlu menunggu panggilan server lagi
  let init = null;
  try {
    const nowIdx = Number(Utilities.formatDate(new Date(), "Asia/Jakarta", "M")) - 1;
    init = getInitData(nowIdx);
  } catch (e) { init = null; }
  t.initJson = JSON.stringify(init).replace(/</g, "\\u003c");
  return t
    .evaluate()
    .setTitle('Cost Control - Statement Generator')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * ============================================================================
 * NAMA STORE DARI NAMA FILE
 * ============================================================================
 */
function norm_(s) {
  return String(s || "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
}

// Kunci pembanding tanpa spasi: "BOJONG SARI" = "BOJONGSARI", "JATI ASIH" = "JATIASIH"
function compactKey_(s) {
  return norm_(s).replace(/ /g, "");
}

function isMonthWord_(w) {
  const u = String(w || "").toUpperCase();
  for (let i = 0; i < MONTH_ALIAS.length; i++) {
    if (MONTH_ALIAS[i].indexOf(u) > -1) return true;
  }
  return false;
}

const FN_SEP_ = "[\\s\\-_:.,|/\\u2013\\u2014]";

// Ambil nama store dari nama file. Hasil null bila nama file tidak memuat "Data Analysis".
// { name: "SERANG", ld: true, label: "SERANG (L&D)", copy: false }
function parseStoreFromFileName_(fileName) {
  let s = String(fileName || "").replace(/\.(xlsx|xls|csv)$/i, "").replace(/\s+/g, " ").trim();

  const m = s.match(/data\s*analy[sz][ie]s/i);
  if (!m) return null;
  const prefix = s.substring(0, m.index);
  let rest = s.substring(m.index + m[0].length);

  let copy = /copy of|salinan/i.test(prefix);
  let ld = /L\s*&\s*D/i.test(prefix);

  // "(1)" di akhir = salinan otomatis Drive
  if (/\(\d+\)\s*$/.test(rest)) { copy = true; rest = rest.replace(/\s*\(\d+\)\s*$/, ""); }

  // Buang di depan: pemisah, "L&D", tahun, nama bulan (berulang, mis. " - 2026 - Desember - ")
  const lead = new RegExp("^" + FN_SEP_ + "+");
  let guard = 0, changed = true;
  while (changed && guard++ < 10) {
    changed = false;
    rest = rest.replace(lead, "");
    let mm;
    if ((mm = rest.match(/^L\s*(&|AND)\s*D(?![A-Za-z0-9])/i))) { ld = true; rest = rest.substring(mm[0].length); changed = true; continue; }
    if ((mm = rest.match(/^(19|20)\d{2}(?![0-9])/))) { rest = rest.substring(mm[0].length); changed = true; continue; }
    if ((mm = rest.match(/^([A-Za-z]+)(?![A-Za-z0-9])/)) && isMonthWord_(mm[1])) { rest = rest.substring(mm[0].length); changed = true; continue; }
  }

  // Buang di belakang: pemisah, tahun, nama bulan (jaga-jaga bila formatnya "... - SERANG - Desember 2026")
  const trail = new RegExp(FN_SEP_ + "+$");
  guard = 0; changed = true;
  while (changed && guard++ < 10) {
    changed = false;
    rest = rest.replace(trail, "");
    let mm;
    if ((mm = rest.match(/(^|[^A-Za-z0-9])((19|20)\d{2})$/))) { rest = rest.substring(0, rest.length - mm[2].length); changed = true; continue; }
    if ((mm = rest.match(/(^|[^A-Za-z0-9])([A-Za-z]+)$/)) && isMonthWord_(mm[2]) && rest.length > mm[2].length) {
      rest = rest.substring(0, rest.length - mm[2].length); changed = true; continue;
    }
  }

  const name = rest.replace(/\s+/g, " ").trim().toUpperCase();
  if (!name) return null;
  return { name: name, ld: ld, label: name + (ld ? LD_SUFFIX : ""), copy: copy };
}

/**
 * ============================================================================
 * DAFTAR ISI FOLDER DRIVE (CEPAT)
 * Memakai Drive API (Advanced Service "Drive") bila diaktifkan: 1 request untuk seluruh isi folder.
 * Bila belum diaktifkan, otomatis kembali ke DriveApp (lebih lambat, tapi tetap jalan).
 * Hasil disimpan di cache sehingga pembukaan berikutnya hampir instan.
 * ============================================================================
 */
const MIME_FOLDER_ = "application/vnd.google-apps.folder";
const MIME_SHEET_ = "application/vnd.google-apps.spreadsheet";
const LIST_CACHE_TTL_ = 21600;  // 6 jam (maksimum CacheService); dropdown tetap diperbarui di latar belakang

// [{ id, name, updated }] isi langsung sebuah folder dengan mimeType tertentu
function listChildren_(folderId, mimeType) {
  if (typeof Drive !== "undefined" && Drive.Files && Drive.Files.list) {
    try { return listChildrenApi_(folderId, mimeType); } catch (e) { /* lanjut ke DriveApp */ }
  }
  const out = [];
  const folder = DriveApp.getFolderById(folderId);
  if (mimeType === MIME_FOLDER_) {
    const it = folder.getFolders();
    while (it.hasNext()) { const f = it.next(); out.push({ id: f.getId(), name: f.getName(), updated: 0 }); }
  } else {
    const it = folder.getFilesByType(mimeType);
    while (it.hasNext()) { const f = it.next(); out.push({ id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() }); }
  }
  return out;
}

function listChildrenApi_(folderId, mimeType) {
  const q = "'" + folderId + "' in parents and trashed = false and mimeType = '" + mimeType + "'";
  const out = [];
  let token = null, v3 = true, guard = 0;
  do {
    let res;
    if (v3) {
      try {
        res = Drive.Files.list({ q: q, pageSize: 1000, pageToken: token || undefined,
          fields: "nextPageToken, files(id, name, modifiedTime)",
          supportsAllDrives: true, includeItemsFromAllDrives: true });
      } catch (e) {
        if (token) throw e;
        v3 = false;   // Advanced Service versi v2
      }
    }
    if (!v3) {
      res = Drive.Files.list({ q: q, maxResults: 1000, pageToken: token || undefined,
        fields: "nextPageToken, items(id, title, modifiedDate)",
        supportsAllDrives: true, includeItemsFromAllDrives: true });
    }
    (res.files || res.items || []).forEach(function(f) {
      const t = f.modifiedTime || f.modifiedDate;
      out.push({ id: f.id, name: f.name || f.title, updated: t ? new Date(t).getTime() : 0 });
    });
    token = res.nextPageToken;
  } while (token && guard++ < 20);
  return out;
}

function cachedJson_(key, forceRefresh, ttl, builder) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const hit = cache.get(key);
    if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  }
  const val = builder();
  try { cache.put(key, JSON.stringify(val), ttl); } catch (e) {}
  return val;
}

// Semua Google Sheet di folder bulan
function getMonthFiles_(monthFolderId, forceRefresh) {
  return cachedJson_("MF4_" + monthFolderId, forceRefresh, LIST_CACHE_TTL_, function() {
    return listChildren_(monthFolderId, MIME_SHEET_);
  });
}

// Indeks store untuk satu folder bulan: label store -> file.
// File salinan ("Copy of ...", "Salinan ...", "... (1)") diabaikan.
// Bila satu store masih punya beberapa file: yang paling baru diubah yang dipakai.
function getMonthStoreIndex_(monthFolderId, forceRefresh) {
  const files = getMonthFiles_(monthFolderId, forceRefresh);
  const groups = {};
  const skipped = [];
  const copies = [];
  files.forEach(function(f) {
    const p = parseStoreFromFileName_(f.name);
    if (!p) { skipped.push(f.name); return; }
    if (p.copy) { copies.push(f.name); return; }   // file salinan ("Copy of ...", "... (1)") tidak dimuat
    const k = (p.ld ? "LD|" : "") + compactKey_(p.name);
    (groups[k] = groups[k] || []).push({ file: f, p: p });
  });

  const index = {};
  const duplicates = [];
  Object.keys(groups).forEach(function(k) {
    const list = groups[k].sort(function(a, b) {
      if (a.p.copy !== b.p.copy) return a.p.copy ? 1 : -1;
      return (b.file.updated || 0) - (a.file.updated || 0);
    });
    const best = list[0];
    index[best.p.label] = { id: best.file.id, name: best.file.name, store: best.p.name, ld: best.p.ld };
    for (let i = 1; i < list.length; i++) duplicates.push(list[i].file.name + " (dipakai: " + best.file.name + ")");
  });

  const stores = Object.keys(index).sort(function(a, b) { return a < b ? -1 : a > b ? 1 : 0; });
  return { index: index, stores: stores, skipped: skipped, copies: copies, duplicates: duplicates };
}

// Daftar store untuk dropdown: langsung dari nama file di folder bulan terpilih.
// forceRefresh=false -> dari cache (instan); browser lalu memanggil lagi dengan true di latar belakang.
function getAvailableStores(monthFolderId, forceRefresh) {
  if (!monthFolderId) return { stores: [], skipped: [], copies: [], duplicates: [] };
  const r = getMonthStoreIndex_(monthFolderId, !!forceRefresh);
  return { stores: r.stores, skipped: r.skipped, copies: r.copies, duplicates: r.duplicates };
}

function resolveStoreFile_(storeName, monthFolderId) {
  let r = getMonthStoreIndex_(monthFolderId, false);
  let hit = r.index[storeName];
  if (!hit) {   // cache bisa basi (file baru/diganti nama): baca ulang folder sekali
    r = getMonthStoreIndex_(monthFolderId, true);
    hit = r.index[storeName];
  }
  if (!hit) {
    throw new Error("File Data Analysis untuk store '" + storeName + "' tidak ditemukan di folder bulan ini. Store yang ada: " +
                    (r.stores.join(", ") || "(folder kosong)"));
  }
  return hit;
}

// Cocokkan nama store di kolom STORE file Finding (tanpa peduli spasi).
// Store L&D hanya cocok dengan baris yang juga bertanda L&D (mis. "SERANG L&D" / "L&D SERANG").
function findingStoreMatches_(rowStoreNorm, storeLabel) {
  const isLd = storeLabel.slice(-LD_SUFFIX.length) === LD_SUFFIX;
  const base = compactKey_(isLd ? storeLabel.slice(0, -LD_SUFFIX.length) : storeLabel);
  const padded = " " + rowStoreNorm + " ";
  const rowLd = padded.indexOf(" L D ") > -1;
  const rowBase = rowLd ? padded.replace(" L D ", " ").replace(/ /g, "") : rowStoreNorm.replace(/ /g, "");
  return rowLd === isLd && rowBase === base;
}

function monthIndexFromName_(name) {
  const n = " " + norm_(name) + " ";
  for (let i = 0; i < MONTH_ALIAS.length; i++) {
    for (let j = 0; j < MONTH_ALIAS[i].length; j++) {
      if (n.indexOf(" " + MONTH_ALIAS[i][j] + " ") > -1) return i;
    }
  }
  return -1;
}

// Dropdown tahun: subfolder 4 digit di root -> [{ name, id }]
function getYearFolders_(forceRefresh) {
  return cachedJson_("YF1", forceRefresh, LIST_CACHE_TTL_, function() {
    return listChildren_(CONFIG.ROOT_FOLDER_ID, MIME_FOLDER_)
      .map(function(f) { return { name: String(f.name).trim(), id: f.id }; })
      .filter(function(f) { return /^\d{4}$/.test(f.name); })
      .sort(function(a, b) { return a.name < b.name ? 1 : a.name > b.name ? -1 : 0; });
  });
}

function getYearList(forceRefresh) {
  return getYearFolders_(forceRefresh).map(function(f) { return f.name; });
}

// Dropdown bulan: subfolder di dalam folder tahun, mis. "2026 - Januari"
function getMonthList(year, forceRefresh) {
  return cachedJson_("ML1_" + year, forceRefresh, LIST_CACHE_TTL_, function() {
    const out = [];
    getYearFolders_(forceRefresh).filter(function(f) { return f.name === String(year); }).forEach(function(yf) {
      listChildren_(yf.id, MIME_FOLDER_).forEach(function(f) {
        const idx = monthIndexFromName_(f.name);
        if (idx > -1) out.push({ id: f.id, label: MONTH_LABEL[idx], order: idx });
      });
    });
    return out.sort(function(a, b) { return a.order - b.order; });
  });
}

// Satu panggilan untuk membuka halaman: tahun, bulan (tahun terbaru) dan store (bulan berjalan).
// Sebelumnya 3 panggilan berurutan ke server.
function getInitData(preferMonthIdx) {
  const years = getYearList(false);
  if (!years.length) return { years: [], year: "", months: [], monthId: "", stores: null };
  const year = years[0];
  const months = getMonthList(year, false);
  let pick = null;
  months.forEach(function(m) { if (m.order === Number(preferMonthIdx)) pick = m; });
  if (!pick && months.length) pick = months[0];
  return {
    years: years, year: year, months: months,
    monthId: pick ? pick.id : "",
    stores: pick ? getAvailableStores(pick.id, false) : null
  };
}

// File finding: root finding > folder tahun > file spreadsheet yang namanya memuat nama bulan
// (mis. "2026 - Desember", "Finding Desember", "FINDING DES 2026"). Subfolder di dalam folder tahun ikut dicari.
const MONTH_SHORT_ = [["JAN"], ["FEB", "PEB"], ["MAR", "MRT"], ["APR"], ["MEI", "MAY"], ["JUN"], ["JUL"],
                      ["AGU", "AGS", "AGT", "AUG"], ["SEP", "SEPT"], ["OKT", "OCT"], ["NOV"], ["DES", "DEC"]];

// Bulan apa saja yang disebut di nama file -> array indeks bulan
function monthsInName_(name) {
  const toks = norm_(name).split(" ");
  const out = [];
  for (let i = 0; i < 12; i++) {
    const words = MONTH_ALIAS[i].concat(MONTH_SHORT_[i]);
    for (let j = 0; j < words.length; j++) {
      if (toks.indexOf(words[j]) > -1) { out.push(i); break; }
    }
  }
  return out;
}

function collectFindingCandidates_(folder, year, monthIdx, needYear, out, depth) {
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    const nm = f.getName();
    const months = monthsInName_(nm);
    if (months.indexOf(monthIdx) === -1) continue;
    const hasYear = (" " + norm_(nm) + " ").indexOf(" " + year + " ") > -1;
    if (needYear && !hasYear) continue;
    const mt = f.getMimeType();
    const isSheet = mt === MimeType.GOOGLE_SHEETS;
    const isXlsx = mt === MimeType.MICROSOFT_EXCEL || mt === MimeType.MICROSOFT_EXCEL_LEGACY;
    if (!isSheet && !isXlsx) continue;
    out.push({ file: f, isSheet: isSheet, onlyThisMonth: months.length === 1, hasYear: hasYear,
               copy: /^(copy of|salinan)/i.test(nm), updated: f.getLastUpdated().getTime() });
  }
  if (depth < 3) {
    const sub = folder.getFolders();
    while (sub.hasNext()) collectFindingCandidates_(sub.next(), year, monthIdx, needYear, out, depth + 1);
  }
}

function resolveFindingFile_(year, monthIdx) {
  // Cache 10 menit: sebelumnya folder Drive dijelajahi ulang untuk SETIAP store
  const cache = CacheService.getScriptCache();
  const ckey = "FF3_" + year + "_" + monthIdx;
  const chit = cache.get(ckey);
  if (chit) { try { return JSON.parse(chit); } catch (e) {} }
  const found = resolveFindingFileUncached_(year, monthIdx);
  try { cache.put(ckey, JSON.stringify(found), 600); } catch (e) {}
  return found;
}

function resolveFindingFileUncached_(year, monthIdx) {
  const root = DriveApp.getFolderById(CONFIG.FINDING_ROOT_FOLDER_ID);
  let cand = [];

  // 1) folder tahun beserta subfoldernya: cukup nama bulan di nama file
  const yIt = root.getFoldersByName(String(year));
  while (yIt.hasNext()) collectFindingCandidates_(yIt.next(), year, monthIdx, false, cand, 0);

  // 2) fallback: seluruh folder Finding, nama file wajib memuat bulan & tahun
  if (!cand.some(function(c) { return c.isSheet; })) {
    const more = [];
    collectFindingCandidates_(root, year, monthIdx, true, more, 0);
    cand = cand.concat(more);
  }

  const sheets = cand.filter(function(c) { return c.isSheet; });
  if (sheets.length === 0) {
    const x = cand.filter(function(c) { return !c.isSheet; });
    if (x.length) {
      throw new Error("Di folder Finding hanya ada file .XLSX '" + x[0].file.getName() + "'. Hasil Save as Google Sheets belum ditemukan; " +
        "simpan sebagai Google Sheets di folder Finding (folder tahun " + year + ") dengan nama yang memuat nama bulan.");
    }
    throw new Error("File Finding bulan " + MONTH_LABEL[monthIdx] + " " + year + " tidak ditemukan di folder Finding.");
  }

  // Urutan prioritas: bukan salinan > hanya menyebut bulan ini > memuat tahun > paling baru diubah
  sheets.sort(function(a, b) {
    if (a.copy !== b.copy) return a.copy ? 1 : -1;
    if (a.onlyThisMonth !== b.onlyThisMonth) return a.onlyThisMonth ? -1 : 1;
    if (a.hasYear !== b.hasYear) return a.hasYear ? -1 : 1;
    return b.updated - a.updated;
  });
  return { id: sheets[0].file.getId(), name: sheets[0].file.getName() };
}

/**
 * ============================================================================
 * LOGO KOP SURAT (diambil dari folder Google Drive)
 * ============================================================================
 * Taruh file logo (PNG/JPG) di folder Drive di bawah ini. Nama file yang diawali "logo"
 * diprioritaskan; bila tidak ada, dipakai gambar pertama di folder. Ganti logo = ganti file
 * di folder (perubahan terbaca maks. 6 jam karena cache). Disarankan ukuran < 100 KB.
 */
const LOGO_FOLDER_ID = "1hBk4y9QBeW9YkpbPK-pogoH3AZki7Qib";

// ID file logo disimpan di cache (6 jam) agar folder Drive tidak ditelusuri berulang
function getLogoFile_() {
  const cache = CacheService.getScriptCache();
  const fid = cache.get("LOGO_FID");
  if (fid) { try { return DriveApp.getFileById(fid); } catch (e) {} }

  const it = DriveApp.getFolderById(LOGO_FOLDER_ID).getFiles();
  let pick = null;
  while (it.hasNext()) {
    const f = it.next();
    if (String(f.getMimeType()).indexOf("image/") !== 0) continue;
    if (/^logo/i.test(f.getName())) { pick = f; break; }
    if (!pick) pick = f;
  }
  if (pick) { try { cache.put("LOGO_FID", pick.getId(), 21600); } catch (e) {} }
  return pick;
}

function getLogoDataUri() {
  try {
    const cache = CacheService.getScriptCache();
    const hit = cacheGetBig_(cache, "LOGO_URI");
    if (hit) return hit;

    const f = getLogoFile_();
    if (!f) return "";
    const blob = f.getBlob();
    const uri = "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes());
    cachePutBig_(cache, "LOGO_URI", uri, 21600);   // cache 6 jam
    return uri;
  } catch (e) {
    return "";   // logo gagal dimuat -> laporan tetap jadi tanpa logo
  }
}

// Dipanggil paralel dari browser agar data Finding sudah ada di cache saat analisis store selesai
function warmFindingCache(year, monthIdx) {
  try {
    // Selalu ambil data Finding TERBARU: hapus cache lama dulu, lalu isi ulang.
    // (Analisis store membaca cache ini di akhir; bila belum terisi, ia membaca file Finding sendiri.)
    const ff = resolveFindingFile_(Number(year), Number(monthIdx));
    CacheService.getScriptCache().remove("FD3_" + ff.id);
    getFindingRows_(Number(year), Number(monthIdx));
    return true;
  } catch (e) { return false; }
}

function refreshFileIndex(monthFolderId) {
  getMonthFiles_(monthFolderId, true);
  return true;
}

// Jalankan manual dari editor: cek file Finding yang dipakai per bulan & jumlah baris (lihat Execution log)
function testFinding() {
  const year = Number(getYearList(true)[0]);
  for (let m = 0; m < 12; m++) {
    try {
      CacheService.getScriptCache().remove("FF3_" + year + "_" + m);
      const ff = resolveFindingFile_(year, m);
      CacheService.getScriptCache().remove("FD3_" + ff.id);
      const pack = getFindingRows_(year, m);
      const adj = pack.rows.filter(function(r) { return r.type === "ADJUSTMENT"; }).length;
      Logger.log(MONTH_LABEL[m] + " " + year + " -> " + ff.name + " | sheet: " + pack.sheetsRead.join(", ") +
        " | CLEAR-ADJUSTMENT: " + adj + " | NOT CLEAR: " + (pack.rows.length - adj) + (pack.notes.length ? " | " + pack.notes.join(" ") : ""));
    } catch (e) { Logger.log(MONTH_LABEL[m] + " " + year + " -> " + e.message); }
  }
}

// Jalankan manual dari editor Apps Script untuk mengetes akses folder (lihat Execution log)
function testResolve() {
  const years = getYearList();
  Logger.log("Tahun: " + years);
  const months = getMonthList(years[0]);
  Logger.log("Bulan: " + JSON.stringify(months));
  if (!months.length) return;
  const idx = getMonthStoreIndex_(months[0].id, true);
  idx.stores.forEach(function(s) { Logger.log("STORE " + s + " <- " + idx.index[s].name); });
  idx.skipped.forEach(function(n) { Logger.log("LEWATI (bukan Data Analysis) " + n); });
  idx.copies.forEach(function(n) { Logger.log("LEWATI (file salinan) " + n); });
  idx.duplicates.forEach(function(n) { Logger.log("DUPLIKAT " + n); });
  try { Logger.log("Finding -> " + resolveFindingFile_(Number(years[0]), months[0].order).name); }
  catch (e) { Logger.log("Finding GAGAL -> " + e.message); }
}

/**
 * ============================================================================
 * FUNGSI UTAMA
 * ============================================================================
 */
function generateWeeklyStatement(storeName, startDate, endDate, periodLabel, monthFolderId, year, monthIdx) {
  try {
    const startDay = parseInt(startDate, 10);
    const endDay = parseInt(endDate, 10);
    if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > 31 || startDay > endDay) {
      throw new Error("Rentang tanggal tidak valid. Pastikan Tanggal Mulai <= Tanggal Selesai (1 - 31).");
    }
    if (!monthFolderId) throw new Error("Folder bulan belum dipilih.");

    const T = {}; let t0 = Date.now(); const T0 = t0;
    const lap = function(k) { const n = Date.now(); T[k] = Math.round((n - t0) / 100) / 10; t0 = n; };

    const file = resolveStoreFile_(storeName, monthFolderId);
    lap("cariFile");
    const storeSs = SpreadsheetApp.openById(file.id);
    lap("bukaFile");

    const inTitoData = analyzeInTito(storeSs, startDay, endDay); lap("inTito");
    const wasteData = analyzeWasteManagement(storeSs, startDay, endDay); lap("waste");
    const processData = analyzeProcessManagement(storeSs, startDay, endDay); lap("process");
    const varianceData = analyzeVarianceUsage(storeSs, startDay, endDay, inTitoData.priceMap); lap("variance");
    const penyusutanData = analyzePenyusutan(storeSs, startDay, endDay, inTitoData.priceMap); lap("penyusutan");
    const kitchenData = analyzeKitchenSupplies(storeSs, startDay, endDay); lap("kitchen");
    const openFindings = getStoreFindings(storeName, Number(year), Number(monthIdx), startDay, endDay); lap("finding");

    const built = buildSections_({
      inTito: inTitoData,
      waste: wasteData,
      process: processData,
      variance: varianceData,
      penyusutan: penyusutanData,
      kitchen: kitchenData,
      openFindings: openFindings
    });

    T.total = Math.round((Date.now() - T0) / 100) / 10;
    return {
      success: true,
      storeName: storeName,
      timings: T,
      findingFile: openFindings.file || "",
      meta: {
        storeName: storeName,
        periodLabel: periodLabel || ("Tgl " + startDay + " - " + endDay),
        startDay: startDay,
        endDay: endDay
      },
      sections: built.sections,
      rca: built.rca,
      rekom: built.rekom,
      details: {
        inTito: inTitoData.issues,
        waste: wasteData.issues,
        process: processData.issues,
        processTotals: { total: processData.totalEntries, adjustment: processData.adjustCount, notClear: processData.notClearCount },
        variance: varianceData.summaryItems,
        varianceTotals: {
          totalLossRp: varianceData.grandTotalLossRp,
          overuseRp: varianceData.grandOveruseRp,
          underuseRp: varianceData.grandUnderuseRp
        },
        penyusutan: penyusutanData.summaryItems,
        penyusutanTotals: { totalLossRp: penyusutanData.grandTotalLossRp },
        kitchen: kitchenData.issues,
        finding: openFindings.items,
        findingStats: {
          total: openFindings.items.length,
          adjustment: openFindings.adjustment,
          notClear: openFindings.notClear
        }
      },
      counts: {
        inTito: inTitoData.issues.length,
        waste: wasteData.issues.length,
        process: processData.issues.length,
        variance: varianceData.summaryItems.length,
        penyusutan: penyusutanData.summaryItems.length,
        kitchen: kitchenData.issues.length,
        finding: openFindings.items.length
      }
    };
  } catch (e) {
    return { success: false, storeName: storeName, error: e.message };
  }
}

/**
 * ============================================================================
 * 1. IN, TITO  (Hanya memuat item dengan indikator ADJUST BY CC dan NOT CLEAR)
 * ============================================================================
 */
function analyzeInTito(ss, startDay, endDay) {
  const sheet = getSheetCaseInsensitive(ss, "In, TITO");
  const result = { totalTx: 0, issues: [], estimatedLoss: 0, priceMap: {} };
  if (!sheet) return result;

  const data = sheet.getDataRange().getValues();
  const effectiveSJ = getExpandedColumnValues(sheet, 7, data.length);

  result.priceMap = buildPriceMapFromInTito(data);

  for (let i = 1; i < data.length; i++) {
    const day = extractDayNumber(data[i][0]);
    if (day === null || day < startDay || day > endDay) continue;

    const kategori = String(data[i][1] || "").trim();
    const sourceStore = String(data[i][2] || "").trim();
    const item = String(data[i][3] || "").trim();
    const uom = String(data[i][4] || "").trim();
    const qty = toNumberOrNull(data[i][5]);
    const evidence = String(effectiveSJ[i] || "").trim();
    const status = normalizeText(data[i][7]);

    if (!item && !kategori) continue;
    result.totalTx++;

    const statusCompact = status.replace(/\s+/g, "");
    const isTargetIndicator = (statusCompact === "ADJUSTBYCC" || statusCompact === "NOTCLEAR");

    if (isTargetIndicator) {
      const displayStatus = (statusCompact === "ADJUSTBYCC") ? "ADJUST BY CC" : "NOT CLEAR";
      const reason = ["Indicator: " + displayStatus];
      if (evidence === "") reason.push("Tidak ada evidence Surat Jalan");

      const priceInfo = lookupItemPrice(item, kategori, result.priceMap);
      let estValue = 0;
      if (qty !== null && priceInfo) {
        const conv = convertQtyToPriceUom(Math.abs(qty), uom, priceInfo.uom, item);
        if (conv.ok) estValue = Math.round(conv.qty * priceInfo.price);
      }
      result.estimatedLoss += estValue;

      result.issues.push({
        date: day,
        kategori: kategori,
        source: sourceStore,
        item: item,
        uom: uom,
        qty: qty !== null ? qty : "-",
        status: displayStatus,
        issue: reason.join(" | "),
        estValue: estValue
      });
    }
  }
  return result;
}

/**
 * ============================================================================
 * 2. WASTE - MANAGEMENT
 * ============================================================================
 */
function analyzeWasteManagement(ss, startDay, endDay) {
  const sheet = getSheetCaseInsensitive(ss, "Waste - Management");
  const result = { totalEntries: 0, issues: [], remarkSummary: {} };
  if (!sheet) return result;

  const data = sheet.getDataRange().getValues();
  const effectiveEvidence = getExpandedColumnValues(sheet, 6, data.length);

  for (let i = 1; i < data.length; i++) {
    const day = extractDayNumber(data[i][0]);
    if (day === null || day < startDay || day > endDay) continue;

    const kategori = String(data[i][1] || "").trim();
    const item = String(data[i][2] || "").trim();
    const uom = String(data[i][3] || "").trim();
    const qty = toNumberOrNull(data[i][4]);
    const evidence = String(effectiveEvidence[i] || "").trim();
    const status = normalizeText(data[i][6]);
    const remark = String(data[i][7] || "Lainnya").trim();
    const info = String(data[i][8] || "").trim();

    if (!item) continue;

    // Abaikan Lemon Infused Water (baik tercatat di kolom Kategori maupun kolom Item)
    const katNorm = normalizeItemPriceKey(kategori);
    const itemNorm = normalizeItemPriceKey(item);
    const isLemonInfused =
      itemNorm.indexOf("LEMON INFUSED WATER") > -1 ||
      (katNorm.indexOf("INFUSED WATER") > -1 && (katNorm.indexOf("LEMON") > -1 || itemNorm.indexOf("LEMON") > -1));
    if (isLemonInfused) continue;

    result.totalEntries++;
    result.remarkSummary[remark] = (result.remarkSummary[remark] || 0) + 1;

    const isMissingEvidence = (evidence === "");
    const isStatusIssue = (status !== "" && status !== "CLEAR");

    if (isMissingEvidence || isStatusIssue) {
      const reason = [];
      if (isStatusIssue) reason.push("Indicator: " + status);
      if (isMissingEvidence) reason.push("Evidence foto kosong");
      if (info) reason.push("Ket: " + info);

      result.issues.push({
        date: day,
        kategori: kategori,
        item: item,
        uom: uom,
        qty: qty !== null ? qty : "-",
        remark: remark,
        status: status || "KOSONG",
        issue: reason.join(" | ")
      });
    }
  }
  return result;
}

/**
 * ============================================================================
 * 2b. PROCESS - MANAGEMENT
 * Kolom: A DATE | B KATEGORI | C ITEM | D UOM | E PROCESS QTY | F UOM | G HASIL QTY | H COLOR INDICATOR
 * Dihitung total inputan proses; yang dimuat sebagai temuan hanya ADJUST BY CC & NOT CLEAR.
 * ============================================================================
 */
function analyzeProcessManagement(ss, startDay, endDay) {
  const sheet = getSheetCaseInsensitive(ss, "Process - Management");
  const result = { totalEntries: 0, adjustCount: 0, notClearCount: 0, issues: [] };
  if (!sheet) return result;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return result;
  const data = sheet.getRange(1, 1, lastRow, 8).getValues();

  for (let i = 1; i < data.length; i++) {
    const day = extractDayNumber(data[i][0]);
    if (day === null || day < startDay || day > endDay) continue;

    const kategori = String(data[i][1] || "").trim();
    const item = String(data[i][2] || "").trim();
    const uom = String(data[i][3] || "").trim();
    const procQty = toNumberOrNull(data[i][4]);
    const uom2 = String(data[i][5] || "").trim();
    const hasilQty = toNumberOrNull(data[i][6]);
    const statusCompact = normalizeText(data[i][7]).replace(/\s+/g, "");

    if (!item) continue;   // baris pemisah / kosong
    result.totalEntries++;

    if (statusCompact === "ADJUSTBYCC" || statusCompact === "NOTCLEAR") {
      const isAdj = (statusCompact === "ADJUSTBYCC");
      if (isAdj) result.adjustCount++; else result.notClearCount++;
      const displayStatus = isAdj ? "ADJUST BY CC" : "NOT CLEAR";
      result.issues.push({
        date: day,
        kategori: kategori,
        item: item,
        uom: uom,
        procQty: procQty !== null ? procQty : "-",
        uom2: uom2,
        hasilQty: hasilQty !== null ? hasilQty : "-",
        status: displayStatus,
        issue: "Indicator: " + displayStatus
      });
    }
  }
  return result;
}

/**
 * ============================================================================
 * 3. VARIANCE - USAGE (dengan estimasi kerugian Rupiah)
 * ============================================================================
 */
function analyzeVarianceUsage(ss, startDay, endDay, priceMap) {
  const sheet = getSheetCaseInsensitive(ss, "Variance - Usage");
  const result = { summaryItems: [], grandTotalLossRp: 0, grandOveruseRp: 0, grandUnderuseRp: 0 };
  if (!sheet) return result;

  const data = getWideValues_(sheet, 3, 4 + (startDay - 1) * 5, 8 + (endDay - 1) * 5);
  const itemMap = {};
  let currentCategory = "";

  for (let r = 2; r < data.length; r++) {
    const sku = normalizeText(data[r][0]);
    const itemName = String(data[r][1] || "").trim();
    const uom = String(data[r][2] || "").trim();

    if (sku === "SKU") { currentCategory = itemName; continue; }
    if (!itemName) continue;

    const priceInfo = lookupItemPrice(itemName, currentCategory, priceMap || {});

    for (let d = startDay; d <= endDay; d++) {
      const sysCol = 4 + (d - 1) * 5;
      const actCol = 5 + (d - 1) * 5;
      const selisihCol = 6 + (d - 1) * 5;
      const lampCol = 8 + (d - 1) * 5;

      if (lampCol >= data[r].length) break;

      const sys = toNumberOrNull(data[r][sysCol]);
      const act = toNumberOrNull(data[r][actCol]);
      const selisih = toNumberOrNull(data[r][selisihCol]);
      const lamp = String(data[r][lampCol] || "").trim();

      const isRed = lamp.indexOf("🔴") > -1;
      if (lamp.indexOf("⚪") > -1) continue;          // lampu putih diabaikan
      if (sys === 0 || selisih === null) continue;   // Sys = 0 diabaikan

      if (isVarianceFinding_(currentCategory, itemName, selisih, isRed)) {
        const key = currentCategory + "||" + itemName;
        if (!itemMap[key]) {
          itemMap[key] = {
            category: currentCategory,
            item: itemName,
            uom: uom,
            redDays: [],
            totalVariance: 0,
            dirVariance: 0,
            _price: priceInfo,
            totalLossRp: 0,
            overuseRp: 0,
            underuseRp: 0,
            priceFound: !!priceInfo,
            priceLabel: priceInfo ? (formatRupiah(priceInfo.price) + "/" + priceInfo.rawUom) : "Harga COGS tidak ditemukan",
            uomWarning: ""
          };
        }

        // Arah selisih (lebih pakai = +, selisih sistem = -). Rupiah dihitung setelah diakumulasi.
        const isOveruse = (act !== null && sys !== null) ? (act > sys) : (selisih > 0);
        itemMap[key].dirVariance += isOveruse ? Math.abs(selisih) : -Math.abs(selisih);

        itemMap[key].redDays.push(d);
        itemMap[key].totalVariance += selisih;
      }
    }
  }

  // Estimasi kerugian per item = |akumulasi variance| x harga
  Object.keys(itemMap).forEach(function(k) {
    const it = itemMap[k];
    it.totalVariance = roundQty_(it.totalVariance);
    const loss = netLossRp_(it, it.totalVariance, it.uom);
    if (roundQty_(it.dirVariance) > 0) {
      it.overuseRp = loss;
      result.grandOveruseRp += loss;
    } else {
      it.underuseRp = loss;
      result.grandUnderuseRp += loss;
    }
    it.totalLossRp = loss;
    result.grandTotalLossRp += loss;
    delete it._price;
    delete it.dirVariance;
  });

  result.summaryItems = Object.keys(itemMap).map(function(k) { return itemMap[k]; }).sort(function(a, b) {
    if (b.redDays.length !== a.redDays.length) return b.redDays.length - a.redDays.length;
    return b.totalLossRp - a.totalLossRp;
  });
  return result;
}

/**
 * Aturan temuan Variance Usage per kategori / item.
 *  - Buah Potong & Buah Frozen : |selisih| > 2  ATAU (|selisih| >= 1 DAN merah)
 *  - Buah Peras                : |selisih| > 0.5 ATAU (|selisih| >= 0.5 DAN merah)
 *  - Cemilan                   : Singkong |selisih| >= 87.5 | Kentang Goreng |selisih| >= 200 | lainnya selisih != 0 DAN merah
 *  - NPD                       : Kurma |selisih| >= 50 ATAU merah | Air Kelapa |selisih| >= 200 ATAU merah |
 *                                Daging Kelapa |selisih| >= 0.1 ATAU merah | Bakmie/Bakso/Tahu Walik selisih != 0 DAN merah
 *  - Kategori lain             : selisih != 0 DAN merah (perilaku lama)
 */
function isVarianceFinding_(category, item, selisih, isRed) {
  const abs = Math.round(Math.abs(selisih) * 10000) / 10000;
  const cat = normalizeText(category);
  const it = normalizeText(item);

  if (cat.indexOf("BUAH POTONG") > -1 || cat.indexOf("BUAH FROZEN") > -1) {
    return abs > 2 || (abs >= 1 && isRed);
  }
  if (cat.indexOf("BUAH PERAS") > -1) {
    return abs > 0.5 || (abs >= 0.5 && isRed);
  }
  if (cat.indexOf("CEMILAN") > -1) {
    if (it.indexOf("SINGKONG") > -1) return abs >= 87.5;
    if (it.indexOf("KENTANG GORENG") > -1) return abs >= 200;
    return selisih !== 0 && isRed;
  }
  if (cat.indexOf("PRODUCT DEVELOPMENT") > -1 || cat === "NPD") {
    if (it.indexOf("KURMA") > -1) return abs >= 50 || isRed;
    if (it.indexOf("AIR KELAPA") > -1) return abs >= 200 || isRed;
    if (it.indexOf("DAGING KELAPA") > -1) return abs >= 0.1 || isRed;
    return selisih !== 0 && isRed;   // Bakmie / Bakso / Tahu Walik & lainnya
  }
  return selisih !== 0 && isRed;
}

// Buang sisa pembulatan desimal (mis. 0.1 + 0.2 - 0.3) agar hasil net nol benar-benar 0
function roundQty_(n) {
  return (Math.round(n * 10000) / 10000) || 0;
}

// Rupiah dari qty akumulasi (net): |qty| x harga, dengan konversi UOM
function netLossRp_(it, netQty, uom) {
  if (!it._price) return 0;
  const conv = convertQtyToPriceUom(Math.abs(netQty), uom, it._price.uom, it.item);
  if (!conv.ok) {
    it.uomWarning = "UOM (" + uom + " vs " + it._price.rawUom + ")";
    return 0;
  }
  return Math.round(conv.qty * it._price.price);
}

// Membaca persentase dari teks tampilan sel ("5,2%", "-6.5 %", "100%") -> angka (5.2, -6.5, 100)
function parsePercentDisplay_(v) {
  if (typeof v === "number") return isFinite(v) ? v : null;
  let s = String(v === null || v === undefined ? "" : v).replace(/%/g, "").replace(/\s+/g, "").replace(/\u2212/g, "-");
  if (!s) return null;
  if (s.indexOf(",") > -1 && s.indexOf(".") > -1) s = s.replace(/\./g, "").replace(",", ".");
  else s = s.replace(",", ".");
  const n = Number(s);
  return isFinite(n) ? n : null;
}

/**
 * ============================================================================
 * 4. PENYUSUTAN
 * ============================================================================
 */
function analyzePenyusutan(ss, startDay, endDay, priceMap) {
  const sheet = getSheetCaseInsensitive(ss, "Penyusutan");
  const result = { summaryItems: [], grandTotalLossRp: 0 };
  if (!sheet) return result;

  const data = getWideValues_(sheet, 3, 6 + (startDay - 1) * 5, 8 + (endDay - 1) * 5);
  // Persentase & lampu dibaca dari tampilan sel (apa yang terlihat di spreadsheet)
  const disp = getWideValues_(sheet, 3, 6 + (startDay - 1) * 5, 8 + (endDay - 1) * 5, true);
  const itemMap = {};

  for (let r = 2; r < data.length; r++) {
    const itemName = String(data[r][1] || "").trim();
    const uom = String(data[r][2] || "").trim();
    if (!itemName || normalizeText(itemName) === "BUAH POTONG") continue;

    for (let d = startDay; d <= endDay; d++) {
      const varQtyCol = 6 + (d - 1) * 5;
      const varPctCol = 7 + (d - 1) * 5;
      const lampCol = 8 + (d - 1) * 5;

      if (lampCol >= data[r].length) break;

      const varQty = toNumberOrNull(data[r][varQtyCol]);
      const varPct = parsePercentDisplay_(disp[r][varPctCol]);
      const lamp = String(disp[r][lampCol] || data[r][lampCol] || "").trim();
      const isRed = lamp.indexOf("🔴") > -1;

      if (lamp.indexOf("⚪") > -1) continue;                      // lampu putih diabaikan
      if (varQty === null || varPct === null) continue;
      if (isRed && varQty === 0 && varPct === 0) continue;       // barang baru datang
      if (varPct === 0) continue;                                // persentase 0%
      if (Math.abs(varPct) === 100) continue;                    // persentase 100%

      // Temuan: Qty > 0 (surplus, meski tidak merah) ATAU (merah DAN |%| > 6%)
      const isFinding = varQty > 0 || (isRed && Math.abs(varPct) > 6);

      if (isFinding) {
        if (!itemMap[itemName]) {
          const priceInfo = lookupItemPrice(itemName, "BUAH POTONG", priceMap || {});
          itemMap[itemName] = {
            item: itemName, uom: uom, redDays: [], totalShrinkageQty: 0,
            totalLossRp: 0, _price: priceInfo,
            priceFound: !!priceInfo,
            priceLabel: priceInfo ? (formatRupiah(priceInfo.price) + "/" + priceInfo.rawUom) : "Harga COGS tidak ditemukan",
            uomWarning: ""
          };
        }
        const it = itemMap[itemName];
        it.redDays.push(d);
        it.totalShrinkageQty += varQty;
      }
    }
  }

  // Estimasi nilai per item = |akumulasi selisih susut| x harga
  Object.keys(itemMap).forEach(function(k) {
    const it = itemMap[k];
    it.totalShrinkageQty = roundQty_(it.totalShrinkageQty);
    it.totalLossRp = netLossRp_(it, it.totalShrinkageQty, it.uom);
    result.grandTotalLossRp += it.totalLossRp;
  });

  result.summaryItems = Object.keys(itemMap).map(function(k) { delete itemMap[k]._price; return itemMap[k]; })
    .sort(function(a, b) {
      if (b.redDays.length !== a.redDays.length) return b.redDays.length - a.redDays.length;
      return b.totalLossRp - a.totalLossRp;
    });
  return result;
}

/**
 * ============================================================================
 * 5. KITCHEN SUPPLIES - SO
 * ============================================================================
 */
function analyzeKitchenSupplies(ss, startDay, endDay) {
  const sheet = getSheetCaseInsensitive(ss, "Kitchen Supplies - SO");
  const result = { issues: [] };
  if (!sheet) return result;

  const data = getWideValues_(sheet, 3, 7 + (startDay - 1) * 3, 8 + (endDay - 1) * 3);
  for (let r = 3; r < data.length; r++) {
    const itemName = String(data[r][1] || "").trim();
    const uom = String(data[r][2] || "").trim();
    if (!itemName || normalizeText(itemName) === "KITCHEN SUPPLIES") continue;

    for (let d = startDay; d <= endDay; d++) {
      const endStockCol = 7 + (d - 1) * 3;
      const usageCol = 8 + (d - 1) * 3;

      if (usageCol >= data[r].length) break;

      const endStock = toNumberOrNull(data[r][endStockCol]);
      const usage = toNumberOrNull(data[r][usageCol]);

      if (usage !== null && usage < 0) {
        result.issues.push({
          date: d, item: itemName, uom: uom,
          endStock: endStock !== null ? endStock : "-",
          usage: usage,
          issue: "Minus Usage (" + usage + " " + uom + ") - Indikasi kesalahan input SO / In"
        });
      } else if (endStock !== null && endStock < 0) {
        result.issues.push({
          date: d, item: itemName, uom: uom,
          endStock: endStock,
          usage: usage !== null ? usage : "-",
          issue: "Ending Stock Minus (" + endStock + " " + uom + ")"
        });
      }
    }
  }
  return result;
}

/**
 * ============================================================================
 * 6. FINDING (CLEAR - ADJUSTMENT & NOT CLEAR)
 * ============================================================================
 */
// Kolom header dicocokkan tanpa peduli spasi/tanda baca ("FOLLOW-UP" = "FOLLOW UP" = "FollowUp")
function findHeaderLoose_(headers, name) {
  const t = compactKey_(name);
  const hs = headers.map(compactKey_);
  for (let i = 0; i < hs.length; i++) if (hs[i] === t) return i;
  for (let i = 0; i < hs.length; i++) if (hs[i] && hs[i].indexOf(t) === 0) return i;
  return -1;
}

// Baris header = baris pertama (dari 15 baris teratas) yang punya kolom STORE dan STATUS
function findFindingHeaderRow_(data) {
  for (let r = 0; r < Math.min(15, data.length); r++) {
    if (findHeaderLoose_(data[r], "STORE") > -1 && findHeaderLoose_(data[r], "STATUS") > -1) return r;
  }
  return -1;
}

// Tanggal di file Finding: Date, angka serial Sheets, "3", "03/12/2026", "2026-12-03", "3 Desember 2026"
function findingDay_(val) {
  if (val instanceof Date && !isNaN(val)) return val.getDate();
  if (typeof val === "number") {
    if (val >= 1 && val <= 31) return Math.floor(val);
    if (val > 31) { const d = new Date(Math.round((val - 25569) * 86400000)); return isNaN(d) ? null : d.getUTCDate(); }
    return null;
  }
  const s = String(val || "").trim();
  if (!s) return null;
  let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (m) return parseInt(m[3], 10);
  m = s.match(/(\d{1,2})/);
  if (m) { const n = parseInt(m[1], 10); return n >= 1 && n <= 31 ? n : null; }
  return null;
}

// Klasifikasi status: CLEAR + ADJUSTMENT, atau NOT CLEAR. Penulisan dibuat longgar
// ("Clear", "CLEAR ", "Adjustment Stock", "ADJ", "CLEAR - ADJUSTMENT" dalam satu kolom, dll.)
function findingType_(statusText, followUpText) {
  const st = compactKey_(statusText);
  const fu = compactKey_(followUpText);
  if (st.indexOf("NOTCLEAR") === 0 || st.indexOf("BELUMCLEAR") === 0 || st.indexOf("UNCLEAR") === 0) return "NOT_CLEAR";
  if (st.indexOf("CLEAR") !== 0) return null;
  const both = st + " " + fu;
  if (/NOADJ|NONADJ|TANPAADJ|TIDAKADJ/.test(both)) return null;
  if (both.indexOf("ADJ") > -1) return "ADJUSTMENT";
  return null;
}

function readFindingSheet_(sheet, out) {
  const data = sheet.getDataRange().getValues();
  const hr = findFindingHeaderRow_(data);
  if (hr === -1) return false;
  const headers = data[hr];

  const idxDate = findHeaderLoose_(headers, "DATA DATE");
  const idxDue = findHeaderLoose_(headers, "DUE DATE");
  const idxStore = findHeaderLoose_(headers, "STORE");
  const idxKlasifikasi = findHeaderLoose_(headers, "KLASIFIKASI");
  const idxSheet = findHeaderLoose_(headers, "FINDING SHEET");
  const idxItem = findHeaderLoose_(headers, "ITEM");
  const idxStatus = findHeaderLoose_(headers, "STATUS");
  const idxFollowUp = findHeaderLoose_(headers, "FOLLOW UP");

  for (let i = hr + 1; i < data.length; i++) {
    const rowStatus = normalizeText(data[i][idxStatus]);
    const rowFollowUp = idxFollowUp !== -1 ? normalizeText(data[i][idxFollowUp]) : "";
    const type = findingType_(rowStatus, rowFollowUp);
    if (!type) continue;

    out.rows.push({
      store: norm_(data[i][idxStore]),
      date: idxDate !== -1 ? (findingDay_(data[i][idxDate]) || String(data[i][idxDate] || "-")) : "-",
      dueDate: idxDue !== -1 ? (findingDay_(data[i][idxDue]) || String(data[i][idxDue] || "-")) : "-",
      sheet: idxSheet !== -1 ? (normalizeText(data[i][idxSheet]) || "LAINNYA") : "LAINNYA",
      klasifikasi: idxKlasifikasi !== -1 ? (normalizeText(data[i][idxKlasifikasi]) || "-") : "-",
      item: idxItem !== -1 ? (String(data[i][idxItem] || "").trim() || "-") : "-",
      status: rowStatus,
      followUp: rowFollowUp,
      type: type
    });
  }
  return true;
}

function getFindingRows_(year, monthIdx) {
  const ff = resolveFindingFile_(year, monthIdx);
  const cache = CacheService.getScriptCache();
  const key = "FD3_" + ff.id;

  const hit = cacheGetBig_(cache, key);
  if (hit) {
    try { return JSON.parse(hit); } catch (e) {}
  }

  const masterSs = SpreadsheetApp.openById(ff.id);
  const out = { rows: [], notes: [], file: ff.name, sheetsRead: [] };

  // Sheet sesuai CONFIG.FINDING_SHEETS; bila tidak ada satu pun, baca semua sheet yang punya kolom STORE & STATUS
  CONFIG.FINDING_SHEETS.forEach(function(sheetName) {
    const sheet = getSheetCaseInsensitive(masterSs, sheetName) || getSheetCaseInsensitive(masterSs, sheetName.trim());
    if (!sheet) { out.notes.push("Sheet '" + sheetName + "' tidak ditemukan."); return; }
    if (readFindingSheet_(sheet, out)) out.sheetsRead.push(sheet.getName());
    else out.notes.push("Kolom STORE/STATUS tidak ditemukan di sheet '" + sheetName + "'.");
  });
  if (out.sheetsRead.length === 0) {
    masterSs.getSheets().forEach(function(sh) {
      if (readFindingSheet_(sh, out)) out.sheetsRead.push(sh.getName());
    });
  }

  cachePutBig_(cache, key, JSON.stringify(out), 300);
  return out;
}

// Cache Apps Script maks. ~100KB per entri; data finding yang besar dipecah per potongan
// (sebelumnya gagal tersimpan diam-diam sehingga file Finding dibaca ulang untuk setiap store).
function cachePutBig_(cache, key, str, ttl) {
  try {
    const CH = 90000, n = Math.ceil(str.length / CH), pack = {};
    for (let i = 0; i < n; i++) pack[key + "_" + i] = str.substr(i * CH, CH);
    pack[key] = String(n);
    cache.putAll(pack, ttl);
  } catch (e) {}
}

function cacheGetBig_(cache, key) {
  try {
    const head = cache.get(key);
    if (!head) return null;
    const n = parseInt(head, 10);
    if (isNaN(n) || n < 1) return head;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + "_" + i);
    const got = cache.getAll(keys);
    let out = "";
    for (let i = 0; i < n; i++) {
      if (got[keys[i]] == null) return null;
      out += got[keys[i]];
    }
    return out;
  } catch (e) { return null; }
}

function countBy_(arr, keyFn) {
  const m = {};
  arr.forEach(function(x) {
    const k = keyFn(x);
    m[k] = (m[k] || 0) + 1;
  });
  return Object.keys(m).map(function(k) { return { name: k, count: m[k] }; })
    .sort(function(a, b) { return b.count - a.count || (a.name < b.name ? -1 : 1); });
}

function getStoreFindings(storeName, year, monthIdx, startDay, endDay) {
  const result = { storeName: storeName, startDay: startDay, endDay: endDay, items: [], sheets: [], adjustment: 0, notClear: 0, note: "", file: "" };

  let pack;
  try {
    pack = getFindingRows_(year, monthIdx);
  } catch (e) {
    result.note = "Gagal membuka file Finding: " + e.message;
    return result;
  }
  result.file = pack.file || "";

  let noDate = 0;
  const mine = pack.rows.filter(function(r) {
    if (!findingStoreMatches_(r.store, storeName)) return false;
    if (typeof r.date !== "number") { noDate++; return false; }
    return r.date >= startDay && r.date <= endDay;
  });

  mine.forEach(function(r) {
    if (r.type === "ADJUSTMENT") result.adjustment++; else result.notClear++;
    result.items.push({
      date: r.date, dueDate: r.dueDate, sheet: r.sheet,
      klasifikasi: r.klasifikasi, item: r.item, status: r.status, followUp: r.followUp
    });
  });

  const bySheet = {};
  mine.forEach(function(r) {
    if (!bySheet[r.sheet]) bySheet[r.sheet] = [];
    bySheet[r.sheet].push(r);
  });

  result.sheets = Object.keys(bySheet).map(function(sn) {
    const rows = bySheet[sn];
    return {
      sheet: sn,
      total: rows.length,
      adjustment: rows.filter(function(r) { return r.type === "ADJUSTMENT"; }).length,
      notClear: rows.filter(function(r) { return r.type === "NOT_CLEAR"; }).length,
      klasifikasi: countBy_(rows, function(r) { return r.klasifikasi; }),
      items: countBy_(rows, function(r) { return r.item; })
    };
  }).sort(function(a, b) { return b.total - a.total; });

  result.note = pack.notes.join(" ") + (noDate > 0 ? (pack.notes.length ? " " : "") + noDate + " temuan tanpa DATA DATE valid tidak dihitung." : "");
  return result;
}

/**
 * Pengelompokan item per jenis/kategori untuk tampilan laporan (hanya tampilan, bukan perhitungan).
 * Urutan: Buah Potong, Buah Frozen, Cemilan, Product Development, lalu kategori lain.
 */
function categoryLabel_(cat) {
  const c = String(cat || "").trim().toUpperCase();
  if (c === "NEW PRODUCT DEVELOPMENT" || c === "PRODUCT DEVELOPMENT") return "Product Development";
  if (!c) return "Lainnya";
  return c.toLowerCase().replace(/\b[a-z]/g, function(m) { return m.toUpperCase(); });
}

function groupByCategory_(items) {
  const order = ["Buah Potong", "Buah Frozen", "Cemilan", "Product Development"];
  const map = {};
  items.forEach(function(x) {
    const lb = categoryLabel_(x.category);
    if (!map[lb]) map[lb] = [];
    map[lb].push(x);
  });
  const keys = Object.keys(map).sort(function(a, b) {
    const ia = order.indexOf(a), ib = order.indexOf(b);
    const ra = ia < 0 ? 99 : ia, rb = ib < 0 ? 99 : ib;
    if (ra !== rb) return ra - rb;
    return a < b ? -1 : (a > b ? 1 : 0);
  });
  return keys.map(function(k) { return { label: k, items: map[k] }; });
}

/**
 * ============================================================================
 * 7. PENYUSUN SECTION STATEMENT (dirakit ulang di browser sesuai filter)
 * ============================================================================
 */
function buildSections_(ctx) {
  const sections = {};

  // --- In, TITO (hanya ADJUST BY CC & NOT CLEAR)
  (function() {
    const L = [];
    const t = ctx.inTito;
    if (t.issues.length === 0) {
      L.push("   - Seluruh transaksi IN dan TITO (" + t.totalTx + " transaksi) berstatus CLEAR (tidak ditemukan indikator ADJUST BY CC maupun NOT CLEAR).");
    } else {
      L.push("   - Dari " + t.totalTx + " transaksi, ditemukan " + t.issues.length + " transaksi dengan indikator ADJUST BY CC / NOT CLEAR:");
      t.issues.slice(0, 6).forEach(function(it) {
        L.push("     • Tgl " + it.date + " | " + it.kategori + " - " + it.item + " (" + it.qty + " " + it.uom + ") -> " + it.issue);
      });
      if (t.issues.length > 6) L.push("     • ...dan " + (t.issues.length - 6) + " transaksi lainnya.");
      if (t.estimatedLoss > 0) L.push("   - Estimasi nilai persediaan terdampak (ADJUST BY CC / NOT CLEAR): " + formatRupiah(t.estimatedLoss) + ".");
    }
    sections.inTito = { title: "Verifikasi Mutasi & Penerimaan Barang (In, TITO)", lines: L };
  })();

  // --- Waste
  (function() {
    const L = [];
    const w = ctx.waste;
    if (w.totalEntries === 0) {
      L.push("   - Tidak terdapat pencatatan waste pada periode ini.");
    } else if (w.issues.length === 0) {
      L.push("   - Tercatat " + w.totalEntries + " entri waste dan seluruhnya telah dilengkapi evidence valid serta berstatus CLEAR.");
    } else {
      L.push("   - Dari " + w.totalEntries + " entri waste, terdapat " + w.issues.length + " item yang memerlukan penyesuaian / belum valid:");
      w.issues.slice(0, 5).forEach(function(x) {
        L.push("     • Tgl " + x.date + " | " + x.item + " (" + x.qty + " " + x.uom + ", " + x.remark + ") -> " + x.issue);
      });
      if (w.issues.length > 5) L.push("     • ...dan " + (w.issues.length - 5) + " entri lainnya.");
    }
    sections.waste = { title: "Pengendalian Waste (Waste Management)", lines: L };
  })();

  // --- Process - Management
  (function() {
    const L = [];
    const p = ctx.process;
    if (p.totalEntries === 0) {
      L.push("   - Tidak terdapat inputan proses pada periode ini.");
    } else if (p.issues.length === 0) {
      L.push("   - Tercatat " + p.totalEntries + " inputan proses dan seluruhnya berstatus CLEAR (tidak ditemukan indikator ADJUST BY CC maupun NOT CLEAR).");
    } else {
      L.push("   - Dari " + p.totalEntries + " inputan proses, ditemukan " + p.issues.length + " inputan dengan indikator ADJUST BY CC / NOT CLEAR (ADJUST BY CC: " +
        p.adjustCount + " | NOT CLEAR: " + p.notClearCount + "):");
      p.issues.slice(0, 6).forEach(function(x) {
        const hasil = (x.hasilQty !== "-" && x.hasilQty !== "") ? (" -> hasil " + x.hasilQty + (x.uom2 ? " " + x.uom2 : "")) : "";
        L.push("     \u2022 Tgl " + x.date + " | " + x.kategori + " - " + x.item + " (proses " + x.procQty + " " + x.uom + hasil + ") -> " + x.issue);
      });
      if (p.issues.length > 6) L.push("     \u2022 ...dan " + (p.issues.length - 6) + " inputan lainnya.");
    }
    sections.process = { title: "Pengendalian Proses Produksi (Process - Management)", lines: L };
  })();

  // --- Variance
  (function() {
    const L = [];
    const v = ctx.variance;
    if (v.summaryItems.length === 0) {
      L.push("   - Pemakaian bahan baku aktual terhadap standar berada dalam batas toleransi (tidak ada temuan variance).");
    } else {
      L.push("   - Terdapat " + v.summaryItems.length + " item bahan baku dengan deviasi di luar toleransi dengan estimasi total kerugian/selisih sistem sebesar " +
        formatRupiah(v.grandTotalLossRp) + " (Lebih Pakai: " + formatRupiah(v.grandOveruseRp) + " | Selisih Sistem: " + formatRupiah(v.grandUnderuseRp) + "):");
      // Dikelompokkan per jenis: {n}.1 Buah Potong, {n}.2 Buah Frozen, {n}.3 Cemilan, {n}.4 Product Development
      const groups = groupByCategory_(v.summaryItems);
      groups.forEach(function(g, gi) {
        L.push("   {n}." + (gi + 1) + " " + g.label + " (" + g.items.length + " item)");
        g.items.forEach(function(x) {
          const rpTxt = x.priceFound ? (" | Kerugian: " + formatRupiah(x.totalLossRp)) : "";
          L.push("     \u2022 " + x.item + ": Temuan " + x.redDays.length + "x (Tgl: " + x.redDays.join(", ") + "), akumulasi selisih " + x.totalVariance.toFixed(2) + " " + x.uom + rpTxt + ".");
        });
      });
    }
    sections.variance = { title: "Efisiensi Pemakaian Bahan Baku (Variance Usage)", lines: L };
  })();

  // --- Penyusutan
  (function() {
    const L = [];
    const p = ctx.penyusutan;
    if (p.summaryItems.length === 0) {
      L.push("   - Tingkat penyusutan proses potong berada dalam standar rendemen yang ditetapkan.");
    } else {
      L.push("   - Terdapat " + p.summaryItems.length + " item buah potong dengan temuan penyusutan (surplus / susut > 6%)" +
        (p.grandTotalLossRp > 0 ? " dengan estimasi nilai penyusutan sebesar " + formatRupiah(p.grandTotalLossRp) : "") + ":");
      p.summaryItems.slice(0, 5).forEach(function(x) {
        const rpTxt = (x.priceFound && x.totalLossRp > 0) ? (" | Nilai: " + formatRupiah(x.totalLossRp)) : "";
        L.push("     • " + x.item + ": Temuan sebanyak " + x.redDays.length + "x (Tgl: " + x.redDays.join(", ") + "), total selisih susut " + x.totalShrinkageQty.toFixed(2) + " " + x.uom + rpTxt + ".");
      });
      if (p.summaryItems.length > 5) L.push("     • ...dan " + (p.summaryItems.length - 5) + " item lainnya. (Terlampir)");
    }
    sections.penyusutan = { title: "Monitoring Penyusutan Bahan Baku (Shrinkage)", lines: L };
  })();

  // --- Kitchen Supplies
  (function() {
    const L = [];
    const k = ctx.kitchen;
    if (k.issues.length === 0) {
      L.push("   - Pencatatan penggunaan dan ending stock Kitchen Supplies terpantau wajar tanpa anomali minus.");
    } else {
      L.push("   - Ditemukan " + k.issues.length + " anomali pencatatan Kitchen Supplies:");
      k.issues.slice(0, 5).forEach(function(x) {
        L.push("     • Tgl " + x.date + " | " + x.item + " -> " + x.issue);
      });
      if (k.issues.length > 5) L.push("     • ...dan " + (k.issues.length - 5) + " anomali lainnya.");
    }
    sections.kitchen = { title: "Pengendalian Perlengkapan Operasional (Kitchen Supplies - SO)", lines: L };
  })();

  // --- Finding (dikelompokkan per Finding Sheet > Klasifikasi > Item)
  (function() {
    const L = [];
    const f = ctx.openFindings;
    if (f.note) L.push("   - Catatan Sistem: " + f.note);
    if (f.items.length === 0) {
      if (!f.note) L.push("   - Store " + f.storeName + " tidak memiliki temuan finding berstatus CLEAR - ADJUSTMENT maupun NOT CLEAR pada periode Data Date Tgl " + f.startDay + " s.d. " + f.endDay + ".");
    } else {
      L.push("   - Store " + f.storeName + " terdapat " + f.items.length + " temuan finding pada periode Data Date Tgl " + f.startDay + " s.d. " + f.endDay + " (CLEAR - ADJUSTMENT: " + f.adjustment +
             " | NOT CLEAR: " + f.notClear + "), yaitu:");
      f.sheets.forEach(function(s, si) {
        const n = si + 1;
        L.push(n + ". Sheet " + s.sheet + ": " + s.total + " temuan (CLEAR - ADJUSTMENT: " + s.adjustment +
               " | NOT CLEAR: " + s.notClear + ")");
        L.push("   " + n + ".1 Klasifikasi (" + s.klasifikasi.length + ")");
        s.klasifikasi.forEach(function(k) {
          L.push("     \u2022 " + k.name + ": " + k.count + " temuan");
        });
        L.push("   " + n + ".2 Item (" + s.items.length + ")");
        s.items.slice(0, 8).forEach(function(it) {
          L.push("     \u2022 " + it.name + ": " + it.count + "x");
        });
        const rest = s.items.length - 8;
        if (rest > 0) L.push("     \u2022 ...dan " + rest + " item lainnya. (Terlampir)");
      });
    }
    sections.finding = { title: "STATUS REKAP FINDING", lines: L };
  })();

  // --- Root cause (hanya muncul jika aspek terkait dipilih & ada temuan)
  const rca = {
    points: [
      {
        keys: ["inTito", "kitchen"],
        hasIssue: ctx.inTito.issues.length > 0 || ctx.kitchen.issues.length > 0,
        text: "- Aspek Administrasi & Mutasi: Adanya transaksi penerimaan barang (In, TITO) dengan indikator ADJUST BY CC atau NOT CLEAR, serta ketidakakuratan Stock Opname harian, menyebabkan distorsi saldo sistem (sistem minus/surplus semu) dan berisiko menimbulkan kerugian selisih barang terhadap Surat Jalan."
      },
      {
        keys: ["process"],
        hasIssue: ctx.process.issues.length > 0,
        text: "- Aspek Proses Produksi: Inputan proses (Process - Management) dengan indikator ADJUST BY CC atau NOT CLEAR menunjukkan pencatatan qty proses / hasil yang belum sesuai, sehingga yield produksi tidak dapat divalidasi dan berpotensi menutupi selisih bahan baku."
      },
      {
        keys: ["variance", "penyusutan"],
        hasIssue: ctx.variance.summaryItems.length > 0 || ctx.penyusutan.summaryItems.length > 0,
        text: "- Aspek Operasional & Produksi: Tingginya frekuensi temuan Variance Usage dan Penyusutan mengindikasikan ketidakdisiplinan takaran resep (over-portioning), proses trimming/potong buah yang tidak sesuai standar rendemen, atau potensi kehilangan stok yang tidak tercatat."
      },
      {
        keys: ["waste"],
        hasIssue: ctx.waste.issues.length > 0,
        text: "- Aspek Pengendalian Waste: Pencatatan waste tanpa bukti foto valid atau dengan status penyesuaian menghambat validasi beban kerusakan produk."
      }
    ],
    finance: "- Dampak Finansial: Jika penyimpangan di atas tidak segera dikoreksi, selisih stok akan terakumulasi menjadi pembengkakan beban pokok penjualan (COGS Overrun) dan menggerus margin keuntungan store (Margin Erosion).",
    none: "- Tidak ditemukan indikasi kebocoran biaya yang signifikan pada aspek yang dipilih. Kedisiplinan pencatatan harian perlu dipertahankan."
  };

  const rekom = [
    { keys: ["finding"], text: "Store Manager wajib menyelesaikan seluruh tunggakan finding (NOT CLEAR) beserta lampiran evidence yang valid sebelum melewati batas Due Date, serta mencegah pengulangan temuan yang telah diselesaikan melalui ADJUSTMENT." },
    { keys: ["inTito"], text: "Melakukan verifikasi ulang kesesuaian fisik vs Surat Jalan pada setiap transaksi In, TITO yang berstatus ADJUST BY CC maupun NOT CLEAR agar segera terselesaikan." },
    { keys: ["waste"], text: "Memastikan setiap pencatatan waste dilengkapi foto evidence yang valid dan status CLEAR sebelum akhir hari operasional." },
    { keys: ["process"], text: "Memastikan setiap inputan proses (Process Qty dan Hasil Qty) dicatat akurat sesuai fisik dan diselesaikan hingga berstatus CLEAR, terutama inputan ADJUST BY CC maupun NOT CLEAR." },
    { keys: ["variance", "penyusutan"], text: "Memperketat pengawasan takaran saji (recipe compliance) dan proses pemotongan buah pada item dengan temuan berulang." },
    { keys: ["kitchen"], text: "Memperbaiki input Stock Opname dan penerimaan Kitchen Supplies agar tidak terjadi usage atau ending stock minus." }
  ];

  return { sections: sections, rca: rca, rekom: rekom };
}

/**
 * ============================================================================
 * EXPORT PDF (HTML -> PDF di server). Word dibuat langsung di browser.
 * ============================================================================
 */
function exportPdf(html, fileName) {
  const safe = String(fileName || "Statement").replace(/[^\w\-]+/g, "_").substring(0, 80);
  // Logo disisipkan di server (bukan dikirim dari browser) agar payload kecil dan gambar ikut ter-render
  if (html.indexOf("@@LOGO@@") > -1) {
    const uri = getLogoDataUri();
    const tag = uri ? '<img src="' + uri + '" width="90" alt="Logo"/>' : "";
    html = html.split("@@LOGO@@").join(tag);
  }
  const blob = Utilities.newBlob(html, "text/html", safe + ".html").getAs("application/pdf");
  return { name: safe + ".pdf", base64: Utilities.base64Encode(blob.getBytes()) };
}


/**
 * Export Word (HTML .doc) dengan logo disisipkan di server.
 * Menggunakan penanda @@LOGO@@ agar sumber logo sama dengan export PDF.
 */
function exportWordFile(html, fileName) {
  const safe = String(fileName || "Statement").replace(/[^\w\-]+/g, "_").substring(0, 80);
  if (html.indexOf("@@LOGO@@") > -1) {
    const uri = getLogoDataUri();
    const tag = uri
      ? '<img src="' + uri + '" width="90" style="width:90px;" alt="Logo"/>'
      : "";
    html = html.split("@@LOGO@@").join(tag);
  }
  const blob = Utilities.newBlob("\ufeff" + html, "application/msword", safe + ".doc");
  return { name: safe + ".doc", base64: Utilities.base64Encode(blob.getBytes()) };
}

/**
 * ============================================================================
 * HELPER
 * ============================================================================
 */
/**
 * Pengganti sheet.getDataRange().getValues() untuk sheet harian yang lebar.
 * Hanya membaca kolom 1..fixedCols dan kolom firstCol0..lastCol0 (indeks 0-based).
 */
function getWideValues_(sheet, fixedCols, firstCol0, lastCol0, useDisplay) {
  const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return useDisplay ? sheet.getDataRange().getDisplayValues() : sheet.getDataRange().getValues();
  const fixed = Math.min(fixedCols, lastCol);
  const from1 = Math.max(firstCol0 + 1, fixed + 1);
  const to1 = Math.min(lastCol, lastCol0 + 1);
  const A0 = sheet.getRange(1, 1, lastRow, fixed);
  const A = useDisplay ? A0.getDisplayValues() : A0.getValues();
  let B = null;
  if (from1 <= to1) {
    const B0 = sheet.getRange(1, from1, lastRow, to1 - from1 + 1);
    B = useDisplay ? B0.getDisplayValues() : B0.getValues();
  }
  const out = new Array(lastRow);
  for (let r = 0; r < lastRow; r++) {
    const row = new Array(lastCol);
    for (let c = 0; c < lastCol; c++) row[c] = "";
    for (let c = 0; c < fixed; c++) row[c] = A[r][c];
    if (B) for (let c = 0; c < B[r].length; c++) row[from1 - 1 + c] = B[r][c];
    out[r] = row;
  }
  return out;
}

function getExpandedColumnValues(sheet, colIndex1Based, numRows) {
  if (numRows <= 0) return [];
  const range = sheet.getRange(1, colIndex1Based, numRows, 1);
  const values = range.getValues().map(function(row) { return row[0]; });
  const merges = range.getMergedRanges();

  for (let m = 0; m < merges.length; m++) {
    const merge = merges[m];
    const startRow = merge.getRow() - 1;
    const endRow = Math.min(startRow + merge.getNumRows(), numRows);
    const topValue = (merge.getColumn() === colIndex1Based)
      ? values[startRow]
      : sheet.getRange(merge.getRow(), merge.getColumn()).getValue();
    for (let r = startRow; r < endRow; r++) values[r] = topValue;
  }
  return values;
}

const _sheetsMemo_ = {};
function getSheetCaseInsensitive(spreadsheet, name) {
  const id = spreadsheet.getId();
  if (!_sheetsMemo_[id]) {
    _sheetsMemo_[id] = spreadsheet.getSheets().map(function(sh) { return { n: sh.getName().toLowerCase(), sh: sh }; });
  }
  const list = _sheetsMemo_[id], target = name.toLowerCase();
  for (let i = 0; i < list.length; i++) {
    if (list[i].n === target) return list[i].sh;
  }
  return null;
}

function findHeaderIndex(headers, targetName) {
  const target = targetName.replace(/\s+/g, ' ').trim().toUpperCase();
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i] || "").replace(/\s+/g, ' ').trim().toUpperCase();
    if (h === target) return i;
  }
  return -1;
}

function extractDayNumber(val) {
  if (val instanceof Date && !isNaN(val)) return val.getDate();
  const num = parseInt(String(val || "").trim(), 10);
  return isNaN(num) ? null : num;
}

function normalizeText(value) {
  return String(value === null || value === undefined ? "" : value).trim().replace(/\s+/g, " ").toUpperCase();
}

function toNumberOrNull(value) {
  if (value === "" || value === null || value === undefined) return null;
  if (typeof value === "number") return isFinite(value) ? value : null;
  const parsed = Number(String(value).replace(",", ".").trim());
  return isFinite(parsed) ? parsed : null;
}

/**
 * ============================================================================
 * HELPER HARGA COGS & KONVERSI SATUAN (SHEET IN, TITO KOLOM J, K, L)
 * ============================================================================
 */
const FALLBACK_UNIT_PRICES = {
  "RISOL MAYO": { name: "Risol Mayo", price: 2450, uom: "PCS", rawUom: "Pcs" },
  "BAKMIE": { name: "Bakmie", price: 10000, uom: "PCS", rawUom: "Pcs" },
  "SOSIS SOLO": { name: "Sosis Solo", price: 3000, uom: "PCS", rawUom: "Pcs" },
  "MIX BERRY": { name: "Mix Berry", price: 53500, uom: "KG", rawUom: "Kg" },
  "MIXBERRY": { name: "Mix Berry", price: 53500, uom: "KG", rawUom: "Kg" }
};

function buildPriceMapFromInTito(dataInTito) {
  const map = {};
  if (!dataInTito || dataInTito.length < 2) return map;

  for (let r = 1; r < dataInTito.length; r++) {
    const rawName = String(dataInTito[r][9] || "").trim(); // Kolom J: COGS
    const price = toNumberOrNull(dataInTito[r][10]);       // Kolom K: PRICE
    const rawUom = String(dataInTito[r][11] || "").trim(); // Kolom L: UOM.1

    if (!rawName || price === null || price <= 0) continue;

    map[normalizeItemPriceKey(rawName)] = {
      name: rawName,
      price: price,
      uom: normalizeText(rawUom),
      rawUom: rawUom || "-"
    };
  }
  return map;
}

function lookupItemPrice(itemName, category, priceMap) {
  const baseKey = normalizeItemPriceKey(itemName);
  const catUpper = normalizeText(category);

  if (catUpper.indexOf("BUAH POTONG") > -1) {
    const potongKey = normalizeItemPriceKey(itemName + " POTONG");
    if (priceMap[potongKey]) return priceMap[potongKey];
  }
  if (priceMap[baseKey]) return priceMap[baseKey];

  const keys = Object.keys(priceMap);
  for (let i = 0; i < keys.length; i++) {
    if (catUpper.indexOf("BUAH POTONG") > -1 && keys[i] === baseKey + " POTONG") return priceMap[keys[i]];
    if (keys[i].indexOf(baseKey) === 0 || baseKey.indexOf(keys[i]) === 0) return priceMap[keys[i]];
  }
  if (FALLBACK_UNIT_PRICES[baseKey]) return FALLBACK_UNIT_PRICES[baseKey];
  return null;
}

function convertQtyToPriceUom(qty, usageUomRaw, priceUomRaw, itemName) {
  const uFrom = normalizeText(usageUomRaw);
  const uTo = normalizeText(priceUomRaw);
  const key = normalizeItemPriceKey(itemName);

  if (!uTo || uFrom === uTo) return { ok: true, qty: qty };

  // Rendemen Tebu: 1 Kg Tebu = 0,4815 Liter Air Tebu
  if (key.indexOf("TEBU") > -1) {
    if ((uFrom === "LITER" || uFrom === "L") && uTo === "KG") return { ok: true, qty: qty / 0.4815 };
    if (uFrom === "ML" && uTo === "KG") return { ok: true, qty: (qty / 1000) / 0.4815 };
    if (uFrom === "KG" && (uTo === "LITER" || uTo === "L")) return { ok: true, qty: qty * 0.4815 };
  }

  // Jeruk Peras & Jeruk Sonkit: 1 Liter = 1 Kg (langsung dikalikan harga/Kg)
  if (key.indexOf("JERUK PERAS") > -1 || key.indexOf("JERUK SONKIT") > -1) {
    if ((uFrom === "LITER" || uFrom === "L") && uTo === "KG") return { ok: true, qty: qty };
    if (uFrom === "ML" && uTo === "KG") return { ok: true, qty: qty / 1000 };
    if (uFrom === "KG" && (uTo === "LITER" || uTo === "L")) return { ok: true, qty: qty };
  }

  // Berat: Gram <-> Kg
  if ((uFrom === "GRAM" || uFrom === "GR") && uTo === "KG") return { ok: true, qty: qty / 1000 };
  if (uFrom === "KG" && (uTo === "GRAM" || uTo === "GR")) return { ok: true, qty: qty * 1000 };

  // Volume: Ml <-> Liter
  if (uFrom === "ML" && (uTo === "LITER" || uTo === "L")) return { ok: true, qty: qty / 1000 };
  if ((uFrom === "LITER" || uFrom === "L") && uTo === "ML") return { ok: true, qty: qty * 1000 };

  // Isi per 1 Pack (Pcs)
  const packSizesPcs = {
    "PISANG": 40, "KULIT KEBAB": 20, "TAHU WALIK": 18, "ROTI": 17, "BAKSO": 50,
    "CIRENG": 20, "COMBRO PEDAS": 12, "OTAK OTAK": 10, "PEMPEK": 10,
    "RISOL MAYO": 10, "BAKMIE": 10, "SOSIS SOLO": 6
  };
  // Berat per 1 Pack (Gram) — seluruh Buah Frozen = 1.000 Gram (1 Kg)
  const packSizesGram = {
    "SINGKONG": 700,
    "KENTANG GORENG": 2000,
    "DAGING KELAPA": 500,
    "SIRSAK": 1000,
    "STRAWBERRY": 1000,
    "RASPBERRY": 1000,
    "BLACKBERRY": 1000,
    "MIX BERRY": 1000,
    "DURIAN": 1000,
    "MARKISA": 1000,
    "MANGGA FROZEN": 1000
  };

  if (uTo === "PACK") {
    if (uFrom === "PCS") {
      for (let k in packSizesPcs) {
        if (key.indexOf(k) > -1) return { ok: true, qty: qty / packSizesPcs[k] };
      }
    }
    if (uFrom === "GRAM" || uFrom === "GR" || uFrom === "KG") {
      const qtyInGram = (uFrom === "KG") ? (qty * 1000) : qty;
      for (let k2 in packSizesGram) {
        if (key.indexOf(k2) > -1) return { ok: true, qty: qtyInGram / packSizesGram[k2] };
      }
    }
  }

  return { ok: false, qty: qty };
}

function normalizeItemPriceKey(str) {
  return String(str || "")
    .replace(/\(.*?\)/g, "")
    .replace(/[^a-zA-Z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
}

function formatRupiah(num) {
  const n = Math.round(Number(num) || 0);
  return "Rp " + n.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
}

  return {
    getInitData: getInitData,
    getMonthList: getMonthList,
    getAvailableStores: getAvailableStores,
    warmFindingCache: warmFindingCache,
    generateWeeklyStatement: generateWeeklyStatement,
    getLogoDataUri: getLogoDataUri,
    exportPdf: exportPdf,
    getYearList: getYearList,
    refreshFileIndex: refreshFileIndex,
    exportWordFile: exportWordFile,
    testFinding: testFinding,
    testResolve: testResolve
  };
})();

function getInitData(preferMonthIdx) {
  return SR_Module.getInitData(preferMonthIdx);
}

function getMonthList(year, forceRefresh) {
  return SR_Module.getMonthList(year, forceRefresh);
}

function getAvailableStores(monthFolderId, forceRefresh) {
  return SR_Module.getAvailableStores(monthFolderId, forceRefresh);
}

function warmFindingCache(year, monthIdx) {
  return SR_Module.warmFindingCache(year, monthIdx);
}

function generateWeeklyStatement(storeName, startDate, endDate, periodLabel, monthFolderId, year, monthIdx) {
  return SR_Module.generateWeeklyStatement(storeName, startDate, endDate, periodLabel, monthFolderId, year, monthIdx);
}

function getLogoDataUri() {
  return SR_Module.getLogoDataUri();
}

function exportPdf(html, fileName) {
  return SR_Module.exportPdf(html, fileName);
}

function getYearList(forceRefresh) {
  return SR_Module.getYearList(forceRefresh);
}

function refreshFileIndex(monthFolderId) {
  return SR_Module.refreshFileIndex(monthFolderId);
}

function exportWordFile(html, fileName) {
  return SR_Module.exportWordFile(html, fileName);
}

function testFinding() {
  return SR_Module.testFinding();
}

function testResolve() {
  return SR_Module.testResolve();
}
