/**
 * ============================================================================
 * MODULE: PAC (Petty Cash Analytics & Control)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var PAC_Module = (function () {
// --- SOURCE: PAC/Code.gs ---
const FOLDER_ID = "16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK";
const CACHE_KEY_STORES = "JUS_ANTARA_STORE_LIST_V2";
const CACHE_TTL_SECONDS = 900; // 15 menit

const MONTH_DEFS = [
  { num: 1,  label: "Januari",   short: "Jan", keys: ["jan", "januari", "january"] },
  { num: 2,  label: "Februari",  short: "Feb", keys: ["feb", "februari", "february", "peb"] },
  { num: 3,  label: "Maret",     short: "Mar", keys: ["mar", "maret", "march"] },
  { num: 4,  label: "April",     short: "Apr", keys: ["apr", "april"] },
  { num: 5,  label: "Mei",       short: "Mei", keys: ["mei", "may"] },
  { num: 6,  label: "Juni",      short: "Jun", keys: ["jun", "juni", "june"] },
  { num: 7,  label: "Juli",      short: "Jul", keys: ["jul", "juli", "july"] },
  { num: 8,  label: "Agustus",   short: "Ags", keys: ["ags", "agu", "agst", "agustus", "aug", "august"] },
  { num: 9,  label: "September", short: "Sep", keys: ["sep", "sept", "september"] },
  { num: 10, label: "Oktober",   short: "Okt", keys: ["okt", "oct", "oktober", "october"] },
  { num: 11, label: "November",  short: "Nov", keys: ["nov", "november", "nop", "nopember"] },
  { num: 12, label: "Desember",  short: "Des", keys: ["des", "dec", "desember", "december"] }
];

const EXCLUDED_SHEETS = ["opening", "rekap", "summary", "master", "template", "db", "config", "referensi"];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("PAC — Petty cash Analytics & Control")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Mengambil daftar file dari folder Drive & mengekstrak nama store saja
 */
function getStoreList(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEY_STORES);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {}
    }
  }

  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  const stores = [];

  while (files.hasNext()) {
    const file = files.next();
    const rawName = file.getName();
    let storeName = rawName
      .replace(/^\d+\.\s*/i, "")
      .replace(/^LAPORAN\s+CASH\s*(JA)?\s*[-–:]\s*/i, "")
      .trim();

    stores.push({
      id: file.getId(),
      storeName: storeName || rawName,
      originalFileName: rawName
    });
  }

  stores.sort((a, b) => a.storeName.localeCompare(b.storeName));

  try {
    cache.put(CACHE_KEY_STORES, JSON.stringify(stores), CACHE_TTL_SECONDS);
  } catch (e) {}

  return stores;
}

/**
 * Deteksi nama & urutan bulan secara dinamis dari nama sheet, judul periode, atau tanggal baris
 */
function detectMonthInfo(sheetName, bannerText, sampleDateText) {
  const candidates = [sheetName, bannerText, sampleDateText];

  for (const raw of candidates) {
    if (!raw) continue;
    const clean = String(raw).toLowerCase().replace(/[^a-z\s]/g, " ").trim();
    const tokens = clean.split(/\s+/);

    for (const token of tokens) {
      if (token.length < 3) continue;
      for (const m of MONTH_DEFS) {
        if (m.keys.includes(token) || m.keys.some(k => k.length >= 3 && token.startsWith(k))) {
          return { num: m.num, label: m.label, short: m.short };
        }
      }
    }
  }

  return { num: 99, label: sheetName, short: sheetName.substring(0, 4) };
}

/**
 * Konversi string nominal ke angka murni
 */
function parseNumber(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  if (!val) return 0;
  let str = String(val).replace(/rp/gi, "").trim();
  if (!str || str === "-") return 0;
  str = str.replace(/,/g, "");
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

/**
 * Baca isi kolom Tanggal dalam berbagai format -> { day, month, year } atau null.
 * Contoh: 12/1/2026, 1/12/2026, 2026-12-01, 01122026, "1 Des", "Des 1, 2026", "Selasa, 1/12", "tgl 1",
 * sel bertipe tanggal, dan angka serial tanggal.
 * tabMonth = bulan dari nama tab, dipakai untuk menentukan mana hari & mana bulan.
 */
function readDate(value, text, tabMonth, timeZone) {
  const make = (day, month, year) =>
    (day >= 1 && day <= 31) ? { day: day, month: (month >= 1 && month <= 12) ? month : null, year: year || null } : null;

  // dua angka yang urutannya belum pasti: a/b
  const pair = (a, b, year) => {
    if (b === undefined) return make(a, null, year);
    if (a === tabMonth && b !== tabMonth) return make(b, a, year); // bulan/hari
    if (b > 12 && a <= 12) return make(b, a, year);                // pasti bulan/hari
    return make(a, b, year);                                       // hari/bulan
  };
  const fullYear = y => !y ? null : (y.length === 2 ? 2000 + Number(y) : Number(y));
  const monthOf = word => {
    const found = MONTH_DEFS.find(x => x.keys.includes(word));
    return found ? found.num : null;
  };

  // sel bertipe tanggal, atau angka serial tanggal
  let date = value;
  let zone = timeZone;
  if (typeof value === "number" && value > 30000 && value < 80000) {
    date = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
    zone = "UTC";
  }
  if (date instanceof Date && !isNaN(date.getTime())) {
    const p = Utilities.formatDate(date, zone, "d/M/yyyy").split("/").map(Number);
    return pair(p[0], p[1], p[2]);
  }

  const t = String(text || "").toLowerCase().trim()
    .replace(/^['"`]+/, "")
    .replace(/^(senin|selasa|rabu|kamis|jum['’`]?at|sabtu|minggu|ahad|monday|tuesday|wednesday|thursday|friday|saturday|sunday|sen|sel|rab|kam|jum|sab|min|mon|tue|wed|thu|fri|sat|sun)\b[\s,.]*/, "")
    .replace(/^(tanggal|tgl)\b[\s.:]*/, "");

  let m = t.match(/^(\d{4})\s*[\/\\\-.]\s*(\d{1,2})\s*[\/\\\-.]\s*(\d{1,2})/); // tahun di depan
  if (m) return pair(Number(m[3]), Number(m[2]), Number(m[1]));

  m = t.match(/^(\d{2})(\d{2})(\d{4})$/); // tanpa pemisah: 01122026
  if (m) return pair(Number(m[1]), Number(m[2]), Number(m[3]));

  // angka-angka(-tahun), pemisah / \ - . , atau spasi
  m = t.match(/^(\d{1,2})(?:\s*[\/\\\-.,]+\s*|\s+)(\d{1,2})(?!\d)(?:\s*[\/\\\-.,]*\s*(\d{4}|\d{2})(?!\d))?/);
  if (m) return pair(Number(m[1]), Number(m[2]), fullYear(m[3]));

  const yearInText = (t.match(/(?:19|20)\d{2}/) || [])[0];

  m = t.match(/^([a-z]{3,})[\s.,\-\/]*(\d{1,2})(?!\d)/); // nama bulan di depan
  if (m && monthOf(m[1])) return make(Number(m[2]), monthOf(m[1]), fullYear(yearInText));

  m = t.match(/^(\d{1,2})(?!\d)[\s.,\-\/]*([a-z]*)/); // "1", "1 Des", "1-Des-26"
  if (!m) return null;
  const shortYear = (t.match(/^\d{1,2}[\s.,\-\/]*[a-z]+[\s.,\-\/']*(\d{2})(?!\d)/) || [])[1];
  return make(Number(m[1]), monthOf(m[2]), fullYear(yearInText || shortYear));
}

/* =====================  FILTER PERIODE  ===================== */

/**
 * Rapikan & validasi filter dari UI.
 * mode "all"    -> semua tab bulan
 * mode "months" -> hanya bulan tertentu: { months: [1,2,3] }
 * mode "range"  -> rentang tanggal tanpa tahun: { from:{m,d}, to:{m,d} } (boleh lintas tahun, mis. 20 Nov -> 10 Feb)
 */
function normalizeFilter(f) {
  const out = { mode: "all", months: [], from: null, to: null };
  if (!f || typeof f !== "object" || f.mode === "all") return out;

  if (f.mode === "months") {
    const list = Array.isArray(f.months) ? f.months.map(Number).filter(n => n >= 1 && n <= 12) : [];
    const uniq = Array.from(new Set(list)).sort((a, b) => a - b);
    if (uniq.length === 0) throw new Error("Pilih minimal satu bulan.");
    if (uniq.length === 12) return out;
    out.mode = "months";
    out.months = uniq;
    return out;
  }

  if (f.mode === "range" && f.from && f.to) {
    const fm = Number(f.from.m), fd = Number(f.from.d);
    const tm = Number(f.to.m), td = Number(f.to.d);
    const ok = [fm, tm].every(n => n >= 1 && n <= 12) && [fd, td].every(n => n >= 1 && n <= 31);
    if (!ok) throw new Error("Rentang tanggal tidak valid.");
    out.mode = "range";
    out.from = { m: fm, d: fd };
    out.to = { m: tm, d: td };
    return out;
  }

  throw new Error("Filter periode tidak dikenali.");
}

function rangeKeys(f) {
  return { fk: f.from.m * 100 + f.from.d, tk: f.to.m * 100 + f.to.d };
}

/** Apakah (bulan, hari) masuk rentang? Mendukung rentang yang melewati pergantian tahun. */
function inRange(m, d, f) {
  const key = m * 100 + d;
  const k = rangeKeys(f);
  return k.fk <= k.tk ? (key >= k.fk && key <= k.tk) : (key >= k.fk || key <= k.tk);
}

/** Level sheet: apakah bulan ini boleh dibaca sama sekali? */
function monthAllowed(num, f) {
  if (f.mode === "all") return true;
  if (num === 99) return false; // bulan tidak terdeteksi, tidak bisa dicocokkan
  if (f.mode === "months") return f.months.indexOf(num) !== -1;

  const k = rangeKeys(f);
  return k.fk <= k.tk
    ? (num >= f.from.m && num <= f.to.m)
    : (num >= f.from.m || num <= f.to.m);
}

/**
 * Pembersihan & ekstraksi kata inti universal untuk semua jenis barang/item
 */
function extractCoreItem(rawRincian) {
  let text = String(rawRincian)
    .toLowerCase()
    .replace(/fotocopy/g, "foto copy")
    .replace(/\bcabe\b/g, "cabai")
    .replace(/\bkresek\b/g, "plastik")
    .replace(/\belpiji\b/g, "gas")
    .replace(/\blpg\b/g, "gas");

  // Hapus awalan kata kerja/transaksi & ukuran/satuan (1kg, 500gr, 2 dus, dll.)
  text = text
    .replace(/^(pembelian|beli|biaya|bayar|uang|keperluan|tambahan|isi\s+ulang|refill|service|servis|perbaikan)\s+/g, "")
    .replace(/\b\d+([.,]\d+)?\s*(kg|gr|gram|ons|liter|ltr|ml|pcs|pack|pak|dus|box|ikat|bungkus|bks|bh|buah|roll|slop|galon|tabung|btl|botol|lembar|lbr|meter|m)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!text) {
    const fallback = String(rawRincian).trim();
    return { key: fallback.toLowerCase(), displayName: fallback };
  }

  const tokens = text.split(" ");
  const twoWordPrefixes = new Set([
    "foto", "air", "buku", "kertas", "plastik", "sabun", "tisu",
    "tissue", "kantong", "tali", "selang", "lampu", "kuas", "pisau", "es"
  ]);

  let coreKey = tokens[0];
  if (tokens.length > 1 && twoWordPrefixes.has(tokens[0])) {
    coreKey = tokens[0] + " " + tokens[1];
  }

  const displayName = coreKey.replace(/\b\w/g, c => c.toUpperCase());
  return { key: coreKey, displayName: displayName };
}

/**
 * Hitung kemiripan dua string (0.0 - 1.0) untuk menangkap typo ringan antarbaris
 */
function calcSimilarity(a, b) {
  if (a === b) return 1;
  if (!a || !b) return 0;
  if (a.startsWith(b) || b.startsWith(a)) return 0.9;

  const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 0; j <= b.length; j++) matrix[0][j] = j;

  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      matrix[i][j] = Math.min(
        matrix[i - 1][j] + 1,
        matrix[i][j - 1] + 1,
        matrix[i - 1][j - 1] + cost
      );
    }
  }
  const maxLen = Math.max(a.length, b.length);
  return 1 - matrix[a.length][b.length] / maxLen;
}

/**
 * Membaca & menganalisis sheet bulan pada file Store terpilih.
 * @param {string} fileId
 * @param {Object} [filterInput] filter periode dari UI (lihat normalizeFilter). Kosong = semua bulan.
 */
function analyzeStoreExpenses(fileId, filterInput) {
  const flt = normalizeFilter(filterInput);
  const ss = SpreadsheetApp.openById(fileId);
  const sheets = ss.getSheets();
  const monthlyResults = [];
  const skippedSheets = [];

  for (const sheet of sheets) {
    if (sheet.isSheetHidden()) continue;

    const rawSheetName = sheet.getName().trim();
    const lowerSheetName = rawSheetName.toLowerCase();
    if (EXCLUDED_SHEETS.some(ex => lowerSheetName === ex || lowerSheetName.includes(ex))) {
      continue;
    }

    // Cek cepat dari nama tab: kalau bulannya jelas & di luar periode, tab tidak perlu dibaca (lebih hemat waktu)
    const preInfo = detectMonthInfo(rawSheetName, "", "");
    if (preInfo.num !== 99 && !monthAllowed(preInfo.num, flt)) continue;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 5 || lastCol < 4) continue;

    const maxCols = Math.min(lastCol, 12);
    const range = sheet.getRange(1, 1, lastRow, maxCols);
    const displayValues = range.getDisplayValues();
    const rawValues = range.getValues();

    // Cari header dinamis
    let headerRowIdx = -1;
    let colMap = { tanggal: 0, rincian: 1, ket: 2, harga: 3, qty: 4, uangMasuk: 5, uangKeluar: 6, kategori: 9 };

    for (let r = 0; r < Math.min(displayValues.length, 10); r++) {
      const rowUpper = displayValues[r].map(c => String(c).toUpperCase().trim());
      const idxRincian = rowUpper.findIndex(c => c.includes("RINCIAN"));
      const idxHarga = rowUpper.findIndex(c => c.includes("HARGA"));

      if (idxRincian !== -1 && idxHarga !== -1) {
        headerRowIdx = r;
        const idxTgl = rowUpper.findIndex(c => c.includes("TANGGAL") || c === "TGL");
        const idxKet = rowUpper.findIndex(c => c === "KET" || c.includes("KETERANGAN"));
        const idxQty = rowUpper.findIndex(c => c.includes("QTY"));
        const idxMasuk = rowUpper.findIndex(c => c.includes("MASUK"));
        const idxKeluar = rowUpper.findIndex(c => c.includes("KELUAR"));
        const idxKat = rowUpper.findIndex(c => c.includes("KATEGORI"));

        if (idxTgl !== -1) colMap.tanggal = idxTgl;
        colMap.rincian = idxRincian;
        if (idxKet !== -1) colMap.ket = idxKet;
        colMap.harga = idxHarga;
        if (idxQty !== -1) colMap.qty = idxQty;
        if (idxMasuk !== -1) colMap.uangMasuk = idxMasuk;
        if (idxKeluar !== -1) colMap.uangKeluar = idxKeluar;
        if (idxKat !== -1) colMap.kategori = idxKat;
        break;
      }
    }

    if (headerRowIdx === -1) continue;

    const bgColors = range.getBackgrounds();

    // Deteksi warna legenda non-pengeluaran di kolom K (jika ada)
    const nonExpenseColors = new Set(["#00ff00", "#ffff00", "#00ffff"]);
    for (let r = 0; r < Math.min(5, displayValues.length); r++) {
      if (maxCols >= 11) {
        const legText = String(displayValues[r][10] || "").toLowerCase().trim();
        const legBg = String((bgColors[r] && bgColors[r][10]) || "").toLowerCase();
        if (["cash", "setoran", "selisih kasir"].some(k => legText.includes(k)) && legBg !== "#ffffff") {
          nonExpenseColors.add(legBg);
        }
      }
    }

    const bannerText = displayValues.slice(0, headerRowIdx).flat().join(" ");
    let sampleDateText = "";
    let lastValidDate = "";
    let lastValidValue = "";
    let expenses = [];
    const dateValues = new Map(); // nilai asli sel tanggal per transaksi (tidak dikirim ke UI)

    for (let r = headerRowIdx + 1; r < displayValues.length; r++) {
      const dispRow = displayValues[r];
      const valRow = rawValues[r];
      const bgRincian = String((bgColors[r] && bgColors[r][colMap.rincian]) || "").toLowerCase();

      const tglCell = String(dispRow[colMap.tanggal] || "").trim();
      if (tglCell) {
        lastValidDate = tglCell;
        lastValidValue = valRow[colMap.tanggal];
        if (!sampleDateText) sampleDateText = tglCell;
      }

      const rincian = String(dispRow[colMap.rincian] || "").trim();
      if (!rincian) continue;

      const lowerRincian = rincian.toLowerCase();
      const kategori = colMap.kategori < dispRow.length ? String(dispRow[colMap.kategori] || "").trim() : "";
      const lowerKat = kategori.toLowerCase();

      // Skip baris non-pengeluaran (Cash, Setoran, Selisih Kasir, Saldo Awal, Total)
      if (
        nonExpenseColors.has(bgRincian) ||
        lowerKat.includes("setoran") ||
        lowerKat === "cash" ||
        lowerKat.startsWith("in -") ||
        lowerRincian === "setoran" ||
        lowerRincian === "cash" ||
        lowerRincian === "selisih kasir" ||
        lowerRincian === "saldo awal" ||
        lowerRincian.startsWith("total")
      ) {
        continue;
      }

      const ket = colMap.ket < dispRow.length ? String(dispRow[colMap.ket] || "").trim() : "";
      const harga = parseNumber(valRow[colMap.harga]);
      const qtyRaw = colMap.qty < valRow.length ? parseNumber(valRow[colMap.qty]) : 1;
      const qty = qtyRaw > 0 ? qtyRaw : 1;
      const uangKeluar = colMap.uangKeluar < valRow.length ? parseNumber(valRow[colMap.uangKeluar]) : 0;

      let nominal = harga;
      if (nominal <= 0 && uangKeluar > 0) {
        nominal = uangKeluar;
      } else if (qty > 1 && uangKeluar === harga * qty) {
        nominal = uangKeluar;
      }

      if (nominal <= 0) continue;

      expenses.push({
        tanggal: tglCell || lastValidDate || "-",
        rincian: rincian,
        ket: ket || "-",
        harga: harga,
        qty: qty,
        total: nominal,
        kategori: kategori || "LAINNYA"
      });
      dateValues.set(expenses[expenses.length - 1], lastValidValue);
    }

    const monthInfo = detectMonthInfo(rawSheetName, bannerText, sampleDateText);

    // Filter level sheet (final, setelah bulan terdeteksi dari banner/tanggal bila nama tab tidak jelas)
    if (!monthAllowed(monthInfo.num, flt)) {
      if (monthInfo.num === 99) skippedSheets.push(rawSheetName);
      continue;
    }

    // Seragamkan tanggal jadi dd/mm/yyyy supaya filter, grafik, daftar & export membaca hari yang sama
    const timeZone = ss.getSpreadsheetTimeZone();
    const days = new Map();
    expenses.forEach(e => {
      const d = readDate(dateValues.get(e), e.tanggal, monthInfo.num, timeZone);
      if (!d) return;
      days.set(e, d.day);
      const month = d.month || (monthInfo.num <= 12 ? monthInfo.num : null);
      if (month) {
        e.tanggal = ("0" + d.day).slice(-2) + "/" + ("0" + month).slice(-2) + (d.year ? "/" + d.year : "");
      }
    });

    // Filter level baris: rentang tanggal (hari saja; bulan mengikuti tab)
    if (flt.mode === "range") {
      const wholeMonthInside = inRange(monthInfo.num, 1, flt) && inRange(monthInfo.num, 31, flt);
      expenses = expenses.filter(e => {
        const day = days.get(e);
        if (day === undefined) return wholeMonthInside; // tanggal tak terbaca: ikut hanya jika seluruh bulan di dalam rentang
        return inRange(monthInfo.num, day, flt);
      });
    }

    const totalPengeluaran = expenses.reduce((sum, item) => sum + item.total, 0);

    // Akumulasi Universal untuk Semua Barang/Item yang Sama atau Satu Kelompok
    const groupedList = [];

    expenses.forEach(item => {
      const core = extractCoreItem(item.rincian);

      let targetGroup = groupedList.find(
        g => g.key === core.key || calcSimilarity(g.key, core.key) >= 0.82
      );

      if (!targetGroup) {
        targetGroup = {
          key: core.key,
          rincian: core.displayName,
          kategori: item.kategori,
          total: 0,
          totalQty: 0,
          frekuensi: 0,
          details: []
        };
        groupedList.push(targetGroup);
      }

      // dipakai UI untuk menggabungkan All Store dan untuk export Excel
      item.coreKey = core.key;
      item.coreName = core.displayName;
      item.kelompok = targetGroup.rincian;

      targetGroup.total += item.total;
      targetGroup.totalQty += item.qty;
      targetGroup.frekuensi += 1;
      targetGroup.details.push({
        tanggal: item.tanggal,
        originalName: item.rincian,
        ket: item.ket,
        qty: item.qty,
        total: item.total
      });
    });

    const allGroupedSorted = groupedList.sort((a, b) => b.total - a.total);
    const top3Grouped = allGroupedSorted.slice(0, 3);

    // Per Transaksi Tunggal (Opsi Sekunder)
    const sortedTx = [...expenses].sort((a, b) => b.total - a.total);
    const top3Transactions = sortedTx.slice(0, 3);

    monthlyResults.push({
      monthNum: monthInfo.num,
      monthLabel: monthInfo.label,
      monthShort: monthInfo.short,
      originalSheetName: rawSheetName,
      transactionCount: expenses.length,
      uniqueItemCount: allGroupedSorted.length,
      totalPengeluaran: totalPengeluaran,
      top3Grouped: top3Grouped,
      top3Transactions: top3Transactions,
      allExpenses: sortedTx
    });
  }

  monthlyResults.sort((a, b) => a.monthNum - b.monthNum);

  const activeMonths = monthlyResults.filter(m => m.totalPengeluaran > 0);
  const grandTotal = monthlyResults.reduce((sum, m) => sum + m.totalPengeluaran, 0);
  const avgMonthly = activeMonths.length > 0 ? grandTotal / activeMonths.length : 0;

  let peakMonth = null;
  let highestGroupedItem = null;

  monthlyResults.forEach(m => {
    if (m.totalPengeluaran > 0 && (!peakMonth || m.totalPengeluaran > peakMonth.total)) {
      peakMonth = { label: m.monthLabel, total: m.totalPengeluaran };
    }
    if (m.top3Grouped && m.top3Grouped.length > 0) {
      const topGrp = m.top3Grouped[0];
      if (!highestGroupedItem || topGrp.total > highestGroupedItem.total) {
        highestGroupedItem = {
          rincian: topGrp.rincian,
          frekuensi: topGrp.frekuensi,
          monthLabel: m.monthLabel,
          total: topGrp.total
        };
      }
    }
  });

  return {
    fileName: ss.getName(),
    grandTotal: grandTotal,
    avgMonthly: avgMonthly,
    activeMonthCount: activeMonths.length,
    peakMonth: peakMonth,
    highestGroupedItem: highestGroupedItem,
    months: monthlyResults,
    filter: flt,
    skippedSheets: skippedSheets
  };
}

  return {
    getStoreList: getStoreList,
    analyzeStoreExpenses: analyzeStoreExpenses
  };
})();

function getStoreList(forceRefresh) {
  return PAC_Module.getStoreList(forceRefresh);
}

function analyzeStoreExpenses(fileId, filterInput) {
  return PAC_Module.analyzeStoreExpenses(fileId, filterInput);
}
