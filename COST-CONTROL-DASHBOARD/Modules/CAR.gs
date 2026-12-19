/**
 * ============================================================================
 * MODULE: CAR (Comprehensive Anomaly Review)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var CAR_Module = (function () {
// --- SOURCE: CAR/Config.gs ---
// Kamus Konversi Kemasan & Porsi Resep (Variance - Usage)
const ITEM_META = {
  'pisang frozen':    { pack: 40,   portion: [10],         tol: 2,    processed: false },
  'roti sari roti':   { pack: 17,   portion: [2],          tol: 1,    processed: false },
  'otak otak':        { pack: 10,   portion: [8, 4],       tol: 1,    processed: false },
  'singkong':         { pack: 700,  portion: [175, 87.5],  tol: 15,   processed: false },
  'cireng':           { pack: 20,   portion: [8, 4],       tol: 2,    processed: false },
  'kentang goreng':   { pack: 2000, portion: [200],        tol: 25,   processed: false },
  'combro pedas':     { pack: 10,   portion: [5, 1],       tol: 1,    processed: false },
  'sosis solo':       { pack: 6,    portion: [3, 1],       tol: 1,    processed: false },
  'risol mayo':       { pack: 10,   portion: [3, 1],       tol: 1,    processed: false },
  'kulit kebab 22cm': { pack: 20,   portion: [1],          tol: 1,    processed: false },
  'pempek':           { pack: 10,   portion: [5, 4, 3, 1], tol: 1,    processed: false },
  'kurma':            { pack: 500,  portion: [1],          tol: 10,   processed: true  },
  'air kelapa':       { pack: 1000, portion: [60],         tol: 50,   processed: false },
  'daging kelapa':    { pack: 0.5,  portion: [0.05],       tol: 0.05, processed: false },
  'bakmie':           { pack: 10,   portion: [1],          tol: 1,    processed: false },
  'bakso':            { pack: 50,   portion: [5, 2],       tol: 2,    processed: false },
  'tahu walik':       { pack: 18,   portion: [9, 6, 3],    tol: 1,    processed: false }
};

// Daftar kata kunci item frozen yang dikecualikan dari pengecekan UOM standar
const FROZEN_UOM_EXEMPTIONS = [
  "sirsak", "strawberry", "raspberry", "blackberry", 
  "mix berry", "durian", "markisa", "mangga frozen", "daging kelapa"
];

// ============================================================
// GOOGLE DRIVE (dinamis)
// Struktur: ROOT > 2026 > "2026 - Desember" > "DATA ANALYSIS - NAMA STORE"
// Tahun, bulan, dan nama store dibaca otomatis dari isi folder.
// ============================================================

// Folder root di Google Drive (berisi folder tahun: 2025, 2026, 2027, ...)
const ROOT_FOLDER_ID = '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB';

// Prefix nama file di dalam folder bulan: "DATA ANALYSIS - NAMA STORE"
const FILE_PREFIX = 'DATA ANALYSIS';

// --- SOURCE: CAR/Helpers.gs ---
function extractSpreadsheetId(url) {
  var matches = url.match(/[-\w]{25,}/);
  if (!matches) throw new Error("URL Spreadsheet tidak valid.");
  return matches[0];
}

function getDayNumber(val) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === 'number') return Math.round(val).toString();
  if (val instanceof Date) return val.getDate().toString();
  
  var str = val.toString().trim();
  var match = str.match(/\b\d{1,2}\b/);
  if (match) return parseInt(match[0], 10).toString();
  
  return str;
}

function cleanItemName(val) {
  if (!val) return "";
  var str = val.toString().toLowerCase();
  str = str.replace(/[\u200B-\u200D\uFEFF]/g, '');
  str = str.replace(/\(.*?\)/g, '');
  str = str.replace(/[^a-z0-9]/g, ' ').replace(/\s+/g, ' ').trim();
  return str;
}

function simplifyUOM(u) {
  if (!u) return "";
  var s = u.toString().toLowerCase().trim();
  if (s === 'ball') return 'bal';
  if (s === 'botol') return 'btl';
  if (s === 'kaleng' || s === 'klg') return 'klg';
  if (s === 'gr' || s === 'gram') return 'gram';
  if (s === 'ltr' || s === 'liter') return 'liter';
  return s;
}

function formatRupiah(num) {
  if (num === null || num === undefined || isNaN(num)) return "Rp 0";
  var rounded = Math.round(num);
  var sign = rounded < 0 ? "-" : "";
  var absStr = Math.abs(rounded).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return sign + "Rp " + absStr;
}

function buildPriceMap(dataInTito) {
  var priceMap = {};
  for (var r = 1; r < dataInTito.length; r++) {
    var rawName = dataInTito[r][9];   // Kolom J: COGS
    var rawPrice = dataInTito[r][10]; // Kolom K: PRICE
    var rawUom = dataInTito[r][11];   // Kolom L: UOM.1
    if (!rawName) continue;

    var priceVal = parseFloat(rawPrice);
    if (isNaN(priceVal) || priceVal <= 0) continue;

    var cleanKey = cleanItemName(rawName);
    if (cleanKey) {
      priceMap[cleanKey] = {
        origName: rawName.toString().trim(),
        price: priceVal,
        uom: simplifyUOM(rawUom),
        rawUom: rawUom ? rawUom.toString().trim() : ""
      };
    }
  }
  return priceMap;
}

function lookupItemPrice(itemName, category, priceMap) {
  var cleanBase = cleanItemName(itemName);
  var catUpper = (category || "").toString().toUpperCase().trim();

  // 1. Jika kategori BUAH POTONG, prioritaskan harga versi "... potong"
  if (catUpper === "BUAH POTONG") {
    var potongKey = cleanBase + " potong";
    if (priceMap[potongKey]) return priceMap[potongKey];
  }

  // 2. Pencocokan nama persis
  if (priceMap[cleanBase]) return priceMap[cleanBase];

  // 3. Pencocokan parsial (misal "kulit kebab 22cm" -> "kulit kebab")
  var words = cleanBase.split(" ");
  for (var k in priceMap) {
    if (k.indexOf(cleanBase) === 0 || cleanBase.indexOf(k) === 0) {
      return priceMap[k];
    }
    var allMatch = words.length > 0;
    for (var w = 0; w < words.length; w++) {
      if (words[w] && k.indexOf(words[w]) === -1) {
        allMatch = false;
        break;
      }
    }
    if (allMatch) return priceMap[k];
  }
  return null;
}

function convertQtyToPriceUom(qty, fromUom, toUom, meta) {
  var f = simplifyUOM(fromUom);
  var t = simplifyUOM(toUom);
  if (!t || f === t) {
    return { qty: qty, converted: false };
  }

  // Konversi berat (Gram <-> Kg)
  if (f === 'gram' && t === 'kg') return { qty: qty / 1000, converted: true };
  if (f === 'kg' && t === 'gram') return { qty: qty * 1000, converted: true };

  // Konversi volume (Ml <-> Liter)
  if (f === 'ml' && t === 'liter') return { qty: qty / 1000, converted: true };
  if (f === 'liter' && t === 'ml') return { qty: qty * 1000, converted: true };

  // Konversi kemasan berdasarkan ITEM_META (Pack, Pouch, Btl, Klg, Dus, Bal, dll.)
  var containerUoms = ['pack', 'pouch', 'btl', 'klg', 'dus', 'bal', 'galon', 'roll', 'drijen'];
  if (meta && meta.pack > 0) {
    if (containerUoms.indexOf(t) > -1 && containerUoms.indexOf(f) === -1) {
      return { qty: qty / meta.pack, converted: true };
    }
    if (containerUoms.indexOf(f) > -1 && containerUoms.indexOf(t) === -1) {
      return { qty: qty * meta.pack, converted: true };
    }
  }

  return { qty: qty, converted: false };
}

function sortByDateAsc(a, b) {
  var dateA = parseInt(a.date, 10) || 0;
  var dateB = parseInt(b.date, 10) || 0;
  return dateA - dateB;
}

function isDateMatch(val, tDay) {
  if (val === null || val === undefined || val === "") return false;
  if (val instanceof Date) return val.getDate() == tDay;
  return val.toString().trim() == tDay.toString();
}

function hasInTitoRecord(dayNum, cleanName, inRecords) {
  var searchKey = dayNum.toString() + "-" + cleanName;
  if (inRecords[searchKey] !== undefined && inRecords[searchKey] > 0) return true;

  var prefixKey = dayNum.toString() + "-";
  var words = cleanName.split(" ");
  for (var k in inRecords) {
    if (k.indexOf(prefixKey) === 0 && inRecords[k] > 0) {
      var recName = k.replace(prefixKey, "");
      var matchCount = 0;
      for (var w = 0; w < words.length; w++) {
        if (words[w] && recName.indexOf(words[w]) > -1) matchCount++;
      }
      if (matchCount >= words.length && words.length > 0) return true;
    }
  }
  return false;
}

// --- SOURCE: CAR/Drive.gs ---
var MONTH_LABELS_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
                     'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
var MONTH_PREFIX_ = { jan:1, feb:2, mar:3, apr:4, mei:5, may:5, jun:6, jul:7,
                      agu:8, aug:8, sep:9, okt:10, oct:10, nov:11, des:12, dec:12 };

// Baca nomor bulan dari nama folder. Contoh yang dikenali:
// "2026 - Januari", "2026 -Juli", "Desember 2026", "1. Januari - 2026"
function parseMonthFolder_(name) {
  var words = (name || '').toLowerCase().match(/[a-z]{3,}/g) || [];
  for (var i = 0; i < words.length; i++) {
    var n = MONTH_PREFIX_[words[i].substring(0, 3)];
    if (n) return n;
  }
  var lead = (name || '').match(/^\s*(\d{1,2})\s*[.\-)]/);
  if (lead) {
    var v = parseInt(lead[1], 10);
    if (v >= 1 && v <= 12) return v;
  }
  return 0;
}

// Ambil seluruh pohon: Tahun > Bulan (otomatis ikut bertambah jika ada folder baru)
function getDriveTree(forceRefresh) {
  var cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    var cached = cache.get('drive_tree_v3');
    if (cached) return JSON.parse(cached);
  }

  var tree = [];
  var years = DriveApp.getFolderById(ROOT_FOLDER_ID).getFolders();
  while (years.hasNext()) {
    var y = years.next();
    var ym = y.getName().match(/(?:19|20)\d{2}/);
    if (!ym) continue;

    var months = [];
    var mf = y.getFolders();
    while (mf.hasNext()) {
      var m = mf.next();
      var num = parseMonthFolder_(m.getName());
      if (!num) continue;
      months.push({ id: m.getId(), num: num, label: MONTH_LABELS_[num - 1], folder: m.getName() });
    }
    months.sort(function (a, b) { return a.num - b.num; });
    tree.push({ year: parseInt(ym[0], 10), id: y.getId(), months: months });
  }

  tree.sort(function (a, b) { return b.year - a.year; });
  try { cache.put('drive_tree_v3', JSON.stringify(tree), 300); } catch (e) {}
  return tree;
}

// Ambil file "DATA ANALYSIS - NAMA STORE" di dalam folder bulan.
// Nama store diambil langsung dari nama file di Drive.
function getStores(monthFolderId) {
  var folder = DriveApp.getFolderById(monthFolderId);
  var files = folder.getFiles();
  var re = new RegExp(FILE_PREFIX.trim().replace(/\s+/g, '\\s*') + '\\s*[-\u2013\u2014]\\s*(.+)$', 'i');

  var stores = [], total = 0, sample = [];
  while (files.hasNext()) {
    var f = files.next();
    total++;
    var fname = f.getName().trim();
    if (sample.length < 5) sample.push(fname);

    var m = fname.replace(/\.(xlsx|xls|gsheet)$/i, '').match(re);
    if (!m) continue;

    var id = f.getId();
    var mime = f.getMimeType();
    var ok = true, note = '';

    // Dukung shortcut ke Google Sheets
    if (mime === 'application/vnd.google-apps.shortcut') {
      try {
        id = f.getTargetId();
        mime = f.getTargetMimeType();
      } catch (e) { ok = false; note = 'shortcut tidak bisa dibuka'; }
    }
    if (ok && mime !== MimeType.GOOGLE_SHEETS) {
      ok = false;
      note = 'bukan Google Sheets';
    }

    stores.push({ id: id, name: m[1].replace(/\s+/g, ' ').trim(), ok: ok, note: note });
  }

  stores.sort(function (a, b) { return a.name.localeCompare(b.name); });
  return { stores: stores, total: total, sample: sample };
}

// --- SOURCE: CAR/CheckDailySO.gs ---
function analyzeDailySO(dataSO, inRecords) {
  var anomaliesSO = [];
  var currentKategori = "";

  for (var i = 2; i < dataSO.length; i++) {
    var row = dataSO[i];
    var rowText = row.join(" ").toLowerCase();
    if (rowText.indexOf("adjust by cc") > -1) continue;

    var itemCode = row[1];
    var itemName = row[2];
    var uomUtuh = row[4] ? row[4].toString().toLowerCase().trim() : "";
    var uomPotong = row[5] ? row[5].toString().toLowerCase().trim() : "";

    if (itemCode && itemCode.toString().toUpperCase() === "SKU") {
      if (itemName && typeof itemName === 'string') {
        currentKategori = itemName.toString().trim().toUpperCase();
      }
      continue;
    }

    if (!itemCode) continue;

    var isTargetCategory = (
      currentKategori.indexOf("PEMANIS") > -1 ||
      currentKategori.indexOf("BAHAN BAKU") > -1 ||
      currentKategori.indexOf("PROSES") > -1 ||
      currentKategori.indexOf("PENUNJANG") > -1
    );
    if (!isTargetCategory) continue;

    var cleanItemSO = cleanItemName(itemName);
    var dailyStock = [];

    for (var day = 1; day <= 31; day++) {
      var baseCol = 10 + ((day - 1) * 3);
      if (baseCol + 1 < row.length) {
        var utuh = parseFloat(row[baseCol]) || 0;
        var potong = parseFloat(row[baseCol + 1]) || 0;
        var total = utuh + potong;
        dailyStock.push({ utuh: utuh, potong: potong, total: total });

        if (uomUtuh === "gram" && utuh > 0 && utuh < 5) {
          anomaliesSO.push({ item: itemName, date: day, area: "Utuh", issue: "UOM Gram tapi QTY sangat kecil (" + utuh + ")." });
        }
        if (uomPotong === "gram" && potong > 0 && potong < 5) {
          anomaliesSO.push({ item: itemName, date: day, area: "Potong", issue: "UOM Gram tapi QTY sangat kecil (" + potong + ")." });
        }

        if (cleanItemSO.indexOf("gula") === -1) {
          if ((uomUtuh === "kg" || uomUtuh === "liter") && utuh > 100) {
            anomaliesSO.push({ item: itemName, date: day, area: "Utuh", issue: "UOM " + uomUtuh.toUpperCase() + " tapi QTY sangat besar (" + utuh + ")." });
          }
          if ((uomPotong === "kg" || uomPotong === "liter") && potong > 100) {
            anomaliesSO.push({ item: itemName, date: day, area: "Potong", issue: "UOM " + uomPotong.toUpperCase() + " tapi QTY sangat besar (" + potong + ")." });
          }
        }

        if (uomPotong === "pcs" && potong > 0 && potong % 1 !== 0) {
          anomaliesSO.push({ item: itemName, date: day, area: "Potong", issue: "Stok Potong desimal (" + potong + ")." });
        }
        if (currentKategori.indexOf("PEMANIS") > -1 && uomPotong === "ml" && potong > 0 && potong < 10) {
          anomaliesSO.push({ item: itemName, date: day, area: "Potong", issue: "Terinput " + potong + " ml (Diduga salah kiranya Liter)." });
        }
        if (currentKategori.indexOf("PENUNJANG") > -1 && cleanItemSO.indexOf("kertas roti") > -1 && utuh > 10) {
          anomaliesSO.push({ item: itemName, date: day, area: "Utuh", issue: "Stok Utuh (" + utuh + " Pack) melebihi batas kewajaran." });
        }
      } else {
        dailyStock.push({ utuh: 0, potong: 0, total: 0 });
      }
    }

    for (var d = 1; d < dailyStock.length; d++) {
      var kmrn = dailyStock[d - 1];
      var hrIni = dailyStock[d];
      var tanggalHariIni = d + 1;

      if (d > 1 && dailyStock[d - 2].total > 0 && kmrn.total === 0 && hrIni.total > 0) {
        var adaBarangMasuk = hasInTitoRecord(tanggalHariIni, cleanItemSO, inRecords);
        if (!adaBarangMasuk) {
          var letakLupa = (hrIni.utuh > 0 && hrIni.potong > 0) ? "Utuh & Potong" : (hrIni.utuh > 0 ? "Utuh" : "Potong");
          anomaliesSO.push({ item: itemName, date: tanggalHariIni - 1, area: letakLupa, issue: "Stok drop ke 0, namun naik lagi tanpa IN." });
        }
      }

      if (hrIni.utuh > kmrn.utuh + 0.1) {
        var isFoundInTito = hasInTitoRecord(tanggalHariIni, cleanItemSO, inRecords);
        if (!isFoundInTito && cleanItemSO.indexOf("bumbu rujak") > -1) {
          isFoundInTito = hasInTitoRecord(tanggalHariIni, "cireng", inRecords);
        }
        if (!isFoundInTito && cleanItemSO.indexOf("kertas roti") === -1) {
          var selisihNaik = hrIni.utuh - kmrn.utuh;
          anomaliesSO.push({ item: itemName, date: tanggalHariIni, area: "Utuh", issue: "Stok Utuh naik +" + selisihNaik.toFixed(2) + " tanpa In, TITO." });
        }
      }
    }
  }

  return anomaliesSO;
}

// --- SOURCE: CAR/CheckInTito.gs ---
function prepareWasteAndProcessRecords(dataWM, dataPM) {
  var wmRecords = {};
  for (var w = 1; w < dataWM.length; w++) {
    var wDate = getDayNumber(dataWM[w][0]);
    var wItem = dataWM[w][2];
    var wQty = parseFloat(dataWM[w][4]) || 0;
    if (wDate && wItem && wQty > 0) {
      var cw = cleanItemName(wItem);
      if (cw.indexOf("pisang goreng") > -1) cw = "pisang frozen";
      else if (cw.indexOf("roti bakar") > -1) cw = "roti sari roti";
      else if (cw.indexOf("kebab") > -1) cw = "kulit kebab 22cm";
      else if (cw.indexOf("singkong") > -1) cw = "singkong";
      else if (cw.indexOf("cireng") > -1) cw = "cireng";
      else if (cw.indexOf("otak otak") > -1) cw = "otak otak";
      else if (cw.indexOf("kentang") > -1) cw = "kentang goreng";
      else if (cw.indexOf("combro") > -1) cw = "combro pedas";
      else if (cw.indexOf("sosis solo") > -1) cw = "sosis solo";
      else if (cw.indexOf("risol") > -1) cw = "risol mayo";
      else if (cw.indexOf("pempek") > -1) cw = "pempek";
      else if (cw.indexOf("tahu walik") > -1) cw = "tahu walik";
      else if (cw.indexOf("bakso") > -1) cw = "bakso";
      else if (cw.indexOf("mie ayam") > -1 || cw.indexOf("bakmie") > -1) cw = "bakmie";

      var wKey = wDate + "-" + cw;
      wmRecords[wKey] = (wmRecords[wKey] || 0) + wQty;
    }
  }

  var pmRecords = {};
  for (var pmIdx = 1; pmIdx < dataPM.length; pmIdx++) {
    var pmD = getDayNumber(dataPM[pmIdx][0]);
    var pmIt = dataPM[pmIdx][2];
    var pmQP = parseFloat(dataPM[pmIdx][4]) || 0;
    var pmQH = parseFloat(dataPM[pmIdx][6]) || 0;
    if (pmD && pmIt) {
      var cpm = cleanItemName(pmIt);
      var pmKey = pmD + "-" + cpm;
      pmRecords[pmKey] = (pmRecords[pmKey] || 0) + (pmQH > 0 ? pmQH : pmQP);
    }
  }

  return { wmRecords: wmRecords, pmRecords: pmRecords };
}

function buildMasterUOM(dataSO) {
  var masterUOM = {};
  for (var i = 2; i < dataSO.length; i++) {
    var itemCode = dataSO[i][1];
    var itemName = dataSO[i][2];
    var uomUtuh = dataSO[i][4] ? dataSO[i][4].toString().toLowerCase().trim() : "";
    
    if (itemCode && itemCode.toString().toUpperCase() !== "SKU" && itemName) {
      masterUOM[cleanItemName(itemName)] = uomUtuh;
    }
  }
  return masterUOM;
}

function analyzeInTito(sheetInTito, dataInTito, masterUOM) {
  var anomaliesInTito = [];
  var inRecords = {};
  var toRecords = {};
  var inDetailByDayItem = {};
  var inDupCounter = {};
  var inDupReported = {};

  // Baca sel merge untuk kolom Surat Jalan (kolom ke-7)
  var sjRange = sheetInTito.getRange(1, 7, dataInTito.length, 1);
  var merges = sjRange.getMergedRanges();
  var effectiveSJ = [];
  
  for (var r = 0; r < dataInTito.length; r++) {
    effectiveSJ[r] = dataInTito[r][6];
  }
  for (var m = 0; m < merges.length; m++) {
    var merge = merges[m];
    var startRow = merge.getRow() - 1;
    var numRows = merge.getNumRows();
    var mergedVal = dataInTito[startRow][6];
    for (var r = startRow; r < startRow + numRows; r++) {
      effectiveSJ[r] = mergedVal;
    }
  }

  // Pass 1: Kumpulkan kamus IN/TO & hitung frekuensi double input
  for (var j1 = 1; j1 < dataInTito.length; j1++) {
    var d1 = getDayNumber(dataInTito[j1][0]);
    var k1 = dataInTito[j1][1] ? dataInTito[j1][1].toString().trim() : "";
    var st1 = dataInTito[j1][2] ? dataInTito[j1][2].toString().trim().toUpperCase() : "";
    var it1 = dataInTito[j1][3];
    var qty1 = parseFloat(dataInTito[j1][5]) || 0;
    var col1 = dataInTito[j1][7] ? dataInTito[j1][7].toString().trim().toUpperCase() : "";

    if (d1 && it1) {
      var cIt1 = cleanItemName(it1);
      var kUp1 = k1.toUpperCase();

      if (kUp1 === "IN" || (kUp1.indexOf("IN") > -1 && kUp1.indexOf("OUT") === -1)) {
        var keyIn1 = d1 + "-" + cIt1;
        inRecords[keyIn1] = (inRecords[keyIn1] || 0) + qty1;
      } else if (kUp1.indexOf("OUT") > -1) {
        var keyTo1 = d1 + "-" + cIt1;
        toRecords[keyTo1] = (toRecords[keyTo1] || 0) + qty1;
      }

      var dayItemKey = d1 + "-" + cIt1;
      if (!inDetailByDayItem[dayItemKey]) inDetailByDayItem[dayItemKey] = [];
      inDetailByDayItem[dayItemKey].push({ kat: k1, store: st1, qty: qty1, status: col1 });

      // Kunci duplikat: Tanggal + Kategori + Store + Item + QTY
      var dupKey = d1 + "-" + kUp1 + "-" + st1 + "-" + cIt1 + "-" + qty1;
      inDupCounter[dupKey] = (inDupCounter[dupKey] || 0) + 1;
    }
  }

  // Pass 2: Validasi anomali
  for (var j = 1; j < dataInTito.length; j++) {
    var inDateNum = getDayNumber(dataInTito[j][0]);
    var inKategori = dataInTito[j][1] ? dataInTito[j][1].toString().trim() : "";
    var inStore = dataInTito[j][2] ? dataInTito[j][2].toString().trim().toUpperCase() : "";
    var inItem = dataInTito[j][3];
    var inUOM = dataInTito[j][4] ? dataInTito[j][4].toString().toLowerCase().trim() : "";
    var inQtyRaw = dataInTito[j][5];
    var inQtyVal = parseFloat(inQtyRaw);
    var qtyForKey = isNaN(inQtyVal) ? 0 : inQtyVal;
    var inUpload = effectiveSJ[j];
    var inColor = dataInTito[j][7] ? dataInTito[j][7].toString().trim().toUpperCase() : "";

    if (inDateNum && inItem) {
      var cleanItemIn = cleanItemName(inItem);
      var katUpper = inKategori.toUpperCase();

      var dKey = inDateNum + "-" + katUpper + "-" + inStore + "-" + cleanItemIn + "-" + qtyForKey;
      if (inDupCounter[dKey] > 1 && !inDupReported[dKey]) {
        inDupReported[dKey] = true;
        anomaliesInTito.push({
          date: inDateNum,
          item: inItem,
          kategori: inKategori,
          issue: "Indikasi DOUBLE INPUT (terinput " + inDupCounter[dKey] + "x dengan Store & QTY sama: " + qtyForKey + ")."
        });
      }

      if (inColor.indexOf("ADJUST BY CC") > -1) continue;

      if (inQtyRaw === "" || inQtyRaw === null || inQtyRaw === undefined || isNaN(inQtyVal) || inQtyVal <= 0) {
        anomaliesInTito.push({ date: inDateNum, item: inItem, kategori: inKategori, issue: "QTY belum diisi / bernilai 0." });
      }

      var matchedMasterUOM = masterUOM[cleanItemIn] || "";
      if (matchedMasterUOM) {
        var u1 = simplifyUOM(inUOM);
        var u2 = simplifyUOM(matchedMasterUOM);
        // Item frozen/beku tidak lagi dikecualikan, tetap dicek UOM-nya.
        if (u1 !== u2 && u1 !== "" && u2 !== "") {
          anomaliesInTito.push({ 
            date: inDateNum, 
            item: inItem, 
            kategori: inKategori, 
            issue: "Salah UOM. Diinput: " + inUOM + ", Seharusnya: " + matchedMasterUOM + "." 
          });
        }
      }

      if (katUpper === "IN" && (!inUpload || inUpload.toString().trim() === "")) {
        anomaliesInTito.push({ date: inDateNum, item: inItem, kategori: inKategori, issue: "Barang IN tapi Surat Jalan belum di-upload (Kosong)." });
      }

      if (inColor === "TO BE CONFIRM") {
        anomaliesInTito.push({ date: inDateNum, item: inItem, kategori: inKategori, issue: "Status belum CLEAR (" + inColor + ")." });
      }
    }
  }

  return {
    anomaliesInTito: anomaliesInTito,
    inRecords: inRecords,
    toRecords: toRecords,
    inDetailByDayItem: inDetailByDayItem,
    inDupCounter: inDupCounter
  };
}

// --- SOURCE: CAR/CheckVariance.gs ---
/**
 * ============================================================================
 * 1. ANALISIS MENDALAM: VARIANCE - USAGE (DENGAN VALUASI RUPIAH)
 * ============================================================================
 */
function analyzeVarianceUsage(dataVar, context) {
  var anomaliesVar = [];
  var inDetailByDayItem = context.inDetailByDayItem || {};
  var inDupCounter = context.inDupCounter || {};
  var wmRecords = context.wmRecords || {};
  var pmRecords = context.pmRecords || {};
  var priceMap = context.priceMap || {};

  var totalOveruseRp = 0;   // Rugi pemakaian berlebih (Actual > System)
  var totalUnderuseRp = 0;  // Selisih tidak sesuai sistem (Actual < System)

  var currentCategory = "";

  for (var v = 2; v < dataVar.length; v++) {
    var rowTextV = dataVar[v].join(" ").toLowerCase();
    if (rowTextV.indexOf("adjust by cc") > -1) continue;

    var vSku = dataVar[v][0] ? dataVar[v][0].toString().trim().toUpperCase() : "";
    var vItem = dataVar[v][1];
    var vUom = dataVar[v][2] ? dataVar[v][2].toString().trim() : "";

    // Deteksi baris header kategori (Baris yang kolom A-nya bertuliskan "SKU")
    if (vSku === "SKU") {
      currentCategory = vItem ? vItem.toString().trim().toUpperCase() : "";
      continue;
    }

    if (!vSku || !vItem || typeof vItem !== "string") continue;

    var cleanVItem = cleanItemName(vItem);
    var meta = (typeof ITEM_META !== "undefined" && ITEM_META[cleanVItem])
      ? ITEM_META[cleanVItem]
      : { pack: 1, portion: [], tol: 0.1, processed: true };

    var priceInfo = lookupItemPrice(vItem, currentCategory, priceMap);

    // Pre-kalkulasi selisih harian (Tgl 1-31) untuk deteksi efek carryover antar-hari
    var dailySel = {};
    for (var dayIdx = 1; dayIdx <= 31; dayIdx++) {
      var colCheck = 4 + ((dayIdx - 1) * 5);
      if (colCheck + 1 < dataVar[v].length) {
        var sVal = parseFloat(dataVar[v][colCheck]) || 0;
        var aVal = parseFloat(dataVar[v][colCheck + 1]) || 0;
        dailySel[dayIdx] = sVal - aVal;
      }
    }

    for (var day = 1; day <= 31; day++) {
      var baseVCol = 4 + ((day - 1) * 5);
      if (baseVCol + 4 >= dataVar[v].length) continue;

      var lamp = dataVar[v][baseVCol + 4];
      var isRed = !!lamp && lamp.toString().indexOf("🔴") > -1;

      var sys = parseFloat(dataVar[v][baseVCol]) || 0;
      var act = parseFloat(dataVar[v][baseVCol + 1]) || 0;
      var pctRaw = parseFloat(dataVar[v][baseVCol + 3]);
      var pctStr = !isNaN(pctRaw) ? (pctRaw * 100).toFixed(1) + "%" : "-";

      var sel = sys - act;
      var absSel = Math.abs(sel);

      // Syarat masuk temuan per kategori (lihat varianceQualifies)
      if (!varianceQualifies(currentCategory, cleanVItem, Math.round(absSel * 1e6) / 1e6, isRed)) continue;

      var arahLabel = (sel < 0) ? "LEBIH PAKAI" : "KURANG PAKAI";

      // 1. Konversi otomatis ke satuan Pack atau Porsi resep
      var equivNote = "";
      var packSz = meta.pack;
      var tol = meta.tol;
      var nPacks = (packSz > 1) ? Math.round(absSel / packSz) : 0;
      var isPackMultiple = (packSz > 1 && nPacks >= 1 && Math.abs(absSel - (nPacks * packSz)) <= tol);

      if (isPackMultiple) {
        equivNote = " (≈ " + nPacks + " Pack)";
      } else if (meta.portion && meta.portion.length > 0) {
        for (var pIdx = 0; pIdx < meta.portion.length; pIdx++) {
          var pSz = meta.portion[pIdx];
          if (pSz > 1 && absSel >= pSz && Math.abs(absSel % pSz) <= (tol / 2)) {
            var nPorsi = Math.round(absSel / pSz);
            equivNote = " (≈ " + nPorsi + " Porsi)";
            break;
          }
        }
      }

      // 2. Kalkulasi Nilai Kerugian / Selisih dalam Rupiah (Konversi sesuai UOM Harga)
      var itemLossRp = 0;
      var rupiahHtml = "";
      if (priceInfo) {
        var conv = convertQtyToPriceUom(absSel, vUom, priceInfo.uom, meta);
        itemLossRp = Math.round(conv.qty * priceInfo.price);

        if (sel < 0) {
          totalOveruseRp += itemLossRp;
        } else {
          totalUnderuseRp += itemLossRp;
        }

        var convDetail = conv.converted
          ? " (" + conv.qty.toFixed(2) + " " + priceInfo.rawUom + " × " + formatRupiah(priceInfo.price) + ")"
          : " (@ " + formatRupiah(priceInfo.price) + "/" + priceInfo.rawUom + ")";

        var lossLabel = (sel < 0) ? "Potensi Rugi" : "Nilai Selisih";
        var lossBg = (sel < 0) ? "#fef2f2" : "#fffbeb";
        var lossBorder = (sel < 0) ? "#fecaca" : "#fde68a";
        var lossTxtColor = (sel < 0) ? "#b91c1c" : "#b45309";

        rupiahHtml = "<div style='margin-top:4px; padding:3px 6px; background:" + lossBg + "; border:1px solid " + lossBorder + "; border-radius:4px; font-size:11.5px; color:" + lossTxtColor + ";'>" +
                     "<strong>" + lossLabel + ": " + formatRupiah(itemLossRp) + "</strong>" +
                     "<span style='color:#6b7280;'>" + convDetail + "</span></div>";
      } else {
        rupiahHtml = "<div style='margin-top:3px; font-size:11px; color:#9ca3af;'>Harga COGS tidak ditemukan di In, TITO</div>";
      }

      // 3. Analisis Lintas-Sheet (In, TITO | Daily - SO | Process - Mgmt | Waste - Mgmt)
      var causes = [];
      var dItemKey = day.toString() + "-" + cleanVItem;
      var prevItemKey = (day - 1).toString() + "-" + cleanVItem;
      var inTodayList = inDetailByDayItem[dItemKey] || [];
      var inPrevList = inDetailByDayItem[prevItemKey] || [];
      var wmQty = wmRecords[dItemKey] || 0;
      var pmQty = pmRecords[dItemKey] || 0;

      // A. Cek Double Input di In, TITO
      var isDupIn = false;
      for (var xIdx = 0; xIdx < inTodayList.length; xIdx++) {
        var dupCheckKey = day.toString() + "-" + inTodayList[xIdx].kat.toUpperCase() + "-" + cleanVItem;
        if (inDupCounter[dupCheckKey] > 1) {
          isDupIn = true;
          break;
        }
      }
      if (isDupIn) {
        causes.push("[In, TITO] Terdeteksi DOUBLE INPUT pada tanggal ini");
      }

      // B. Cek Efek Carryover / Cermin SO dari H-1
      if (day > 1 && dailySel[day - 1] !== undefined && (dailySel[day - 1] * sel < 0) && Math.abs(dailySel[day - 1]) > 0.01) {
        var prevArah = (dailySel[day - 1] < 0) ? "Lebih Pakai" : "Kurang Pakai";
        causes.push("[Daily SO] Efek Carryover: Tgl " + (day - 1) + " tercatat " + prevArah + " " + Math.abs(dailySel[day - 1]).toFixed(2) + " " + vUom + " (indikasi salah input stok akhir H-1)");
      }

      // C. Cek Kesesuaian Kemasan Utuh vs Olahan / Waste
      if (isPackMultiple) {
        if (sel > 0) {
          if (inTodayList.length > 0 || inPrevList.length > 0) {
            causes.push("[In, TITO / SO] Cek double input IN (" + nPacks + " Pack) atau stok Utuh Daily SO kelebihan " + nPacks + " Pack");
          } else {
            causes.push("[Daily SO] Stok Utuh kemungkinan kelebihan " + nPacks + " Pack (atau stok kemarin kurang " + nPacks + " Pack)");
          }
        } else {
          causes.push("[In, TITO / SO] Kemungkinan belum input IN/TI (" + nPacks + " Pack), Transfer OUT (" + nPacks + " Pack) belum dicatat, atau stok Utuh Daily SO kurang " + nPacks + " Pack");
        }
      } else {
        if (sel < 0) {
          if (meta.processed && pmQty === 0) {
            causes.push("[Process Mgmt] Belum ada input hasil proses pada tgl ini (cek hasil proses atau stok Potong di Daily SO)");
          } else if (wmQty === 0) {
            causes.push("[Waste Mgmt] Waste belum terinput (produk gagal/gosong/tester) atau salah hitung stok Potong/Open di Daily SO");
          } else {
            causes.push("[Waste / SO] Waste tercatat (" + wmQty + " " + vUom + "), namun masih selisih — cek stok Potong/Open di Daily SO");
          }
        } else {
          if (meta.processed && pmQty > 0) {
            causes.push("[Process Mgmt] Cek kelebihan input hasil timbangan proses atau stok Potong Daily SO kelebihan");
          } else {
            causes.push("[Daily SO] Cek stok Potong/Open di Daily SO (terinput lebih besar dari fisik aktual)");
          }
        }
      }

      var badgeColor = (sel < 0) ? "#dc2626" : "#d97706";
      var summaryHtml = "<span style='color:" + badgeColor + "; font-weight:700;'>" + arahLabel + " " + absSel.toFixed(2) + " " + vUom + equivNote + "</span>" +
                        "<div style='font-size:12px; color:#4b5563; margin-top:2px;'>Sys: " + sys.toFixed(2) + " | Act: " + act.toFixed(2) + " (" + pctStr + ")</div>" +
                        rupiahHtml;

      var analysisHtml = "<div style='font-size:12.5px; color:#1f2937; line-height:1.45;'>" +
                         causes.map(function(c) { return "• " + c; }).join("<br>") +
                         "</div>";

      anomaliesVar.push({
        item: vItem,
        category: currentCategory,
        date: day,
        lossRp: itemLossRp,
        isOveruse: (sel < 0),
        summary: summaryHtml,
        issue: analysisHtml
      });
    }
  }

  return {
    list: anomaliesVar,
    totalOveruseRp: totalOveruseRp,
    totalUnderuseRp: totalUnderuseRp,
    totalAllRp: totalOveruseRp + totalUnderuseRp
  };
}

/**
 * Aturan masuk temuan Variance - Usage per kategori. q = |QTY selisih|.
 *  Buah Potong & Frozen : q > 2, atau q >= 1 dan 🔴
 *  Buah Peras           : q > 0,5, atau q >= 0,5 dan 🔴
 *  Cemilan Singkong     : q >= 87,5
 *  Cemilan Kentang Gor. : q >= 200
 *  Cemilan lainnya      : q != 0 dan 🔴
 *  NPD Kurma            : q >= 50 atau 🔴
 *  NPD Air Kelapa       : q >= 200 atau 🔴
 *  NPD Daging Kelapa    : q >= 0,1 atau 🔴
 *  NPD Bakmie/Bakso/Tahu Walik : q != 0 dan 🔴
 * Kategori/item di luar daftar: tetap aturan lama (hanya 🔴).
 */
function varianceQualifies(category, cleanName, q, isRed) {
  var cat = (category || "").toString().toUpperCase();
  var n = cleanName || "";

  var isFruitCut = cat.indexOf("POTONG") > -1 || cat.indexOf("FROZEN") > -1 || cat.indexOf("BEKU") > -1;
  var isPeras = cat.indexOf("PERAS") > -1;
  var isCemilan = cat.indexOf("CEMILAN") > -1;
  var isNpd = cat.indexOf("NPD") > -1;

  if (isFruitCut) return q > 2 || (q >= 1 && isRed);
  if (isPeras) return q > 0.5 || (q >= 0.5 && isRed);

  var byName = /singkong|kentang goreng|kurma|air kelapa|daging kelapa|bakmie|bakso|tahu walik/.test(n);
  if (isCemilan || isNpd || byName) {
    if (n.indexOf("singkong") > -1) return q >= 87.5;
    if (n.indexOf("kentang goreng") > -1) return q >= 200;
    if (n.indexOf("kurma") > -1) return q >= 50 || isRed;
    if (n.indexOf("daging kelapa") > -1) return q >= 0.1 || isRed;
    if (n.indexOf("air kelapa") > -1) return q >= 200 || isRed;
    if (n.indexOf("bakmie") > -1 || n.indexOf("bakso") > -1 || n.indexOf("tahu walik") > -1) return q > 0 && isRed;
    if (isCemilan) return q > 0 && isRed;
  }
  return isRed;
}

/**
 * ============================================================================
 * 2. ANALISIS KHUSUS: PENYUSUTAN (SHRINKAGE)
 * ============================================================================
 */
function analyzePenyusutan(dataPen) {
  var anomaliesPen = [];
  var newArrMap = {};
  var newArrOrder = [];
  var EPS = 1e-9;

  for (var pRow = 2; pRow < dataPen.length; pRow++) {
    var rowTextPen = dataPen[pRow].join(" ").toLowerCase();
    if (rowTextPen.indexOf("adjust by cc") > -1) continue;

    var pSku = dataPen[pRow][0] ? dataPen[pRow][0].toString().trim().toUpperCase() : "";
    var pItem = dataPen[pRow][1];
    var pUom = dataPen[pRow][2] ? dataPen[pRow][2].toString().trim() : "Kg";

    if (!pSku || pSku === "SKU" || !pItem || typeof pItem !== "string") continue;

    for (var dayP = 1; dayP <= 31; dayP++) {
      var basePCol = 4 + ((dayP - 1) * 5);
      if (basePCol + 4 >= dataPen[pRow].length) continue;

      var lampP = dataPen[pRow][basePCol + 4];
      var isRedP = !!lampP && lampP.toString().indexOf("🔴") > -1;

      var sysP = parseFloat(dataPen[pRow][basePCol]) || 0;
      var actP = parseFloat(dataPen[pRow][basePCol + 1]) || 0;
      var varQtyP = parseFloat(dataPen[pRow][basePCol + 2]);
      var varPctP = parseFloat(dataPen[pRow][basePCol + 3]);

      if (isNaN(varQtyP)) varQtyP = actP - sysP;
      var pctNum = !isNaN(varPctP) ? varPctP * 100 : NaN;   // dalam satuan persen
      var pctEmpty = isNaN(pctNum);
      var pctText = !pctEmpty ? pctNum.toFixed(2) + "%" : "-";

      var qtyPlus = varQtyP > EPS;
      var qtyZero = Math.abs(varQtyP) <= EPS;

      if (isRedP) {
        var pctZero = !pctEmpty && Math.abs(pctNum) <= EPS;

        // 🔴, QTY 0 dan % 0/kosong: barang baru datang (utuh) -> dicatat saja, bukan temuan
        if (qtyZero && (pctEmpty || pctZero)) {
          if (sysP !== 0 || actP !== 0) {
            if (!newArrMap[pItem]) { newArrMap[pItem] = []; newArrOrder.push(pItem); }
            newArrMap[pItem].push(dayP);
          }
          continue;
        }
        // 🔴 dan % tepat 0 -> bukan temuan
        if (pctZero) continue;
        // 🔴 dan % tepat 100 -> bukan temuan
        if (!pctEmpty && Math.abs(Math.abs(pctNum) - 100) <= 1e-6) continue;
      }

      var pctOver = isRedP && !pctEmpty && Math.abs(pctNum) > 6;
      if (!qtyPlus && !pctOver) continue;

      var notePenyusutan = qtyPlus
        ? "Surplus penyusutan +" + varQtyP.toFixed(2) + " " + pUom + " (" + pctText + ") — cek timbangan hasil potong vs utuh."
        : "Susut melebihi batas: " + varQtyP.toFixed(2) + " " + pUom + " (" + pctText + ").";

      anomaliesPen.push({
        item: pItem,
        date: dayP,
        sysAct: "Sys: " + sysP.toFixed(2) + " | Act: " + actP.toFixed(2),
        issue: "<span style='color:#dc2626; font-weight:600;'>" + notePenyusutan + "</span>"
      });
    }
  }

  var newArrivals = newArrOrder.map(function(name) { return { item: name, dates: newArrMap[name] }; });
  return { list: anomaliesPen, newArrivals: newArrivals };
}


// --- SOURCE: CAR/CheckCostAndProcess.gs ---
function analyzeCostDrivers(dataCD, dataSO, dataPM, inRecords) {
  var anomaliesCD = [];

  for (var c = 2; c < dataCD.length; c++) {
    var rowText = dataCD[c].join(" ").toLowerCase();
    if (rowText.indexOf("adjust by cc") > -1) continue;

    var cdItem = dataCD[c][1];
    var cdActual = dataCD[c][13];

    if (cdItem && cdActual !== "" && !isNaN(cdActual)) {
      var valActual = parseFloat(cdActual);

      if (valActual < 0) {
        var cleanCDItem = cleanItemName(cdItem);
        var detailAnomaliHarian = [];

        for (var day = 1; day <= 31; day++) {
          var keyIn = day.toString() + "-" + cleanCDItem;
          var qtyInTito = inRecords[keyIn] || 0;

          if (qtyInTito === 0) {
            var prefixKeyCD = day.toString() + "-";
            var wordsCD = cleanCDItem.split(" ");
            for (var k in inRecords) {
              if (k.indexOf(prefixKeyCD) === 0) {
                var recNameCD = k.replace(prefixKeyCD, "");
                var matchCountCD = 0;
                for (var w = 0; w < wordsCD.length; w++) {
                  if (wordsCD[w] && recNameCD.indexOf(wordsCD[w]) > -1) matchCountCD++;
                }
                if (matchCountCD >= wordsCD.length && wordsCD.length > 0) {
                  qtyInTito = inRecords[k];
                  break;
                }
              }
            }
          }

          if (cleanCDItem.indexOf("potong") > -1 || cleanCDItem.indexOf("daging") > -1) {
            var baseName = cleanCDItem.replace("potong", "").replace("daging", "").trim();
            var hasProcessOutput = false;

            for (var p = 1; p < dataPM.length; p++) {
              var pDate = getDayNumber(dataPM[p][0]);
              var pItem = cleanItemName(dataPM[p][2]);
              if (pDate == day.toString() && pItem.indexOf(baseName) > -1) {
                var qtyHasil = parseFloat(dataPM[p][6]) || 0;
                if (qtyHasil > 0) hasProcessOutput = true;
              }
            }

            for (var s = 2; s < dataSO.length; s++) {
              if (cleanItemName(dataSO[s][2]).indexOf(baseName) > -1) {
                var baseCol = 10 + ((day - 1) * 3);
                var potongToday = parseFloat(dataSO[s][baseCol + 1]) || 0;
                var potongKmrn = (day > 1) ? (parseFloat(dataSO[s][baseCol - 2]) || 0) : 0;
                if (potongToday > potongKmrn && !hasProcessOutput) {
                  detailAnomaliHarian.push("<b>Tgl " + day + "</b>: Stok Potong naik (+" + (potongToday - potongKmrn).toFixed(2) + "), tapi tidak ada record di Process Management.");
                }
              }
            }
          } else {
            for (var s = 2; s < dataSO.length; s++) {
              if (cleanItemName(dataSO[s][2]) === cleanCDItem) {
                var baseCol = 10 + ((day - 1) * 3);
                var utuhToday = parseFloat(dataSO[s][baseCol]) || 0;
                var utuhKmrn = (day > 1) ? (parseFloat(dataSO[s][baseCol - 3]) || 0) : 0;
                var isExceptionBR = false;

                if (cleanCDItem.indexOf("bumbu rujak") > -1) {
                  isExceptionBR = hasInTitoRecord(day, "cireng", inRecords);
                }

                if (utuhToday > utuhKmrn + 0.1 && qtyInTito === 0 && !isExceptionBR) {
                  if (cleanCDItem.indexOf("bumbu rujak") > -1) {
                    detailAnomaliHarian.push("<b>Tgl " + day + "</b>: Stok SO naik (+" + (utuhToday - utuhKmrn).toFixed(2) + "), tapi tidak ada penerimaan Cireng di In TITO.");
                  } else {
                    detailAnomaliHarian.push("<b>Tgl " + day + "</b>: Stok SO naik (+" + (utuhToday - utuhKmrn).toFixed(2) + "), namun di In TITO belum di-input / salah UOM.");
                  }
                }
              }
            }
          }
        }

        var deskripsi = "Minus (" + valActual.toFixed(2) + ").<br>";
        if (detailAnomaliHarian.length > 0) {
          deskripsi += "<div style='margin-top:4px; font-size:12px; color:#991b1b;'>" + detailAnomaliHarian.join("<br>") + "</div>";
        } else {
          deskripsi += "<span style='font-size:12px; color:#6b7280;'>Penyebab: Selisih akumulasi pemakaian harian vs stok akhir SO. Periksa rekap MTD In TITO & SO.</span>";
        }

        anomaliesCD.push({ item: cdItem, issue: deskripsi });
      }
    }
  }

  return anomaliesCD;
}

function analyzeProcessManagement(dataPM) {
  var anomaliesPM = [];
  var comboTracker = {};

  for (var p = 1; p < dataPM.length; p++) {
    var rowPM = dataPM[p];
    var rowText = rowPM.join(" ").toLowerCase();
    if (rowText.indexOf("adjust by cc") > -1) continue;

    var pmDate = rowPM[0];
    var pmKategori = rowPM[1] ? rowPM[1].toString().trim() : "";
    var pmItem = rowPM[2] ? rowPM[2].toString().trim() : "";
    var pmUomIn = rowPM[3] ? rowPM[3].toString().trim() : "";
    var pmQtyProc = parseFloat(rowPM[4]) || 0;
    var pmUomOut = rowPM[5] ? rowPM[5].toString().trim() : "";
    var pmQtyHasil = parseFloat(rowPM[6]) || 0;
    var pmColor = rowPM[7] ? rowPM[7].toString().trim().toUpperCase() : "";

    if (!pmKategori || !pmItem || pmKategori.toUpperCase() === "KATEGORI") continue;

    var katUpper = pmKategori.toUpperCase();
    var itemLower = pmItem.toLowerCase();
    var uomInLower = pmUomIn.toLowerCase();
    var uomOutLower = pmUomOut.toLowerCase();
    var dateLabel = pmDate ? "Tgl " + pmDate : "Row " + (p + 1);

    if (pmColor && pmColor !== "CLEAR") {
      anomaliesPM.push({ process: pmKategori + " (" + dateLabel + ")", item: pmItem, issue: "Status belum CLEAR (" + pmColor + ")." });
    }

    // Kategori campuran 2 bahan menjadi 1 hasil (Chia Puding & Aloe Vera + Selasih)
    var isChia = katUpper.indexOf("CHIA") > -1;
    var isAloe = katUpper.indexOf("ALOE") > -1;
    var isComboMix = (isChia || isAloe);

    var isExemptEmpty = (
      itemLower.indexOf("pisang") > -1 ||
      isComboMix ||
      katUpper.indexOf("SELASIH") > -1
    );

    if (pmQtyProc > 0 && pmQtyHasil === 0 && !isExemptEmpty) {
      anomaliesPM.push({ process: pmKategori + " (" + dateLabel + ")", item: pmItem, issue: "Process QTY diisi (" + pmQtyProc + ") tapi HASIL QTY kosong/0." });
    }

    // Catat status gabungan per tanggal untuk campuran 2 bahan
    if (isComboMix) {
      var comboKey = (isChia ? "CHIA" : "ALOE") + "|" + dateLabel;
      var comboLabel = (isChia ? "Chia Puding" : "Aloe Vera + Selasih") + " (" + dateLabel + ")";
      if (!comboTracker[comboKey]) {
        comboTracker[comboKey] = { label: comboLabel, hasQtyOut: false, hasKgOut: false };
      }
      if (pmQtyHasil > 0) comboTracker[comboKey].hasQtyOut = true;
      if (uomOutLower === "kg") comboTracker[comboKey].hasKgOut = true;
    }

    if (katUpper.indexOf("AIR TEH") > -1) {
      if (itemLower.indexOf("(gram)") === -1) anomaliesPM.push({ process: "Air Teh (" + dateLabel + ")", item: pmItem, issue: "Salah Item Bahan Baku. Diinput '" + pmItem + "', Seharusnya 'Teh (Gram)'." });
      if (uomInLower !== "gram") anomaliesPM.push({ process: "Air Teh (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Input. Diinput '" + pmUomIn + "', Seharusnya 'Gram'." });
      if (uomOutLower !== "liter") anomaliesPM.push({ process: "Air Teh (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Liter'." });
    } 
    else if (katUpper.indexOf("GULA CAIR") > -1) {
      if (itemLower.indexOf("gula kuning") > -1 && itemLower.indexOf("(kg)") === -1) anomaliesPM.push({ process: "Gula Cair (" + dateLabel + ")", item: pmItem, issue: "Salah Item Bahan Baku. Diinput '" + pmItem + "', Seharusnya 'Gula kuning (Kg)'." });
      if (uomInLower !== "kg") anomaliesPM.push({ process: "Gula Cair (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Input. Diinput '" + pmUomIn + "', Seharusnya 'Kg'." });
      if (uomOutLower !== "liter") anomaliesPM.push({ process: "Gula Cair (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Liter'." });
    } 
    else if (katUpper.indexOf("BUAH PERAS") > -1) {
      var isLemon = itemLower.indexOf("lemon") > -1;
      if (itemLower.indexOf("potong") > -1 && !isLemon) {
        anomaliesPM.push({ process: "Buah Peras (" + dateLabel + ")", item: pmItem, issue: "Bahan baku proses tidak boleh berupa buah (Potong). Harus (Utuh)." });
      }
      if (isLemon && (itemLower.indexOf("potong") > -1 || itemLower.indexOf("daging") > -1)) {
        if (uomOutLower !== "kg") anomaliesPM.push({ process: "Buah Peras (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Kg'." });
      } else {
        if (uomOutLower !== "liter") anomaliesPM.push({ process: "Buah Peras (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Liter'." });
      }
    } 
    else if (katUpper.indexOf("BUAH POTONG") > -1) {
      var isLemonBP = itemLower.indexOf("lemon") > -1;
      if (itemLower.indexOf("potong") > -1 && !isLemonBP) {
        anomaliesPM.push({ process: "Buah Potong (" + dateLabel + ")", item: pmItem, issue: "Bahan baku proses tidak boleh berupa buah (Potong). Harus (Utuh)." });
      }
      if (uomOutLower !== "kg" && itemLower.indexOf("pisang") === -1 && itemLower.indexOf("kurma") === -1) {
        anomaliesPM.push({ process: "Buah Potong (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Kg'." });
      }
    } 
    else if (isChia) {
      if (itemLower.indexOf("chia") > -1 && (itemLower.indexOf("(gram)") === -1 || uomInLower !== "gram")) anomaliesPM.push({ process: "Chia Puding (" + dateLabel + ")", item: pmItem, issue: "Chia Seed harus '(Gram)' dengan UOM Input 'Gram'." });
      if (itemLower.indexOf("uht") > -1 && (itemLower.indexOf("(ml)") === -1 || uomInLower !== "ml")) anomaliesPM.push({ process: "Chia Puding (" + dateLabel + ")", item: pmItem, issue: "UHT harus '(Ml)' dengan UOM Input 'Ml'." });
      if (uomOutLower !== "" && uomOutLower !== "kg") anomaliesPM.push({ process: "Chia Puding (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Kg'." });
    } 
    else if (katUpper.indexOf("SELASIH") > -1 && !isAloe) {
      if (itemLower.indexOf("selasih") > -1 && (itemLower.indexOf("(gram)") === -1 || uomInLower !== "gram")) anomaliesPM.push({ process: "Selasih (" + dateLabel + ")", item: pmItem, issue: "Selasih harus '(Gram)' dengan UOM Input 'Gram'." });
      if (uomOutLower !== "gram") anomaliesPM.push({ process: "Selasih (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Seharusnya 'Gram'." });
    } 
    else if (isAloe) {
      if (itemLower.indexOf("aloe vera") > -1 && (itemLower.indexOf("(kg)") === -1 || uomInLower !== "kg")) anomaliesPM.push({ process: "Aloe Vera + Selasih (" + dateLabel + ")", item: pmItem, issue: "Aloe Vera harus '(Kg)' dengan UOM Input 'Kg'." });
      if (itemLower.indexOf("selasih") > -1 && (itemLower.indexOf("(gram)") === -1 || uomInLower !== "gram")) anomaliesPM.push({ process: "Aloe Vera + Selasih (" + dateLabel + ")", item: pmItem, issue: "Selasih harus '(Gram)' dengan UOM Input 'Gram'." });
      if (uomOutLower !== "" && uomOutLower !== "kg") anomaliesPM.push({ process: "Aloe Vera + Selasih (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Diinput '" + pmUomOut + "', Seharusnya 'Kg'." });
    } 
    else if (katUpper.indexOf("CREAMER") > -1) {
      if (itemLower.indexOf("creamer") > -1 && (itemLower.indexOf("(gram)") === -1 || uomInLower !== "gram")) anomaliesPM.push({ process: "Creamer Cair (" + dateLabel + ")", item: pmItem, issue: "Creamer harus '(Gram)' dengan UOM Input 'Gram'." });
      if (uomOutLower !== "liter") anomaliesPM.push({ process: "Creamer Cair (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Seharusnya 'Liter'." });
    } 
    else if (katUpper.indexOf("SALAD") > -1) {
      if (itemLower.indexOf("yoghurt") > -1 && (itemLower.indexOf("(pack)") === -1 || uomInLower !== "pack")) anomaliesPM.push({ process: "Saus Salad Buah (" + dateLabel + ")", item: pmItem, issue: "Saus Yoghurt harus '(Pack)' dengan UOM Input 'Pack'." });
      if (itemLower.indexOf("skm") > -1 && (itemLower.indexOf("(ml)") === -1 || uomInLower !== "ml")) anomaliesPM.push({ process: "Saus Salad Buah (" + dateLabel + ")", item: pmItem, issue: "SKM harus '(Ml)' dengan UOM Input 'Ml'." });
      if (uomOutLower !== "gram") anomaliesPM.push({ process: "Saus Salad Buah (" + dateLabel + ")", item: pmItem, issue: "Salah UOM Hasil. Seharusnya 'Gram'." });
    }
  }

  // Pastikan minimal salah satu dari 2 bahan campuran punya HASIL QTY & UOM Kg
  for (var cKey in comboTracker) {
    var combo = comboTracker[cKey];
    if (!combo.hasQtyOut) {
      anomaliesPM.push({ process: combo.label, item: "Campuran 2 Bahan", issue: "Kedua bahan campuran memiliki HASIL QTY kosong/0." });
    } else if (!combo.hasKgOut) {
      anomaliesPM.push({ process: combo.label, item: "Campuran 2 Bahan", issue: "Salah satu bahan campuran harus memiliki UOM Hasil 'Kg'." });
    }
  }

  return anomaliesPM;
}

// --- SOURCE: CAR/CriticalStore.gs ---
function checkCriticalRowBased(ss, sheetName, targetDate, missing) {
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    var data = sheet.getDataRange().getValues();
    var hasData = false;
    for (var r = 1; r < data.length; r++) {
      if (isDateMatch(data[r][0], targetDate)) {
        var isRowEmpty = true;
        for (var c = 1; c < Math.min(data[r].length, 6); c++) {
          if (data[r][c] && data[r][c].toString().trim() !== "") {
            isRowEmpty = false;
            break;
          }
        }
        if (!isRowEmpty) {
          hasData = true;
          break;
        }
      }
    }
    if (!hasData) missing.push(sheetName);
  } else {
    missing.push(sheetName + ' (Sheet Tidak Ada)');
  }
}

function checkCriticalStore(url, targetDate) {
  try {
    var matches = url.match(/[-\w]{25,}/);
    if (!matches) throw new Error("Invalid URL");
    var ss = SpreadsheetApp.openById(matches[0]);
    var missing = [];

    // 1. Cek Daily - SO
    var sheetSO = ss.getSheetByName('Daily - SO');
    if (sheetSO) {
      var dataSO = sheetSO.getDataRange().getValues();
      var hasDataSO = false;
      var baseCol = 10 + ((targetDate - 1) * 3);
      for (var i = 2; i < dataSO.length; i++) {
        if (baseCol < dataSO[i].length) {
          var utuh = parseFloat(dataSO[i][baseCol]) || 0;
          var potong = parseFloat(dataSO[i][baseCol + 1]) || 0;
          if (utuh > 0 || potong > 0) {
            hasDataSO = true;
            break;
          }
        }
      }
      if (!hasDataSO) missing.push('Daily SO');
    } else {
      missing.push('Daily SO (Sheet Tidak Ada)');
    }

    // 2. Cek Kitchen Supplies - SO
    var sheetKS = ss.getSheetByName('Kitchen Supplies - SO');
    if (sheetKS) {
      var dataKS = sheetKS.getDataRange().getValues();
      var hasDataKS = false;
      var dateColIndexes = [];

      for (var r = 0; r < Math.min(dataKS.length, 3); r++) {
        for (var c = 0; c < dataKS[r].length; c++) {
          var cellVal = dataKS[r][c];
          if (cellVal) {
            var cellStr = cellVal.toString().trim();
            var numMatch = cellStr.match(/\d+/);
            if (numMatch && parseInt(numMatch[0], 10) === parseInt(targetDate, 10)) {
              dateColIndexes.push(c);
              dateColIndexes.push(c + 1);
            } else if (cellVal instanceof Date && cellVal.getDate() == targetDate) {
              dateColIndexes.push(c);
              dateColIndexes.push(c + 1);
            }
          }
        }
      }

      if (dateColIndexes.length > 0) {
        for (var i = 4; i < dataKS.length; i++) {
          for (var idx = 0; idx < dateColIndexes.length; idx++) {
            var cCol = dateColIndexes[idx];
            if (cCol < dataKS[i].length) {
              var val = parseFloat(dataKS[i][cCol]);
              if (!isNaN(val) && val > 0) {
                hasDataKS = true;
                break;
              }
            }
          }
          if (hasDataKS) break;
        }
      } else {
        for (var r = 1; r < dataKS.length; r++) {
          if (isDateMatch(dataKS[r][0], targetDate)) {
            for (var c = 1; c < Math.min(dataKS[r].length, 6); c++) {
              if (dataKS[r][c] !== "") {
                hasDataKS = true;
                break;
              }
            }
          }
          if (hasDataKS) break;
        }
      }

      if (!hasDataKS) missing.push('Kitchen Supplies - SO');
    } else {
      missing.push('Kitchen Supplies - SO (Sheet Tidak Ada)');
    }

    // 3. Cek In, TITO
    checkCriticalRowBased(ss, 'In, TITO', targetDate, missing);

    // 4. Cek Waste Management / Penyusutan
    var sheetWM = ss.getSheetByName('Waste Management') || ss.getSheetByName('Waste - Management');
    if (sheetWM) {
      checkCriticalRowBased(ss, sheetWM.getName(), targetDate, missing);
    } else {
      var sheetPen = ss.getSheetByName('Penyusutan');
      if (sheetPen) {
        var dataPen = sheetPen.getDataRange().getValues();
        var hasPen = false;
        var penBaseCol = 4 + ((targetDate - 1) * 5);
        for (var i = 2; i < dataPen.length; i++) {
          if (penBaseCol < dataPen[i].length) {
            var qtySys = parseFloat(dataPen[i][penBaseCol]) || 0;
            var qtyAct = parseFloat(dataPen[i][penBaseCol + 1]) || 0;
            if (qtySys > 0 || qtyAct > 0) {
              hasPen = true;
              break;
            }
          }
        }
        if (!hasPen) missing.push('Waste Management / Penyusutan');
      } else {
        missing.push('Waste Management (Sheet Tidak Ada)');
      }
    }

    // 5. Cek Process Management
    checkCriticalRowBased(ss, 'Process - Management', targetDate, missing);

    return { success: true, missing: missing };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// --- SOURCE: CAR/Diagnose.gs ---
// Jalankan fungsi cekSetup() dari editor Apps Script (pilih cekSetup > Run),
// lalu lihat hasilnya di "Execution log" di bagian bawah.
function cekSetup() {
  var wajib = [
    'doGet', 'include', 'checkSheetAnomaly', 'checkCriticalStore',
    'getDriveTree', 'getStores',
    'extractSpreadsheetId', 'cleanItemName', 'getDayNumber', 'formatRupiah',
    'buildPriceMap', 'sortByDateAsc', 'isDateMatch', 'hasInTitoRecord',
    'prepareWasteAndProcessRecords', 'buildMasterUOM', 'analyzeInTito',
    'analyzeDailySO', 'analyzeVarianceUsage', 'analyzePenyusutan',
    'analyzeCostDrivers', 'analyzeProcessManagement'
  ];
  var hilang = [];
  wajib.forEach(function (nama) {
    var ada = false;
    try { ada = (typeof this[nama] === 'function') || (eval('typeof ' + nama) === 'function'); } catch (e) {}
    Logger.log((ada ? 'OK      ' : 'HILANG  ') + nama);
    if (!ada) hilang.push(nama);
  });
  Logger.log('');
  Logger.log(hilang.length ? ('FUNGSI HILANG: ' + hilang.join(', ')) : 'Semua fungsi lengkap.');
}

// --- SOURCE: CAR/Main.gs ---
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Checker Anomali Store')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function checkSheetAnomaly(sheetUrl) {
  try {
    var ssId = extractSpreadsheetId(sheetUrl);
    var ss = SpreadsheetApp.openById(ssId);

    var fileName = ss.getName();
    var storeName = fileName;
    if (fileName.indexOf("-") > -1) {
      var parts = fileName.split("-");
      storeName = parts[parts.length - 1].trim();
    }

    // Ambil semua sheet yang dibutuhkan
    var sheetSO = ss.getSheetByName('Daily - SO');
    var sheetInTito = ss.getSheetByName('In, TITO');
    var sheetVar = ss.getSheetByName('Variance - Usage');
    var sheetPen = ss.getSheetByName('Penyusutan');
    var sheetCD = ss.getSheetByName('Cost Drivers');
    var sheetPM = ss.getSheetByName('Process - Management');
    var sheetWM = ss.getSheetByName('Waste - Management') || ss.getSheetByName('Waste Management');

    if (!sheetSO || !sheetInTito || !sheetVar || !sheetPen || !sheetCD) {
      throw new Error("Gagal menemukan salah satu sheet utama.");
    }

    var dataSO = sheetSO.getDataRange().getValues();
    var dataInTito = sheetInTito.getDataRange().getValues();
    var dataVar = sheetVar.getDataRange().getValues();
    var dataPen = sheetPen.getDataRange().getValues();
    var dataCD = sheetCD.getDataRange().getValues();
    var dataPM = sheetPM ? sheetPM.getDataRange().getValues() : [];
    var dataWM = sheetWM ? sheetWM.getDataRange().getValues() : [];

    // 1. Persiapan data referensi lintas-sheet & tabel harga COGS
    var prepRecords = prepareWasteAndProcessRecords(dataWM, dataPM);
    var masterUOM = buildMasterUOM(dataSO);
    var priceMap = buildPriceMap(dataInTito);

    // 2. Analisa tiap modul sheet
    var inTitoResult = analyzeInTito(sheetInTito, dataInTito, masterUOM);
    var anomaliesSO = analyzeDailySO(dataSO, inTitoResult.inRecords);
    var varResult = analyzeVarianceUsage(dataVar, {
      inDetailByDayItem: inTitoResult.inDetailByDayItem,
      inDupCounter: inTitoResult.inDupCounter,
      wmRecords: prepRecords.wmRecords,
      pmRecords: prepRecords.pmRecords,
      priceMap: priceMap
    });
    var penResult = analyzePenyusutan(dataPen);
    var anomaliesPen = penResult.list;
    var anomaliesCD = analyzeCostDrivers(dataCD, dataSO, dataPM, inTitoResult.inRecords);
    var anomaliesPM = analyzeProcessManagement(dataPM);

    // 3. Urutkan hasil berdasarkan tanggal (1 - 31)
    anomaliesSO.sort(sortByDateAsc);
    varResult.list.sort(sortByDateAsc);
    anomaliesPen.sort(sortByDateAsc);
    inTitoResult.anomaliesInTito.sort(sortByDateAsc);

    return {
      success: true,
      storeName: storeName,
      spreadsheetUrl: (typeof ss.getUrl === 'function' ? ss.getUrl() : '') || ('https://docs.google.com/spreadsheets/d/' + ssId + '/edit'),
      anomaliesSO: anomaliesSO,
      anomaliesVar: varResult.list,
      varianceSummaryRp: {
        overuseRp: formatRupiah(varResult.totalOveruseRp),
        underuseRp: formatRupiah(varResult.totalUnderuseRp),
        totalRp: formatRupiah(varResult.totalAllRp)
      },
      anomaliesPen: anomaliesPen,
      newArrivalsPen: penResult.newArrivals,
      anomaliesInTito: inTitoResult.anomaliesInTito,
      anomaliesCD: anomaliesCD,
      anomaliesPM: anomaliesPM
    };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

  return {
    getDriveTree: getDriveTree,
    getStores: getStores,
    checkSheetAnomaly: checkSheetAnomaly,
    checkCriticalStore: checkCriticalStore,
    cekSetup: cekSetup
  };
})();

function getDriveTree(forceRefresh) {
  return CAR_Module.getDriveTree(forceRefresh);
}

function getStores(monthFolderId) {
  return CAR_Module.getStores(monthFolderId);
}

function checkSheetAnomaly(sheetUrl) {
  return CAR_Module.checkSheetAnomaly(sheetUrl);
}

function checkCriticalStore(url, targetDate) {
  return CAR_Module.checkCriticalStore(url, targetDate);
}

function cekSetup() {
  return CAR_Module.cekSetup();
}
