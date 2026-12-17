/**
 * ============================================================================
 * MODULE: RMD (Raw Material Diagnostic)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var RMD_Module = (function () {
// --- SOURCE: RMD/Code.gs ---
/**
 * RMD (Raw Material Diagnostic)
 * File .xlsx dikonversi hanya saat berubah; hasil bacanya disimpan di cache.
 */
const SOURCE_XLSX_ID = '1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5';
const SKIP_SHEETS = ['Laporan_Cek', 'Riwayat_Item'];
const CHUNK = 30000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RMD · Raw Material Diagnostic')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Jalankan SEKALI dari editor: menyiapkan data di belakang layar tiap 5 menit. */
function pasangTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'getAllData')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('getAllData').timeBased().everyMinutes(5).create();
  getAllData();
}

function getSource_(force) {
  const props = PropertiesService.getScriptProperties();
  const ver = Drive.Files.get(SOURCE_XLSX_ID, { fields: 'modifiedTime', supportsAllDrives: true }).modifiedTime;
  const fresh = () => !force && props.getProperty('VER') === ver;
  if (fresh()) return { id: props.getProperty('ID'), ver: ver };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (fresh()) return { id: props.getProperty('ID'), ver: ver };
    const old = props.getProperty('ID');
    const copy = Drive.Files.copy(
      { name: 'CACHE_MASTER_BAHAN_BAKU (jangan dihapus)', mimeType: MimeType.GOOGLE_SHEETS },
      SOURCE_XLSX_ID, { supportsAllDrives: true });
    props.setProperties({ ID: copy.id, VER: ver });
    if (old) try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {}
    return { id: copy.id, ver: ver };
  } finally {
    lock.releaseLock();
  }
}

function cacheGet_(key) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get(key));
  if (!n) return null;
  const keys = Array.from({ length: n }, (_, i) => key + '_' + i);
  const parts = cache.getAll(keys);
  if (keys.some(k => !parts[k])) return null;
  return JSON.parse(keys.map(k => parts[k]).join(''));
}

function cachePut_(key, value) {
  try {
    const s = JSON.stringify(value), map = {};
    let n = 0;
    for (let i = 0; i < s.length; i += CHUNK) map[key + '_' + n++] = s.slice(i, i + CHUNK);
    map[key] = String(n);
    CacheService.getScriptCache().putAll(map, 21600);
  } catch (e) {}
}

/** Semua periode dibaca sekali per versi file. */
function readAll_(src) {
  let all = cacheGet_('ALL_' + src.ver);
  if (all) return all;
  all = { periods: [], data: {}, lastSync: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm') };
  SpreadsheetApp.openById(src.id).getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (SKIP_SHEETS.indexOf(name) >= 0) return;
    all.periods.push(name);
    all.data[name] = parse_(sheet.getDataRange().getDisplayValues());
  });
  cachePut_('ALL_' + src.ver, all);
  return all;
}

function parse_(data) {
  const fields = ['code', 'nama', 'uom', 'isi', 'kategori', 'harga', 'satuDusIsi', 'supplier'];
  const items = data.map((r, i) => {
    const x = { baris: i + 1 };
    fields.forEach((f, c) => x[f] = String(r[c] || '').trim());
    return x;
  }).slice(1).filter(x => x.code || x.nama);

  const count = {};
  items.forEach(x => { const c = x.code.toUpperCase(); if (c) count[c] = (count[c] || 0) + 1; });
  const empty = v => !v || v === '-';
  items.forEach(x => {
    const s = [];
    if (!x.code) s.push('Code kosong');
    if (count[x.code.toUpperCase()] > 1) s.push('Code duplikat');
    if (!x.uom) s.push('UOM kosong');
    if (empty(x.isi)) s.push('Isi kosong');
    if (x.uom.toLowerCase() === 'dus' && empty(x.satuDusIsi)) s.push('1 Dus Isi belum diisi');
    if (!(Number(x.harga.replace(/[^0-9.-]+/g, '')) > 0)) s.push('Harga kosong/0');
    if (!x.supplier) s.push('Supplier kosong');
    x.issues = s;
  });
  return items;
}

/** Muatan awal: hanya periode terakhir, dan kosong kalau browser sudah punya versi terbaru. */
function getStart(opt) {
  const src = getSource_(opt.force);
  const all = readAll_(src);
  const res = { ver: src.ver, lastSync: all.lastSync };
  if (opt.force || opt.ver !== src.ver) {
    res.periods = all.periods;
    res.current = all.periods[all.periods.length - 1];
    res.rows = all.data[res.current];
  }
  return res;
}

function getAllData() {
  const src = getSource_(false);
  return { ver: src.ver, data: readAll_(src).data };
}

  return {
    pasangTrigger: pasangTrigger,
    getStart: getStart,
    getAllData: getAllData
  };
})();

function pasangTrigger() {
  return RMD_Module.pasangTrigger();
}

function getStart(opt) {
  return RMD_Module.getStart(opt);
}

function getAllData() {
  return RMD_Module.getAllData();
}
