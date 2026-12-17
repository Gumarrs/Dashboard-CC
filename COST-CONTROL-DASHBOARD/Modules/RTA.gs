/**
 * ============================================================================
 * MODULE: RTA (Return Tracking & Approval)
 * ============================================================================
 * Original business logic preserved verbatim inside isolated module namespace.
 */
var RTA_Module = (function () {
// --- SOURCE: RTA/Code.gs ---
/**
 * RTA — Return Tracking  Approval
 * Sumber: Spreadsheet "2. Response Retur" > tab "RETUR BUAH"
 */

const CONFIG = {
  SHEET_ID: '1_xUcuuOPpNw6C8pwDQPsGrA8da_YTN5w-LglC6wrWvc',
  SHEET_NAME: 'RETUR BUAH',
  HEADER_ROW: 1,
  TZ: 'Asia/Jakarta',
  // Index kolom (mulai dari 0). A=0, B=1, C=2, ... Z=25
  // Ubah di sini kalau urutan kolom di sheet berubah.
  COL: {
    timestamp: 0,      // A  Timestamp
    area: 1,           // B  Pilih area
    kategori: 2,       // C  KATEGORI PENGAJUAN
    outlet: 3,         // D  NAMA OUTLET
    picRetur: 4,       // E  NAMA PIC
    jabatanRetur: 5,   // F  JABATAN
    poRetur: 6,        // G  TANGGAL PO
    datangRetur: 7,    // H  TANGGAL KEDATANGAN
    buahRetur: 8,      // I  BUAH / BAHAN BAKU RETUR
    qtySebelumnya: 9,  // J  QTY RETUR (sebelumnya)
    qty: 10,           // K  QTY
    alasanDetail: 11,  // L  ALASAN DETAIL BUAH DIRETUR
    fotoRetur: 12,     // M  UPLOAD FOTO BUAH BESERTA TIMBANGAN
    alasanRetur: 13,   // N  ALASAN RETUR
    buktiRetur: 14,    // O  BUKTI PENDUKUNG (retur)
    picIssue: 15,      // P  NAMA PIC
    jabatanIssue: 16,  // Q  JABATAN
    poIssue: 17,       // R  TANGGAL PO
    datangIssue: 18,   // S  TANGGAL KEDATANGAN
    buahIssue: 19,     // T  BUAH / BAHAN BAKU YANG DIRETUR
    kategoriIssue: 20, // U  KATEGORI ISSUE
    deskripsi: 21,     // V  DESKRIPSI PERMASALAHAN
    buktiIssue: 22,    // W  BUKTI PENDUKUNG
    followUp: 23,      // X  FOLLOW UP PURCHASING
    approval: 24,      // Y  APPROVAL (checkbox)
    progress: 25       // Z  PROGRESS STATUS
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RTA — Retur Tracking & Approval')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Ambil semua data, dinormalisasi jadi satu bentuk baris. */
function getData() {
  const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) throw new Error('Sheet "' + CONFIG.SHEET_NAME + '" tidak ditemukan');

  const lastRow = sh.getLastRow();
  const startRow = CONFIG.HEADER_ROW + 1;
  if (lastRow < startRow) return { rows: [], updatedAt: nowStr_() };

  const values = sh.getRange(startRow, 1, lastRow - CONFIG.HEADER_ROW, 26).getValues();
  const C = CONFIG.COL;
  const rows = [];

  values.forEach(function (r, i) {
    const g = function (k) { return r[C[k]]; };

    const outlet = txt_(g('outlet'));
    const buahR = txt_(g('buahRetur'));
    const buahI = txt_(g('buahIssue'));
    const ts = g('timestamp');
    if (!ts && !outlet && !buahR && !buahI) return; // baris kosong

    const hasIssue = !!(txt_(g('kategoriIssue')) || txt_(g('deskripsi')) || txt_(g('buktiIssue')));
    const hasRetur = !!(buahR || txt_(g('qty')) || txt_(g('alasanRetur')) ||
                        txt_(g('buktiRetur')) || txt_(g('fotoRetur')));
    let jenis = 'Retur';
    if (hasIssue && hasRetur) jenis = 'Retur + Issue';
    else if (hasIssue) jenis = 'Issue Kualitas';

    const approved = isTrue_(g('approval'));
    const followUp = txt_(g('followUp'));
    let status = 'Belum Follow Up';
    if (approved) status = 'Approved';
    else if (followUp) status = 'Menunggu Approval';

    const fotoIds = extractIds_(g('fotoRetur'));
    const buktiReturIds = extractIds_(g('buktiRetur'));
    const buktiIssueIds = extractIds_(g('buktiIssue'));

    rows.push({
      row: startRow + i,
      timestamp: fmt_(ts, true),
      area: txt_(g('area')),
      kategori: txt_(g('kategori')),
      outlet: outlet,
      jenis: jenis,
      pic: txt_(g('picRetur')) || txt_(g('picIssue')),
      jabatan: txt_(g('jabatanRetur')) || txt_(g('jabatanIssue')),
      tglPO: fmt_(g('poRetur') || g('poIssue'), false),
      tglDatang: fmt_(g('datangRetur') || g('datangIssue'), false),
      item: buahR || buahI,
      qtySebelumnya: txt_(g('qtySebelumnya')),
      qty: txt_(g('qty')),
      alasanDetail: txt_(g('alasanDetail')),
      alasanRetur: txt_(g('alasanRetur')),
      kategoriIssue: txt_(g('kategoriIssue')),
      deskripsi: txt_(g('deskripsi')),
      followUp: followUp,
      approved: approved,
      status: status,
      progress: txt_(g('progress')),
      images: uniq_(fotoIds.concat(buktiReturIds, buktiIssueIds)),
      fotoIds: fotoIds,
      buktiReturIds: buktiReturIds,
      buktiIssueIds: buktiIssueIds
    });
  });

  return { rows: rows, updatedAt: nowStr_() };
}

/** Fallback preview: ambil gambar dari Drive sebagai base64 (dipakai kalau thumbnail gagal). */
function getImageBase64(fileId) {
  try {
    const f = DriveApp.getFileById(fileId);
    const blob = f.getBlob();
    const type = blob.getContentType();
    if (type.indexOf('image/') !== 0) return { ok: false, error: 'Bukan file gambar (' + type + ')' };
    if (blob.getBytes().length > 6 * 1024 * 1024) return { ok: false, error: 'File terlalu besar' };
    return { ok: true, data: 'data:' + type + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/* ---------- helper ---------- */

function txt_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return fmt_(v, false);
  return String(v).trim();
}

function isTrue_(v) {
  if (v === true) return true;
  return String(v).trim().toUpperCase() === 'TRUE';
}

function fmt_(v, withTime) {
  if (!v) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, CONFIG.TZ, withTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  return String(v).trim();
}

function nowStr_() {
  return Utilities.formatDate(new Date(), CONFIG.TZ, 'dd MMM yyyy HH:mm');
}

function extractIds_(v) {
  const s = txt_(v);
  if (!s) return [];
  const out = [];
  const re = /(?:id=|\/d\/)([-\w]{20,})/g;
  let m;
  while ((m = re.exec(s)) !== null) out.push(m[1]);
  return out;
}

function uniq_(arr) {
  return arr.filter(function (x, i) { return arr.indexOf(x) === i; });
}

  return {
    getData: getData,
    getImageBase64: getImageBase64
  };
})();

function getData() {
  return RTA_Module.getData();
}

function getImageBase64(fileId) {
  return RTA_Module.getImageBase64(fileId);
}
