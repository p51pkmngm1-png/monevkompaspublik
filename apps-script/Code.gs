/**
 * MONEV KOMPAS PUBLIK — backend survei pasien (Google Apps Script)
 * Spreadsheet: monev kompas publik
 *
 * File di project Apps Script:
 *   - Code.gs   → isi file ini
 *   - Index     → isi Index.html (buat lewat File > New > HTML, beri nama "Index")
 *
 * Langkah: jalankan fungsi setup() sekali (izinkan akses), lalu
 * Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 */

const SPREADSHEET_ID = '1I5wSNVslGp3bNP9fYCDf9mHr4r2an1LuNXBLq8Cphns';
const SHEET_NAME = 'Respons Survei';

const ITEMS = [
  ['A1', 'A1 Orientasi pada Customer'],
  ['A2', 'A2 Klarifikasi Kebutuhan'],
  ['A3', 'A3 Komunikasi Jelas'],
  ['A4', 'A4 Respons & Pengendalian Situasi'],
  ['A5', 'A5 Ownership & Koordinasi'],
  ['A6', 'A6 Closure & Tindak Lanjut'],
  ['A7', 'A7 Efektivitas Waktu'],
  ['B1', 'B1 Orientasi pada Customer'],
  ['B2', 'B2 Klarifikasi Kebutuhan'],
  ['B3', 'B3 Komunikasi Jelas'],
  ['B4', 'B4 Respons & Pengendalian Situasi'],
  ['B5', 'B5 Ownership & Koordinasi'],
  ['B6', 'B6 Closure & Tindak Lanjut'],
  ['B7', 'B7 Efektivitas Waktu']
];
const ITEM_IDS = ITEMS.map(i => i[0]);

const HEADERS = [
  'Response ID', 'Timestamp Server', 'Waktu Perangkat', 'Tanggal Kunjungan',
  'Jenis Kelamin', 'Usia', 'Pendidikan', 'Pekerjaan', 'Mengisi Sebagai', 'Jenis Kunjungan', 'Cara Bayar',
  'Unit Pelayanan', 'Nama Petugas',
  ...ITEMS.map(i => i[1]),
  'Rata-rata A (Profesional & Tanggung Jawab)', 'Rata-rata B (Kerja Sama & Transparan)',
  'Rata-rata Keseluruhan', 'Indeks (0-100)', 'Kategori',
  'C1 Kepuasan (0-4)', 'C2 Rekomendasi'
];

/* ---------- Web app ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MONEV KOMPAS PUBLIK')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- Dipanggil dari halaman di GitHub Pages (fetch POST, body JSON sebagai text/plain) ---------- */
function doPost(e) {
  let result;
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    result = submitSurvey(payload);
  } catch (err) {
    result = { success: false, message: 'Format data tidak valid.' };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Setup: jalankan sekali dari editor ---------- */
function setup() {
  const sh = getSheet_();
  Logger.log('Siap. Sheet: ' + sh.getName() + ', kolom: ' + HEADERS.length);
}

/**
 * Mengembalikan sheet respons dengan header yang benar.
 * - Sheet "Respons Survei" yang masih kosong (hanya header lama) → header diganti.
 * - Kalau sudah berisi data versi lama → data lama dibiarkan,
 *   respons baru masuk ke sheet "Respons Survei v2".
 */
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);

  const lastCol = Math.max(sh.getLastColumn(), 1);
  const current = sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(String);
  const sameHeader = current.length === HEADERS.length && current.every((h, i) => h === HEADERS[i]);

  if (!sameHeader) {
    if (sh.getLastRow() <= 1) {
      sh.clear();
      writeHeader_(sh);
    } else {
      const v2 = SHEET_NAME + ' v2';
      sh = ss.getSheetByName(v2) || ss.insertSheet(v2);
      if (sh.getLastRow() === 0) writeHeader_(sh);
    }
  }
  return sh;
}

function writeHeader_(sh) {
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#145c50').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
}

/* ---------- Perhitungan ---------- */
/** Rata-rata skala 0–4; jawaban "TA" (tidak mengalami) tidak dihitung. */
function avg_(answers, ids) {
  const nums = ids
    .map(id => answers[id])
    .filter(v => v !== 'TA' && v !== '' && v != null && !isNaN(Number(v)))
    .map(Number);
  if (!nums.length) return '';
  return round2_(nums.reduce((a, b) => a + b, 0) / nums.length);
}

function round2_(x) { return Math.round(x * 100) / 100; }

function kategori_(x) {
  if (x === '') return '';
  if (x >= 3.21) return 'Sangat baik';
  if (x >= 2.41) return 'Baik';
  if (x >= 1.61) return 'Cukup';
  if (x >= 0.81) return 'Kurang';
  return 'Sangat kurang';
}

function clean_(v, max) {
  let s = String(v == null ? '' : v).slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // cegah teks dibaca sebagai rumus
  return s;
}

/* ---------- Dipanggil dari Index.html: google.script.run.submitSurvey(payload) ---------- */
function submitSurvey(p) {
  if (!p || !p.responseId || !p.answers) {
    return { success: false, message: 'Data tidak lengkap.' };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (e) {
    return { success: false, message: 'Server sedang sibuk, coba lagi sebentar.' };
  }
  try {
    const sh = getSheet_();

    // Tolak data dobel (kiriman ulang setelah koneksi putus)
    const last = sh.getLastRow();
    if (last > 1) {
      const found = sh.getRange(2, 1, last - 1, 1)
        .createTextFinder(String(p.responseId)).matchEntireCell(true).findNext();
      if (found) return { success: true, duplicate: true };
    }

    const a = p.answers || {};
    const rataA = avg_(a, ITEM_IDS.slice(0, 7));
    const rataB = avg_(a, ITEM_IDS.slice(7));
    const parts = [rataA, rataB].filter(v => v !== '');
    const rataTotal = parts.length ? round2_(parts.reduce((x, y) => x + y, 0) / parts.length) : '';
    const indeks = rataTotal === '' ? '' : Math.round(rataTotal / 4 * 1000) / 10;

    const row = [
      clean_(p.responseId, 60), new Date(), clean_(p.clientTime, 40), clean_(p.date, 20),
      clean_(p.gender), clean_(p.age), clean_(p.education), clean_(p.job),
      clean_(p.respondent), clean_(p.visit), clean_(p.payment),
      clean_(p.unit), clean_(p.staffName, 100),
      ...ITEM_IDS.map(id => {
        const v = a[id];
        return (v == null || v === '' || v === 'TA') ? '' : Number(v);
      }),
      rataA, rataB, rataTotal, indeks, kategori_(rataTotal),
      (p.c1 === '' || p.c1 == null) ? '' : Number(p.c1),
      clean_(p.c2)
    ];
    sh.appendRow(row);
    return { success: true };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Uji coba dari editor (opsional) ---------- */
function testSubmit() {
  const answers = {};
  ITEM_IDS.forEach((id, i) => answers[id] = String(i % 5));
  const res = submitSurvey({
    responseId: 'TEST-' + Date.now(), clientTime: new Date().toISOString(), date: '2026-11-20',
    gender: 'Perempuan', age: '20–39 th', respondent: 'Pasien', visit: 'Kunjungan ulang', payment: 'BPJS/JKN',
    unit: 'Farmasi', staffName: '', answers: answers, c1: '3', c2: 'Ya'
  });
  Logger.log(JSON.stringify(res));
}
