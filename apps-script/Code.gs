/**
 * Courage — penampung data Desa Quest Arcade di Google Sheets
 * ------------------------------------------------------------
 * 1. Buka script.google.com → Proyek baru (atau dari Sheet: Ekstensi → Apps Script).
 * 2. Hapus isi Code.gs, tempel seluruh file ini, simpan. Data masuk ke Sheet SHEET_ID di bawah.
 * 3. Terapkan → Deployment baru → jenis: Aplikasi web
 *      Jalankan sebagai : Saya
 *      Yang memiliki akses : Siapa saja
 *    Izinkan akses saat diminta, lalu salin URL aplikasi web (berakhiran /exec).
 * 4. Masukkan URL itu ke game (SHEET_URL di index.html).
 *
 * Tab "Check-in" : satu baris per check-in (foto disimpan di folder Drive
 *                  "Courage - Foto check-in", link-nya di kolom Foto)
 * Tab "Skor"     : satu baris per permainan yang selesai
 * GET ...?board=1 → papan skor (100 teratas) dalam bentuk JSON
 */

// Google Sheet tujuan: "Courage - Data"
const SHEET_ID = '1AtHUpA59Fix4LDl7vcNtBos3lIbwNwZv8cJnCdv0Cbw';

const TAB_CHECKIN = 'Check-in';
const TAB_SKOR = 'Skor';
const PHOTO_FOLDER = 'Courage - Foto check-in';

const HEAD_CHECKIN = ['Waktu', 'Nomor helm', 'Mission', 'Courage level', 'Judul episode',
  'Cerita', 'Harapan Tahap 3', 'Foto'];
const HEAD_SKOR = ['Waktu', 'Nomor helm / Tim', 'Karakter', 'Skor', 'Gelar', 'Nilai diraih',
  'Level terakhir', 'Selesai'];

/** Opsional: jalankan sekali dari editor untuk membuat kedua tab dan folder foto. */
function setup() {
  tab_(TAB_CHECKIN, HEAD_CHECKIN);
  tab_(TAB_SKOR, HEAD_SKOR);
  folder_();
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.type === 'checkin') saveCheckin_(d);
    else if (d.type === 'score') saveScore_(d);
    else return json_({ ok: false, error: 'tipe tidak dikenal' });
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.board) return json_({ ok: true, board: board_() });
  return json_({ ok: true, info: 'Courage aktif. Tambahkan ?board=1 untuk papan skor.' });
}

/* ---------- penyimpanan ---------- */

function saveCheckin_(d) {
  const sh = tab_(TAB_CHECKIN, HEAD_CHECKIN);
  let foto = '';
  try { if (d.foto) foto = savePhoto_(d.foto, d.helm); } catch (err) { foto = 'Foto gagal disimpan'; }
  sh.appendRow([
    new Date(),
    "'" + txt_(d.helm, 12).replace(/^'/, ''), // tetap teks, supaya 07 tidak jadi 7
    txt_(d.mission, 80),
    txt_(d.level, 40),
    txt_(d.judul, 100),
    txt_(d.cerita, 650),
    txt_(d.harapan, 650),
    foto
  ]);
}

function saveScore_(d) {
  const skor = num_(d.skor, 0, 999999);
  if (skor === null) throw new Error('Skor tidak valid');
  const sh = tab_(TAB_SKOR, HEAD_SKOR);
  sh.appendRow([
    new Date(),
    "'" + txt_(d.helm, 24).replace(/^'/, ''),
    txt_(d.karakter, 30),
    skor,
    txt_(d.gelar, 40),
    txt_(d.nilai, 200),
    num_(d.level, 0, 9) || '',
    d.selesai ? 'Ya' : 'Belum'
  ]);
}

function board_() {
  const sh = tab_(TAB_SKOR, HEAD_SKOR);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD_SKOR.length).getValues()
    .filter(r => String(r[1]) && typeof r[3] === 'number')
    .map(r => ({
      n: String(r[1]).replace(/^'/, '').slice(0, 24),
      c: String(r[2]).slice(0, 30),
      s: r[3],
      t: r[0] instanceof Date ? r[0].getTime() : 0
    }))
    .sort((a, b) => b.s - a.s)
    .slice(0, 100);
}

/** Simpan foto (data URL base64) ke folder Drive, kembalikan link-nya. */
function savePhoto_(dataUrl, helm) {
  const m = /^data:(image\/(jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/.exec(String(dataUrl));
  if (!m) return '';
  const bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > 6 * 1024 * 1024) return 'Foto terlalu besar';
  const ext = m[2] === 'jpeg' ? 'jpg' : m[2];
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd-HHmmss');
  const name = 'helm-' + (String(helm || 'x').replace(/[^0-9A-Za-z]/g, '') || 'x') + '-' + stamp + '.' + ext;
  return folder_().createFile(Utilities.newBlob(bytes, m[1], name)).getUrl();
}

function folder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

/* ---------- bantuan ---------- */

function tab_(name, head) {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Bersihkan teks dan cegah rumus spreadsheet (=, +, -, @) dari input pemain. */
function txt_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function num_(v, min, max) {
  const n = Number(v);
  if (!isFinite(n) || n < min || n > max) return null;
  return Math.round(n);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
