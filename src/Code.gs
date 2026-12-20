/**
 * Aplikasi Perpustakaan - Google Sheets + Apps Script
 * Jalankan setup() sekali untuk membuat sheet, lalu Deploy > Web app.
 */
const SH_BUKU = 'Buku';
const SH_PINJAM = 'Peminjaman';
const H_BUKU = ['Kode', 'ISBN', 'Judul', 'Penulis', 'Penerbit', 'Tahun', 'Eksemplar', 'Tersedia', 'Cover', 'Ditambahkan',
                'Jenjang', 'Klasifikasi', 'Kategori', 'No. Panggil', 'Rak', 'FileId', 'Format'];
const KATEGORI = {
  '000': 'Karya Umum & Informatika',
  '001': 'Metodologi Penelitian',
  '004': 'Komputer & Pemrograman',
  '030': 'Referensi (kamus, ensiklopedi)',
  '070': 'Komunikasi & Jurnalistik',
  '100': 'Filsafat & Psikologi',
  '150': 'Psikologi',
  '158': 'Motivasi & Pengembangan Diri',
  '200': 'Agama',
  '297': 'Islam',
  '2971': 'Al-Quran & Tafsir',
  '2972': 'Hadis',
  '2973': 'Fikih & Akhlak',
  '2979': 'Sirah & Sejarah Islam',
  '300': 'Ilmu Sosial',
  '301': 'Sosiologi & Antropologi',
  '330': 'Ekonomi & Akuntansi',
  '340': 'Hukum & Politik',
  '370': 'Pendidikan & Keguruan',
  '371': 'Persiapan UTBK & Ujian',
  '373': 'Buku Pelajaran / Paket',
  '378': 'Karier, Beasiswa & Kuliah',
  '400': 'Bahasa',
  '420': 'Bahasa Inggris',
  '490': 'Bahasa Asing (Arab, Mandarin, dll)',
  '499': 'Bahasa & Sastra Indonesia',
  '500': 'Sains & Matematika',
  '510': 'Matematika & Statistika',
  '530': 'Fisika & Astronomi',
  '540': 'Kimia',
  '570': 'Biologi & Ilmu Hayati',
  '600': 'Teknologi & Terapan',
  '610': 'Kesehatan & Kedokteran',
  '620': 'Teknik & Rekayasa',
  '630': 'Pertanian & Lingkungan',
  '650': 'Manajemen & Kewirausahaan',
  '700': 'Seni & Olahraga',
  '741': 'Komik & Bacaan Ringan',
  '800': 'Sastra (puisi, drama, kritik)',
  '808': 'Skripsi, Tesis & Karya Ilmiah',
  '813': 'Fiksi / Novel / Cerita',
  '900': 'Sejarah & Geografi',
  '920': 'Biografi & Tokoh'
};
// kode kategori berupa angka (gaya DDC); urutan tampil ditulis eksplisit karena kunci angka diurutkan otomatis oleh JS
const KATEGORI_URUT = ['000', '001', '004', '030', '070', '100', '150', '158', '200', '297', '2971', '2972', '2973', '2979', '300', '301', '330', '340', '370', '371', '373', '378', '400', '420', '490', '499', '500', '510', '530', '540', '570', '600', '610', '620', '630', '650', '700', '741', '800', '808', '813', '900', '920'];
function panggil_(ddc, penulis, judul) {
  const base = String(penulis || judul || '').replace(/[^A-Za-z]/g, '').toUpperCase().substring(0, 3);
  return [ddc, base].filter(Boolean).join(' ');
}
const H_PINJAM = ['ID', 'ISBN', 'Judul', 'Peminjam', 'Tgl Pinjam', 'Jatuh Tempo', 'Tgl Kembali', 'Status'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [[SH_BUKU, H_BUKU], [SH_PINJAM, H_PINJAM]].forEach(function (x) {
    const s = ss.getSheetByName(x[0]) || ss.insertSheet(x[0]);
    s.getRange(1, 1, 1, x[1].length).setValues([x[1]]).setFontWeight('bold').setBackground('#e8f0fe');
    s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('@'); // ISBN disimpan sebagai teks
  });
  bacaSheet_();
}

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.mode = (e && e.parameter && e.parameter.mode === 'siswa') ? 'siswa' : ''; // ?mode=siswa = dashboard siswa
  return t.evaluate()
    .setTitle('Perpustakaan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function getAppUrl() { return ScriptApp.getService().getUrl(); }

/* ---------- Util ---------- */
function sheet_(name) {
  let s;
  try {
    s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  } catch (e) {
    throw new Error('Tidak bisa membuka spreadsheet (' + e.message + '). Pastikan deployment memakai "Execute as: Me" dan akun yang dipakai punya akses ke spreadsheet.');
  }
  if (!s) throw new Error('Sheet "' + name + '" belum ada. Jalankan fungsi setup dulu.');
  return s;
}
function cleanIsbn_(x) {
  return String(x || '').replace(/[^0-9Xx]/g, '').toUpperCase();
}
function fmtDate_(d) {
  return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy') : String(d || '');
}
function findBookRow_(raw) {
  const k = String(raw || '').trim().toUpperCase();
  if (!k) return 0;
  const isbn = cleanIsbn_(k);
  const s = sheet_(SH_BUKU);
  const last = s.getLastRow();
  if (last < 2) return 0;
  const vals = s.getRange(2, 1, last - 1, 2).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).toUpperCase() === k) return i + 2;
    if (isbn.length >= 10 && cleanIsbn_(vals[i][1]) === isbn) return i + 2;
  }
  return 0;
}

/* ----- Banyak kategori per buku: kode disimpan di kolom Klasifikasi dipisah koma, mis. "000, 200" ----- */
function kodeBaku_(p) {
  p = String(p === null || p === undefined ? '' : p).trim().toUpperCase();
  if (!p) return '';
  const map = katAll_();
  if (map[p]) return p;
  if (/^\d+$/.test(p) && p.length < 3 && map[('00' + p).slice(-3)]) return ('00' + p).slice(-3); // "004" yang tersimpan Sheets sebagai angka 4
  if (/^0+$/.test(p)) { // "000" yang tersimpan Sheets sebagai angka 0
    const k = Object.keys(map).filter(function (x) { return /^0+$/.test(x); })[0];
    if (k) return k;
  }
  return p;
}
function ddcList_(x) {
  const arr = Array.isArray(x) ? x : String(x === null || x === undefined ? '' : x).split(',');
  const out = [];
  arr.forEach(function (p) { const k = kodeBaku_(p); if (k && out.indexOf(k) < 0) out.push(k); });
  return out;
}
function katInfo_(x) {
  const map = katAll_(), list = ddcList_(x);
  return { list: list, str: list.join(', '), nama: list.map(function (k) { return map[k] || k; }).join(', '),
           ok: list.length > 0 && list.every(function (k) { return !!map[k]; }), utama: list[0] || '' };
}

function rowToBook_(r) {
  return {
    kode: r[0], isbn: String(r[1]), judul: r[2], penulis: r[3], penerbit: r[4],
    tahun: r[5], eksemplar: r[6], tersedia: r[7], cover: r[8],
    jenjang: r[10] || 'Umum', ddc: ddcList_(r[11]).join(', '), ddcs: ddcList_(r[11]), kategori: r[12] || '', panggil: r[13] || '', rak: r[14] || '', fileId: r[15] || '', format: r[16] || ''
  };
}

/* ---------- Cari data buku dari ISBN ---------- */
function lookupIsbn(raw) {
  const isbn = cleanIsbn_(raw);
  if (isbn.length < 10) return { ok: false, msg: 'ISBN tidak valid' };

  const row = findBookRow_(isbn);
  if (row) {
    const r = sheet_(SH_BUKU).getRange(row, 1, 1, H_BUKU.length).getValues()[0];
    return { ok: true, exists: true, book: rowToBook_(r) };
  }

  let book = fromGoogleBooks_(isbn) || fromOpenLibrary_(isbn);
  if (!book) return { ok: true, exists: false, found: false, book: { isbn: isbn } };
  book.isbn = isbn;
  return { ok: true, exists: false, found: true, book: book };
}

function fromGoogleBooks_(isbn) {
  try {
    const res = UrlFetchApp.fetch('https://www.googleapis.com/books/v1/volumes?q=isbn:' + isbn, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const j = JSON.parse(res.getContentText());
    if (!j.items || !j.items.length) return null;
    const v = j.items[0].volumeInfo;
    return {
      judul: v.title + (v.subtitle ? ': ' + v.subtitle : ''),
      penulis: (v.authors || []).join(', '),
      penerbit: v.publisher || '',
      tahun: (v.publishedDate || '').substring(0, 4),
      cover: v.imageLinks ? String(v.imageLinks.thumbnail || '').replace('http://', 'https://') : ''
    };
  } catch (e) { return null; }
}

function fromOpenLibrary_(isbn) {
  try {
    const res = UrlFetchApp.fetch('https://openlibrary.org/api/books?bibkeys=ISBN:' + isbn + '&format=json&jscmd=data', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const j = JSON.parse(res.getContentText());
    const v = j['ISBN:' + isbn];
    if (!v) return null;
    return {
      judul: v.title || '',
      penulis: (v.authors || []).map(function (a) { return a.name; }).join(', '),
      penerbit: (v.publishers || []).map(function (p) { return p.name; }).join(', '),
      tahun: String(v.publish_date || '').match(/\d{4}/) ? String(v.publish_date).match(/\d{4}/)[0] : '',
      cover: v.cover ? v.cover.medium : ''
    };
  } catch (e) { return null; }
}

/* ---------- Simpan buku ---------- */
function upsertBook_(s, b) {
  const isbn = cleanIsbn_(b.isbn);
  if (isbn && isbn.length < 10) return { ok: false, msg: 'ISBN tidak valid: ' + b.isbn };
  if (isbn && !b.judul) { // lengkapi otomatis dari internet
    const f = fromGoogleBooks_(isbn) || fromOpenLibrary_(isbn);
    if (f) {
      b.judul = f.judul;
      b.penulis = b.penulis || f.penulis;
      b.penerbit = b.penerbit || f.penerbit;
      b.tahun = b.tahun || f.tahun;
      b.cover = b.cover || f.cover;
    }
  }
  if (!b.judul) return { ok: false, msg: 'Judul wajib diisi' + (isbn ? ' (data ISBN tidak ditemukan online)' : '') };
  const kd = katInfo_(b.ddc);
  if (!kd.ok) return { ok: false, msg: 'Pilih minimal satu kategori buku' };

  const jenjang = (Array.isArray(b.jenjang) ? b.jenjang.join(', ') : '') || 'Umum';
  const kelas = [jenjang, kd.str, kd.nama, panggil_(kd.utama, b.penulis, b.judul), b.rak || ''];
  const jumlah = Math.max(1, parseInt(b.jumlah, 10) || 1);

  const row = isbn ? findBookRow_(isbn) : 0;
  if (row) {
    const r = s.getRange(row, 7, 1, 2).getValues()[0];
    s.getRange(row, 7, 1, 2).setValues([[Number(r[0]) + jumlah, Number(r[1]) + jumlah]]);
    s.getRange(row, 12, 1, 3).setNumberFormat('@');
    s.getRange(row, 11, 1, 5).setValues([kelas]);
    const rowInfo = s.getRange(row, 1, 1, 3).getValues()[0];
    return { ok: true, baru: false, kode: rowInfo[0], judul: rowInfo[2], msg: 'Eksemplar ditambah +' + jumlah + ' (total ' + (Number(r[0]) + jumlah) + '), No. Panggil ' + kelas[3] };
  }
  const kode = nextKode_(s);
  s.appendRow([kode, isbn, b.judul, b.penulis || '', b.penerbit || '', b.tahun || '', jumlah, jumlah, b.cover || '', new Date()].concat(kelas));
  if (isbn) s.getRange(s.getLastRow(), 2).setNumberFormat('@').setValue(isbn);
  s.getRange(s.getLastRow(), 12, 1, 3).setNumberFormat('@').setValues([[kelas[1], kelas[2], kelas[3]]]);
  return { ok: true, baru: true, kode: kode, judul: b.judul, msg: 'Tersimpan dengan kode ' + kode + ', No. Panggil ' + kelas[3] };
}

function saveBook(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return upsertBook_(sheet_(SH_BUKU), b);
  } finally {
    lock.releaseLock();
  }
}

/* Input banyak buku sekaligus. def = {jenjang:[], ddc, rak} berlaku untuk semua baris. */
function saveBooks(rows, def) {
  if (!rows || !rows.length) return { ok: false, msg: 'Belum ada baris buku' };
  if (rows.length > 100) return { ok: false, msg: 'Maksimal 100 buku per proses' };
  def = def || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const s = sheet_(SH_BUKU);
    let baru = 0, tambah = 0;
    const gagal = [], saved = [];
    rows.forEach(function (r, i) {
      const b = Object.assign({}, r, { jenjang: def.jenjang, ddc: def.ddc, rak: def.rak });
      const res = upsertBook_(s, b);
      if (!res.ok) gagal.push({ no: i, msg: res.msg });
      else {
        if (res.baru) baru++; else tambah++;
        saved.push({ kode: res.kode, judul: res.judul });
      }
    });
    return { ok: true, baru: baru, tambah: tambah, gagal: gagal, saved: saved };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Daftar ---------- */
/* ----- Buku digital yang disembunyikan dari dashboard siswa -----
 * Disimpan di kolom 18 sheet Buku (header "SembunyiSiswa", isi "ya"). Kolom ini di luar H_BUKU sehingga tidak
 * mengganggu fungsi lain, dan dibuat otomatis saat pertama kali dipakai. */
const KOL_SEMBUNYI = 18;
function sembunyiSet_() {
  const s = sheet_(SH_BUKU), last = s.getLastRow(), out = {};
  if (last < 2 || s.getMaxColumns() < KOL_SEMBUNYI) return out;
  const k = s.getRange(2, 1, last - 1, 1).getValues(), v = s.getRange(2, KOL_SEMBUNYI, last - 1, 1).getValues();
  for (let i = 0; i < k.length; i++) if (String(v[i][0]).trim().toLowerCase() === 'ya') out[String(k[i][0])] = true;
  return out;
}
function tersembunyi_(kode) {
  const row = findRowByKode_(kode); if (!row) return false;
  const s = sheet_(SH_BUKU);
  if (s.getMaxColumns() < KOL_SEMBUNYI) return false;
  return String(s.getRange(row, KOL_SEMBUNYI).getValue()).trim().toLowerCase() === 'ya';
}
function getBooks() {
  const s = sheet_(SH_BUKU);
  const last = s.getLastRow();
  if (last < 2) return [];
  const sm = sembunyiSet_();
  return s.getRange(2, 1, last - 1, H_BUKU.length).getValues().map(function (r) {
    const b = rowToBook_(r); b.sembunyi = !!sm[String(b.kode)]; return b;
  }).reverse();
}
/* Daftar buku untuk dashboard siswa: buku yang disembunyikan tidak ikut dikirim */
function getBooksSiswa(token) {
  if (!cekToken_(token)) return { ok: false, auth: true };
  return { ok: true, list: getBooks().filter(function (b) { return !b.sembunyi; }) };
}
/* Petugas: sembunyikan / tampilkan satu buku di dashboard siswa */
function aturSembunyi(kode, sembunyi) {
  const lock = kunci_(25000);
  if (!lock) return PESAN_SIBUK;
  try {
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan' };
    const s = sheet_(SH_BUKU);
    if (s.getMaxColumns() < KOL_SEMBUNYI) s.insertColumnsAfter(s.getMaxColumns(), KOL_SEMBUNYI - s.getMaxColumns());
    s.getRange(1, KOL_SEMBUNYI).setValue('SembunyiSiswa').setFontWeight('bold').setBackground('#e8f0fe');
    s.getRange(row, KOL_SEMBUNYI).setValue(sembunyi ? 'ya' : '');
    return { ok: true, sembunyi: !!sembunyi, msg: sembunyi ? 'Buku disembunyikan dari dashboard siswa' : 'Buku ditampilkan lagi di dashboard siswa' };
  } finally { lock.releaseLock(); }
}

/* ---------- Cek buku (hasil scan QR / barcode / ketik kode) ---------- */
function cekBuku(raw) {
  const key = String(raw || '').trim();
  if (!key) return { ok: false, msg: 'Kode atau ISBN masih kosong' };
  const row = findBookRow_(key);
  if (!row) return { ok: false, msg: 'Buku \"' + key + '\" belum terdata' };
  const r = sheet_(SH_BUKU).getRange(row, 1, 1, H_BUKU.length).getValues()[0];
  const ref = String(r[1] || r[0]).toUpperCase();
  const p = sheet_(SH_PINJAM);
  const last = p.getLastRow();
  const now = new Date();
  const aktif = [];
  if (last >= 2) {
    p.getRange(2, 1, last - 1, H_PINJAM.length).getValues().forEach(function (v) {
      if (String(v[1]).toUpperCase() === ref && v[7] === 'Dipinjam') {
        aktif.push({ peminjam: v[3], tglPinjam: fmtDate_(v[4]), jatuhTempo: fmtDate_(v[5]),
                     telat: v[5] instanceof Date && v[5] < now });
      }
    });
  }
  return { ok: true, book: rowToBook_(r), pinjam: aktif };
}

/* ---------- Peminjaman ---------- */
function pinjam(raw, peminjam, hari) {
  const key = String(raw || '').trim();
  if (!peminjam) return { ok: false, msg: 'Nama peminjam wajib diisi' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = findBookRow_(key);
    if (!row) return { ok: false, msg: 'Buku belum terdata' };
    const s = sheet_(SH_BUKU);
    const r = s.getRange(row, 1, 1, H_BUKU.length).getValues()[0];
    const ref = String(r[1] || r[0]);
    if (Number(r[7]) < 1) return { ok: false, msg: 'Semua eksemplar sedang dipinjam' };
    s.getRange(row, 8).setValue(Number(r[7]) - 1);

    const p = sheet_(SH_PINJAM);
    const tgl = new Date();
    const tempo = new Date(tgl.getTime() + (parseInt(hari, 10) || 7) * 86400000);
    const id = nextPinjamId_(p);
    p.appendRow([id, ref, r[2], peminjam, tgl, tempo, '', 'Dipinjam']);
    p.getRange(p.getLastRow(), 2).setNumberFormat('@').setValue(ref);
    return { ok: true, msg: '"' + r[2] + '" dipinjam ' + peminjam + ', jatuh tempo ' + fmtDate_(tempo) };
  } finally {
    lock.releaseLock();
  }
}

function kembali(raw) {
  const key = String(raw || '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const bRow = findBookRow_(key);
    if (!bRow) return { ok: false, msg: 'Buku belum terdata' };
    const ab = sheet_(SH_BUKU).getRange(bRow, 1, 1, 2).getValues()[0];
    const ref = String(ab[1] || ab[0]).toUpperCase();
    const p = sheet_(SH_PINJAM);
    const last = p.getLastRow();
    if (last < 2) return { ok: false, msg: 'Tidak ada peminjaman aktif' };
    const vals = p.getRange(2, 1, last - 1, H_PINJAM.length).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (String(vals[i][1]).toUpperCase() === ref && vals[i][7] === 'Dipinjam') {
        p.getRange(i + 2, 7, 1, 2).setValues([[new Date(), 'Kembali']]);
        const s = sheet_(SH_BUKU);
        s.getRange(bRow, 8).setValue(Number(s.getRange(bRow, 8).getValue()) + 1);
        return { ok: true, msg: '"' + vals[i][2] + '" dikembalikan oleh ' + vals[i][3] };
      }
    }
    return { ok: false, msg: 'Tidak ada peminjaman aktif untuk buku ini' };
  } finally {
    lock.releaseLock();
  }
}

/* Kembalikan berdasarkan ID peminjaman (tombol "Kembalikan" di daftar Sedang dipinjam) */
function kembaliById(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = sheet_(SH_PINJAM);
    const last = p.getLastRow();
    if (last < 2) return { ok: false, msg: 'Tidak ada peminjaman aktif' };
    const vals = p.getRange(2, 1, last - 1, H_PINJAM.length).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (String(vals[i][0]) === String(id) && vals[i][7] === 'Dipinjam') {
        p.getRange(i + 2, 7, 1, 2).setValues([[new Date(), 'Kembali']]);
        const bRow = findBookRow_(String(vals[i][1]));
        if (bRow) {
          const s = sheet_(SH_BUKU);
          s.getRange(bRow, 8).setValue(Number(s.getRange(bRow, 8).getValue()) + 1);
        }
        return { ok: true, msg: '"' + vals[i][2] + '" dikembalikan oleh ' + vals[i][3] };
      }
    }
    return { ok: false, msg: 'Peminjaman ini sudah dikembalikan atau tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

// ID berikutnya = nomor terbesar + 1 (aman walau riwayat dihapus)
function nextPinjamId_(p) {
  const last = p.getLastRow();
  let max = 0;
  if (last >= 2) {
    p.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      const m = String(r[0]).match(/^PJ-(\d+)$/i);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return 'PJ-' + String(max + 1).padStart(4, '0');
}

/* Seluruh riwayat peminjaman & pengembalian (terbaru di atas) */
function getRiwayat() {
  const p = sheet_(SH_PINJAM);
  const last = p.getLastRow();
  if (last < 2) return [];
  const now = new Date();
  return p.getRange(2, 1, last - 1, H_PINJAM.length).getValues().map(function (r) {
    const tempo = r[5] instanceof Date ? r[5] : null;
    const kem = r[6] instanceof Date ? r[6] : null;
    const aktif = r[7] === 'Dipinjam';
    return {
      id: r[0], judul: r[2], peminjam: r[3], status: r[7],
      tglPinjam: fmtDate_(r[4]), jatuhTempo: fmtDate_(r[5]), tglKembali: fmtDate_(r[6]),
      pinjamTs: r[4] instanceof Date ? r[4].getTime() : 0,
      telat: aktif ? !!(tempo && tempo < now) : !!(tempo && kem && kem > tempo)
    };
  }).reverse();
}

/* Hapus riwayat yang SUDAH DIKEMBALIKAN. Peminjaman yang masih berjalan tidak pernah dihapus.
 * sebelum (opsional, 'yyyy-MM-dd'): hanya yang dikembalikan sebelum tanggal itu. Kosong = semua. */
function hapusRiwayat(sebelum) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = sheet_(SH_PINJAM);
    const last = p.getLastRow();
    if (last < 2) return { ok: false, msg: 'Riwayat masih kosong' };
    let batas = null;
    if (sebelum) {
      const m = String(sebelum).match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (!m) return { ok: false, msg: 'Format tanggal tidak valid' };
      batas = new Date(+m[1], +m[2] - 1, +m[3]);
    }
    const vals = p.getRange(2, 1, last - 1, H_PINJAM.length).getValues();
    let n = 0;
    for (let i = vals.length - 1; i >= 0; i--) { // dari bawah agar nomor baris tidak bergeser
      const r = vals[i];
      if (r[7] !== 'Kembali') continue;
      if (batas && !(r[6] instanceof Date && r[6] < batas)) continue;
      p.deleteRow(i + 2);
      n++;
    }
    if (!n) return { ok: false, msg: 'Tidak ada riwayat pengembalian yang cocok untuk dihapus' };
    return { ok: true, msg: n + ' riwayat pengembalian dihapus. Peminjaman yang masih berjalan tidak terpengaruh.' };
  } finally {
    lock.releaseLock();
  }
}

function getLoans() {
  const p = sheet_(SH_PINJAM);
  const last = p.getLastRow();
  if (last < 2) return [];
  const now = new Date();
  return p.getRange(2, 1, last - 1, H_PINJAM.length).getValues()
    .filter(function (r) { return r[7] === 'Dipinjam'; })
    .map(function (r) {
      return {
        id: r[0], isbn: String(r[1]), judul: r[2], peminjam: r[3],
        tglPinjam: fmtDate_(r[4]), jatuhTempo: fmtDate_(r[5]),
        telat: r[5] instanceof Date && r[5] < now
      };
    });
}

/* ---------- OCR foto sampul (gratis, lewat Google Drive) ----------
 * Perlu mengaktifkan layanan "Drive API" di Apps Script (Services > +).
 * Mendukung Drive API v2 maupun v3. */
function ocrCover(b64, mime) {
  if (typeof Drive === 'undefined') {
    return { ok: false, msg: 'Aktifkan layanan "Drive API" di Apps Script (menu Services, tombol +), lalu coba lagi.' };
  }
  let fileId = null;
  try {
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', 'sampul.jpg');
    let f;
    f = withRetry_(function () {
    if (Drive.Files.insert) { // v2: biarkan tipe file = gambar, ocr:true mengubahnya jadi Google Docs berisi teks
      return Drive.Files.insert({ title: 'ocr-sementara', mimeType: blob.getContentType() }, blob, { ocr: true, ocrLanguage: 'id' });
    } else { // v3: tipe target Google Docs memicu OCR
      return Drive.Files.create({ name: 'ocr-sementara', mimeType: MimeType.GOOGLE_DOCS }, blob, { ocrLanguage: 'id' });
    }
    });
    fileId = f.id;
    // Ambil teks lewat ekspor Drive (tanpa DocumentApp, supaya tidak butuh izin Docs)
    const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + fileId + '/export?mimeType=text%2Fplain', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) throw new Error('Ekspor teks gagal (' + res.getResponseCode() + ')');
    const text = res.getContentText().replace(/^\uFEFF/, '');
    const lines = text.split(/\r?\n/).map(function (s) { return s.trim(); })
      .filter(function (s) { return s.length >= 2 && /[A-Za-z0-9]/.test(s); });
    if (!lines.length) return { ok: false, msg: 'Tidak ada teks yang terbaca. Coba foto lebih dekat, terang, dan tidak miring.' };
    const y = text.match(/\b(19[5-9]\d|20[0-3]\d)\b/);
    return { ok: true, lines: lines.slice(0, 40), isbn: findIsbn_(text), tahun: y ? y[1] : '' };
  } catch (e) {
    return { ok: false, msg: 'OCR gagal: ' + e.message };
  } finally {
    if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
  }
}

function findIsbn_(text) {
  const t = String(text).replace(/[\u2010-\u2015]/g, '-');
  const m = t.match(/ISBN[^0-9]{0,15}([0-9][0-9\-\s]{8,18}[0-9Xx])/i) || t.match(/\b(97[89][\-\s]?(?:\d[\-\s]?){9}\d)\b/);
  if (!m) return '';
  let c = cleanIsbn_(m[1]);
  if (c.length > 13 && /^97[89]/.test(c)) c = c.substring(0, 13);
  return (c.length === 10 || c.length === 13) ? c : '';
}

// Ulangi beberapa kali bila kena batas kuota sementara (rate limit)
function withRetry_(fn) {
  for (let i = 0; ; i++) {
    try { return fn(); }
    catch (e) {
      if (i >= 2 || !/rate limit|limit exceeded|quota/i.test(String(e.message))) throw e;
      Utilities.sleep(3000 * (i + 1));
    }
  }
}

/* ---------- Cari data buku dari teks hasil OCR (tanpa ISBN) ---------- */
function cariBukuDariTeks(lines) {
  const q = (lines || [])
    .map(function (s) { return String(s).replace(/[^\w\s'-]/g, ' ').replace(/\s+/g, ' ').trim(); })
    .filter(function (s) { return s.length >= 3 && /[A-Za-z]{3}/.test(s); })
    .slice(0, 6).join(' ').substring(0, 160);
  if (!q) return { ok: true, items: [] };
  let items = searchGoogleBooks_(q);
  if (!items.length) items = searchOpenLibrary_(q);
  return { ok: true, items: items.slice(0, 5) };
}

function searchGoogleBooks_(q) {
  try {
    const res = UrlFetchApp.fetch('https://www.googleapis.com/books/v1/volumes?maxResults=5&q=' + encodeURIComponent(q), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const j = JSON.parse(res.getContentText());
    return (j.items || []).map(function (it) {
      const v = it.volumeInfo || {};
      const ids = v.industryIdentifiers || [];
      const i13 = ids.filter(function (x) { return x.type === 'ISBN_13'; })[0];
      const i10 = ids.filter(function (x) { return x.type === 'ISBN_10'; })[0];
      return {
        judul: (v.title || '') + (v.subtitle ? ': ' + v.subtitle : ''),
        penulis: (v.authors || []).join(', '),
        penerbit: v.publisher || '',
        tahun: String(v.publishedDate || '').substring(0, 4),
        cover: v.imageLinks ? String(v.imageLinks.thumbnail || '').replace('http://', 'https://') : '',
        isbn: i13 ? i13.identifier : (i10 ? i10.identifier : '')
      };
    }).filter(function (x) { return x.judul; });
  } catch (e) { return []; }
}

function searchOpenLibrary_(q) {
  try {
    const res = UrlFetchApp.fetch('https://openlibrary.org/search.json?limit=5&fields=title,author_name,publisher,first_publish_year,isbn,cover_i&q=' + encodeURIComponent(q), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const j = JSON.parse(res.getContentText());
    return (j.docs || []).map(function (d) {
      const isbns = d.isbn || [];
      const i13 = isbns.filter(function (x) { return String(x).length === 13; })[0];
      return {
        judul: d.title || '',
        penulis: (d.author_name || []).join(', '),
        penerbit: (d.publisher || [])[0] || '',
        tahun: d.first_publish_year ? String(d.first_publish_year) : '',
        cover: d.cover_i ? 'https://covers.openlibrary.org/b/id/' + d.cover_i + '-M.jpg' : '',
        isbn: i13 || isbns[0] || ''
      };
    }).filter(function (x) { return x.judul; });
  } catch (e) { return []; }
}

/* ---------- Edit & hapus buku ---------- */
// Kode berikutnya = nomor terbesar + 1 (aman walau ada baris yang dihapus)
function nextKode_(s) {
  const last = s.getLastRow();
  let max = 0;
  if (last >= 2) {
    s.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      const m = String(r[0]).match(/^BK-(\d+)$/i);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return 'BK-' + String(max + 1).padStart(4, '0');
}

function findRowByKode_(kode) {
  const s = sheet_(SH_BUKU);
  const last = s.getLastRow();
  if (last < 2) return 0;
  const k = String(kode || '').trim().toUpperCase();
  const vals = s.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).toUpperCase() === k) return i + 2;
  }
  return 0;
}

function updateBook(kode, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(SH_BUKU);
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan (mungkin sudah dihapus)' };
    if (!d.judul || !String(d.judul).trim()) return { ok: false, msg: 'Judul wajib diisi' };
    const kd = katInfo_(d.ddc);
    if (!kd.ok) return { ok: false, msg: 'Pilih minimal satu kategori buku' };

    const old = s.getRange(row, 1, 1, H_BUKU.length).getValues()[0];
    const minEks = old[15] ? 0 : 1; // buku digital murni boleh 0 eksemplar fisik
    const total = Math.max(minEks, parseInt(d.eksemplar, 10) || minEks);
    const dipinjam = Number(old[6]) - Number(old[7]);
    if (total < dipinjam) return { ok: false, msg: 'Jumlah eksemplar tidak boleh kurang dari yang sedang dipinjam (' + dipinjam + ')' };

    const isbn = cleanIsbn_(d.isbn);
    if (isbn && isbn.length < 10) return { ok: false, msg: 'ISBN tidak valid' };
    if (isbn !== cleanIsbn_(old[1])) {
      if (dipinjam > 0) return { ok: false, msg: 'ISBN tidak bisa diubah selama ada eksemplar yang sedang dipinjam' };
      if (isbn) {
        const dup = findBookRow_(isbn);
        if (dup && dup !== row) return { ok: false, msg: 'ISBN sudah dipakai buku lain' };
      }
    }

    const jenjang = (Array.isArray(d.jenjang) ? d.jenjang.join(', ') : '') || 'Umum';
    const judul = String(d.judul).trim();
    s.getRange(row, 2).setNumberFormat('@');
    s.getRange(row, 2, 1, 7).setValues([[isbn, judul, d.penulis || '', d.penerbit || '', d.tahun || '', total, total - dipinjam]]);
    s.getRange(row, 12, 1, 3).setNumberFormat('@');
    s.getRange(row, 11, 1, 5).setValues([[jenjang, kd.str, kd.nama, panggil_(kd.utama, d.penulis, judul), d.rak || '']]);
    return { ok: true, msg: 'Perubahan "' + judul + '" tersimpan' };
  } finally {
    lock.releaseLock();
  }
}

/* Upload / hapus foto cover. b64 kosong = hapus cover. File disimpan di folder Drive "Cover Perpustakaan". */
function setCover(kode, b64, mime) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(SH_BUKU);
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan (mungkin sudah dihapus)' };
    const old = String(s.getRange(row, 9).getValue() || '');
    let url = '';
    if (b64) {
      if (String(b64).length > 6000000) return { ok: false, msg: 'Foto terlalu besar. Pilih foto yang lebih kecil.' };
      const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', 'cover-' + kode + '.jpg');
      const it = DriveApp.getFoldersByName('Cover Perpustakaan');
      const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Cover Perpustakaan');
      const f = folder.createFile(blob);
      try {
        f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (e) {
        try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* tetap pribadi */ }
      }
      url = 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w400';
    }
    s.getRange(row, 9).setValue(url);
    // buang file cover lama bila memang dari Drive kita
    const m = old.match(/drive\.google\.com\/thumbnail\?id=([\w-]+)/);
    if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {} }
    return { ok: true, url: url, msg: url ? 'Cover tersimpan' : 'Cover dihapus' };
  } finally {
    lock.releaseLock();
  }
}

function deleteBook(kode) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(SH_BUKU);
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan (mungkin sudah dihapus)' };
    const r = s.getRange(row, 1, 1, H_BUKU.length).getValues()[0];
    if (Number(r[7]) < Number(r[6])) return { ok: false, msg: 'Buku sedang dipinjam, tidak bisa dihapus. Kembalikan dulu di halaman Pinjam.' };
    const mc = String(r[8] || '').match(/drive\.google\.com\/thumbnail\?id=([\w-]+)/);
    if (mc) { try { DriveApp.getFileById(mc[1]).setTrashed(true); } catch (e) {} }
    s.deleteRow(row);
    return { ok: true, msg: 'Buku "' + r[2] + '" dihapus' };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Dashboard ---------- */
function getDashboard() {
  const sb = sheet_(SH_BUKU), sp = sheet_(SH_PINJAM);
  const tz = Session.getScriptTimeZone();
  const now = new Date();

  const lb = sb.getLastRow();
  const books = lb < 2 ? [] : sb.getRange(2, 1, lb - 1, H_BUKU.length).getValues();
  let eks = 0, tersedia = 0;
  const jenjang = { SD: { j: 0, e: 0 }, SMP: { j: 0, e: 0 }, SMA: { j: 0, e: 0 }, Umum: { j: 0, e: 0 } };
  const kat = {};
  books.forEach(function (r) {
    const e = Number(r[6]) || 0;
    eks += e;
    tersedia += Number(r[7]) || 0;
    String(r[10] || 'Umum').split(', ').forEach(function (x) {
      if (jenjang[x]) { jenjang[x].j++; jenjang[x].e += e; }
    });
    const ks = ddcList_(r[11]);
    (ks.length ? ks : ['-']).forEach(function (k) { kat[k] = (kat[k] || 0) + 1; });
  });
  const kategori = Object.keys(kat).map(function (k) {
    return { kode: k, nama: katAll_()[k] || 'Belum ada kategori', n: kat[k] };
  }).sort(function (a, b) { return b.n - a.n; });
  const terbaru = books.slice(-8).reverse().map(function (r) {
    return { kode: r[0], judul: r[2], penulis: r[3], cover: r[8] || '', jenjang: r[10] || 'Umum', tgl: fmtDate_(r[9]),
             digital: !!r[15], tersedia: Number(r[7]) || 0 };
  });
  let anggota = 0;
  try { anggota = memberList_().length; } catch (e) { anggota = 0; }

  const lp = sp.getLastRow();
  const loans = lp < 2 ? [] : sp.getRange(2, 1, lp - 1, H_PINJAM.length).getValues();
  const bulanIni = Utilities.formatDate(now, tz, 'yyyy-MM');
  let aktif = 0, pinjamBulanIni = 0;
  const telat = [], count = {};
  loans.forEach(function (r) {
    if (r[4] instanceof Date && Utilities.formatDate(r[4], tz, 'yyyy-MM') === bulanIni) pinjamBulanIni++;
    count[r[2]] = (count[r[2]] || 0) + 1;
    if (r[7] === 'Dipinjam') {
      aktif++;
      if (r[5] instanceof Date && r[5] < now) {
        telat.push({ judul: r[2], peminjam: r[3], jatuhTempo: fmtDate_(r[5]), hari: Math.floor((now - r[5]) / 86400000), t: r[5].getTime() });
      }
    }
  });
  telat.sort(function (a, b) { return a.t - b.t; });
  const populer = Object.keys(count).map(function (k) { return { judul: k, n: count[k] }; })
    .sort(function (a, b) { return b.n - a.n; }).slice(0, 5);

  return {
    judul: books.length, eksemplar: eks, tersedia: tersedia, dipinjam: aktif, anggota: anggota,
    terlambat: telat.length, pinjamBulanIni: pinjamBulanIni,
    jenjang: jenjang, kategori: kategori, terbaru: terbaru,
    telatList: telat.slice(0, 5), populer: populer
  };
}

/* ---------- Buku trending ----------
 * Skor = pinjam30*3 + totalPinjam + pembaca30*2 + totalPembaca  (30 hari terakhir dibobot lebih besar).
 * Peminjaman dihitung dari sheet Peminjaman, pembaca dari sheet Bacaan (satu siswa dihitung sekali per buku).
 * Hasil di-cache 10 menit supaya dashboard yang dibuka banyak siswa tidak membebani spreadsheet.
 * Bila belum ada aktivitas sama sekali, yang tampil adalah buku terbaru (fallback = true). */
const TREND_HARI_ = 30, TREND_MAX_ = 24, TREND_CACHE_ = 'trend_v1';
function trendingAll_() {
  const cache = CacheService.getScriptCache();
  try { const c = cache.get(TREND_CACHE_); if (c) return JSON.parse(c); } catch (e) { /* hitung ulang */ }
  const sb = sheet_(SH_BUKU), lb = sb.getLastRow();
  if (lb < 2) return { list: [], fallback: false };
  const books = [], byKey = {};
  sb.getRange(2, 1, lb - 1, H_BUKU.length).getValues().forEach(function (r) {
    const b = rowToBook_(r);
    b.pinjam = 0; b.pinjam30 = 0; b.pembaca = 0; b.pembaca30 = 0;
    books.push(b);
    byKey[String(b.kode).toUpperCase()] = b;
    const ci = cleanIsbn_(b.isbn);
    if (ci.length >= 10) byKey[ci] = b;
  });
  const batas = Date.now() - TREND_HARI_ * 86400000;
  const cari = function (ref) {
    const k = String(ref || '').toUpperCase();
    if (byKey[k]) return byKey[k];
    const ci = cleanIsbn_(k);
    return ci.length >= 10 ? byKey[ci] : null;
  };
  const sp = sheet_(SH_PINJAM), lp = sp.getLastRow();
  if (lp >= 2) sp.getRange(2, 1, lp - 1, H_PINJAM.length).getValues().forEach(function (r) {
    const b = cari(r[1]); if (!b) return;
    b.pinjam++;
    if (r[4] instanceof Date && r[4].getTime() >= batas) b.pinjam30++;
  });
  const sr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_BACA);
  if (sr && sr.getLastRow() >= 2) {
    const seen = {};
    sr.getRange(2, 1, sr.getLastRow() - 1, H_BACA.length).getValues().forEach(function (r) {
      const b = cari(r[1]); if (!b) return;
      const u = String(r[0]).toLowerCase() + '|' + b.kode;
      if (!seen[u]) { seen[u] = 1; b.pembaca++; if (r[5] instanceof Date && r[5].getTime() >= batas) b.pembaca30++; }
    });
  }
  books.forEach(function (b) { b.skor = b.pinjam30 * 3 + b.pinjam + b.pembaca30 * 2 + b.pembaca; });
  let list = books.filter(function (b) { return b.skor > 0; })
    .sort(function (a, b) { return b.skor - a.skor || b.pinjam30 - a.pinjam30 || String(a.judul).localeCompare(String(b.judul)); });
  let fallback = false;
  if (!list.length) { list = books.slice().reverse(); fallback = true; } // belum ada data: tampilkan yang terbaru
  const out = { fallback: fallback, list: list.slice(0, TREND_MAX_).map(function (b, i) {
    return { rank: i + 1, kode: b.kode, judul: b.judul, penulis: b.penulis, cover: b.cover, format: b.format, digital: !!b.fileId,
             rak: b.rak, tersedia: Number(b.tersedia) || 0, eksemplar: Number(b.eksemplar) || 0, ddc: b.ddc, kategori: b.kategori,
             pinjam: b.pinjam, pinjam30: b.pinjam30, pembaca: b.pembaca };
  }) };
  try { cache.put(TREND_CACHE_, JSON.stringify(out), 600); } catch (e) { /* terlalu besar / kuota: abaikan */ }
  return out;
}
function trendN_(n) { return Math.min(TREND_MAX_, Math.max(1, parseInt(n, 10) || 12)); }
/* Petugas: semua buku */
function getTrending(n) {
  const t = trendingAll_();
  return { ok: true, fallback: t.fallback, hari: TREND_HARI_, list: t.list.slice(0, trendN_(n)) };
}
/* Siswa / guru: buku yang disembunyikan tidak ikut (dicek ke sheet setiap kali, bukan dari cache) */
function getTrendingSiswa(token, n) {
  if (!cekToken_(token)) return { ok: false, auth: true };
  const t = trendingAll_(), sm = sembunyiSet_();
  return { ok: true, fallback: t.fallback, hari: TREND_HARI_,
           list: t.list.filter(function (b) { return !sm[String(b.kode)]; }).slice(0, trendN_(n)) };
}

/* ---------- Cetak daftar buku sebagai PDF (disimpan di Drive) ---------- */
function buatPdfDaftar(html, nama) {
  if (!html || String(html).length > 4000000) return { ok: false, msg: 'Data cetak kosong atau terlalu besar. Persempit filter dulu.' };
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
  const full = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;} h1{font-size:15px;margin:0 0 2px;} .meta{font-size:9px;color:#444;margin-bottom:6px;}' +
    'table{width:100%;border-collapse:collapse;font-size:8px;table-layout:fixed;}' +
    'th,td{border:1px solid #777;padding:2px 3px;text-align:left;vertical-align:top;word-wrap:break-word;}' +
    'th{background:#e5e5e5;} tr.grp td{background:#f0f0f0;font-weight:bold;}' +
    '</style></head><body>' + html + '</body></html>';
  const blob = Utilities.newBlob(full, 'text/html', 'daftar.html').getAs('application/pdf');
  blob.setName((nama || 'Daftar-Buku') + '-' + stamp + '.pdf');

  const it = DriveApp.getFoldersByName('Cetak Perpustakaan');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Cetak Perpustakaan');
  const f = folder.createFile(blob);
  try {
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* tetap pribadi */ }
  }
  // buang PDF cetakan yang lebih dari 7 hari
  const batas = Date.now() - 7 * 86400000;
  const files = folder.getFiles();
  while (files.hasNext()) {
    const x = files.next();
    if (x.getDateCreated().getTime() < batas) x.setTrashed(true);
  }
  return { ok: true, url: f.getUrl(), nama: f.getName() };
}

/* ===== Cari cover di internet (untuk form Edit buku) ===== */

/* Kumpulkan kandidat cover dari Google Books & Open Library (berdasarkan ISBN dan/atau judul + penulis) */
function cariCover(isbn, judul, penulis) {
  isbn = cleanIsbn_(isbn);
  const out = [], seen = {};
  const add = function (u, label) {
    u = String(u || '').replace('http://', 'https://').replace('&edge=curl', '');
    if (u && !seen[u]) { seen[u] = 1; out.push({ url: u, label: label || '' }); }
  };
  if (isbn.length >= 10) {
    const g = fromGoogleBooks_(isbn); if (g && g.cover) add(g.cover, g.judul);
    const o = fromOpenLibrary_(isbn); if (o && o.cover) add(o.cover, o.judul);
  }
  const q = [judul, penulis].filter(Boolean).join(' ').trim();
  if (q) {
    searchGoogleBooks_(q).concat(searchOpenLibrary_(q)).forEach(function (x) {
      add(x.cover, x.judul + (x.penulis ? ' · ' + x.penulis : ''));
    });
  }
  return { ok: true, items: out.slice(0, 12) };
}

/* Server mengunduh gambar cover dari internet lalu menyimpannya seperti foto manual (setCover) */
function setCoverUrl(kode, url) {
  url = String(url || '');
  if (!/^https:\/\/([a-z0-9-]+\.)*(google\.com|googleusercontent\.com|openlibrary\.org|archive\.org)\//i.test(url)) {
    return { ok: false, msg: 'Sumber gambar tidak diizinkan.' };
  }
  try {
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (resp.getResponseCode() !== 200) return { ok: false, msg: 'Gambar tidak bisa diunduh (kode ' + resp.getResponseCode() + ').' };
    const blob = resp.getBlob();
    const tipe = String(blob.getContentType() || '');
    if (!/^image\//.test(tipe)) return { ok: false, msg: 'Bukan file gambar.' };
    const bytes = blob.getBytes();
    if (bytes.length < 2000) return { ok: false, msg: 'Gambar cover tidak tersedia di sumber ini.' };
    return setCover(kode, Utilities.base64Encode(bytes), tipe);
  } catch (e) {
    return { ok: false, msg: 'Gagal mengunduh cover: ' + e.message };
  }
}
/* ===== Perpustakaan Digital (file buku di Google Drive) =====
 * Kolom P (FileId) & Q (Format) di sheet Buku. Jalankan setup() sekali lagi agar header kolom baru muncul.
 * CATATAN: cover buku digital memakai URL lh3.googleusercontent.com (bukan drive.google.com/thumbnail)
 * supaya kode hapus-cover tidak ikut membuang file bukunya. */
const FOLDER_DIGITAL = 'Koleksi Digital';

function folderDigital_() {
  const it = DriveApp.getFoldersByName(FOLDER_DIGITAL);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_DIGITAL);
}
function infoDigital() { const f = folderDigital_(); return { url: f.getUrl(), nama: f.getName() }; }

/* Ambil kunci skrip; bila tidak sempat, kembalikan null (supaya bisa menjawab pesan ramah, bukan error mentah) */
function kunci_(ms) {
  const l = LockService.getScriptLock();
  try { l.waitLock(ms || 20000); return l; } catch (e) { return null; }
}
const PESAN_SIBUK = { ok: false, msg: 'Sistem sedang sibuk memproses permintaan lain (mis. sinkronisasi folder). Tunggu sebentar lalu coba lagi.' };

function driveId_(x) {
  const s = String(x || '').trim();
  const m = s.match(/\/(?:d|folders)\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/) || s.match(/^([\w-]{20,})$/);
  return m ? m[1] : '';
}
function coverDigital_(id) { return 'https://lh3.googleusercontent.com/d/' + id + '=w400'; }
function formatFile_(f) {
  const m = String(f.getName()).match(/\.([A-Za-z0-9]{2,5})$/);
  if (m) return m[1].toUpperCase();
  const t = f.getMimeType();
  return t === 'application/vnd.google-apps.document' ? 'GDOC' : t === 'application/vnd.google-apps.presentation' ? 'GSLIDE' : 'FILE';
}
function shareView_(f) {
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e) { try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* tetap pribadi */ } }
}

/* Hubungkan satu buku dengan file Drive (tempel link atau ID file) */
function linkFile(kode, input) {
  const id = driveId_(input);
  if (!id) return { ok: false, msg: 'Link atau ID file Google Drive tidak valid' };
  const lock = kunci_(25000);
  if (!lock) return PESAN_SIBUK;
  try {
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan' };
    let f;
    try { f = DriveApp.getFileById(id); } catch (e) { return { ok: false, msg: 'File tidak ditemukan atau akun pemilik aplikasi tidak punya akses ke file itu' }; }
    shareView_(f);
    const s = sheet_(SH_BUKU), fmt = formatFile_(f);
    s.getRange(row, 16, 1, 2).setValues([[id, fmt]]);
    let cover = String(s.getRange(row, 9).getValue() || '');
    if (!cover) { cover = coverDigital_(id); s.getRange(row, 9).setValue(cover); }
    return { ok: true, fileId: id, format: fmt, cover: cover, msg: 'File "' + f.getName() + '" terhubung' };
  } finally { lock.releaseLock(); }
}

function unlinkFile(kode) {
  const lock = kunci_(25000);
  if (!lock) return PESAN_SIBUK;
  try {
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan' };
    const s = sheet_(SH_BUKU);
    const id = String(s.getRange(row, 16).getValue() || '');
    let cover = String(s.getRange(row, 9).getValue() || '');
    if (id && cover === coverDigital_(id)) { cover = ''; s.getRange(row, 9).setValue(''); }
    s.getRange(row, 16, 1, 2).setValues([['', '']]);
    return { ok: true, cover: cover, msg: 'File dilepas dari buku (file di Drive tidak dihapus)' };
  } finally { lock.releaseLock(); }
}

/* Pindai folder "Koleksi Digital" (termasuk subfolder): tiap file baru otomatis jadi entri buku */
function scanFolderDigital(idFolder) {
  // Pemindaian folder (lambat) dilakukan TANPA kunci; kunci hanya dipakai sebentar saat menulis ke sheet.
  // Dengan begitu fitur lain (mis. lepas file) tidak tertahan selama sinkronisasi.
  const s = sheet_(SH_BUKU), root = folderDigital_();
  const roots = [], salah = [];
  if (idFolder) {
    // sinkron satu folder saja (harus folder utama atau folder sumber yang terdaftar)
    const sah = idFolder === root.getId() || sumberTambahan_().some(function (k) { return k.id === idFolder; });
    if (!sah) return { ok: false, msg: 'Folder itu tidak ada di daftar folder sumber' };
    try { roots.push(DriveApp.getFolderById(idFolder)); } catch (e) { return { ok: false, msg: 'Folder tidak bisa diakses oleh akun pemilik aplikasi' }; }
  } else {
    roots.push(root);
    sumberTambahan_().forEach(function (k) {
      try { roots.push(DriveApp.getFolderById(k.id)); } catch (e) { salah.push(k.nama || k.id); }
    });
  }
  const last0 = s.getLastRow(), ada = {};
  if (last0 >= 2) s.getRange(2, 16, last0 - 1, 1).getValues().forEach(function (r) { if (r[0]) ada[r[0]] = 1; });
  const baru = [], t0 = Date.now(), stack = roots.slice();
  let lanjut = false;
  const ok = /\.(pdf|epub|docx?|pptx?|txt)$/i;
  scan: while (stack.length) {
    const fo = stack.pop();
    const subs = fo.getFolders(); while (subs.hasNext()) stack.push(subs.next());
    const it = fo.getFiles();
    while (it.hasNext()) {
      const f = it.next(), id = f.getId(), mt = f.getMimeType();
      if (Date.now() - t0 > 240000) { lanjut = true; break scan; }
      if (ada[id]) continue;
      if (!(ok.test(f.getName()) || mt === 'application/vnd.google-apps.document' || mt === 'application/vnd.google-apps.presentation')) continue;
      if (baru.length >= 150 || Date.now() - t0 > 240000) { lanjut = true; break scan; }
      shareView_(f);
      baru.push({ id: id, judul: f.getName().replace(/\.[A-Za-z0-9]{2,5}$/, '').replace(/[_]+/g, ' ').trim(), fmt: formatFile_(f) });
    }
  }
  let n = 0;
  if (baru.length) {
    const lock = kunci_(30000);
    if (!lock) return { ok: false, msg: 'Sistem sedang sibuk. Tunggu sebentar lalu tekan Sinkronkan lagi (file yang ditemukan akan dipindai ulang).' };
    try {
      // baca ulang daftar file yang sudah ada (bisa berubah selama pemindaian)
      const last = s.getLastRow(), ada2 = {};
      if (last >= 2) s.getRange(2, 16, last - 1, 1).getValues().forEach(function (r) { if (r[0]) ada2[r[0]] = 1; });
      let no = parseInt(nextKode_(s).replace(/\D/g, ''), 10);
      const rows = [];
      baru.forEach(function (x) {
        if (ada2[x.id]) return;
        rows.push(['BK-' + String(no++).padStart(4, '0'), '', x.judul, '', '', '', 0, 0, coverDigital_(x.id), new Date(),
                   'Umum', '', '', '', '', x.id, x.fmt]);
      });
      if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      n = rows.length;
    } finally { lock.releaseLock(); }
  }
  return { ok: true, baru: n, lanjut: lanjut, url: roots[0].getUrl(),
    msg: (n ? n + ' buku digital baru ditambahkan' + (lanjut ? '. Masih ada file lain, tekan sinkronkan lagi.' : '.')
             : (idFolder ? 'Tidak ada file baru di folder "' + roots[0].getName() + '".' : 'Tidak ada file baru di ' + roots.length + ' folder sumber.') + ' Unggah PDF/EPUB ke folder itu lalu sinkronkan lagi.')
         + (salah.length ? '\nFolder tidak bisa diakses: ' + salah.join(', ') : '') };
}

/* ===== Kategori / klasifikasi: SEMUA bisa ditambah, diedit, dihapus =====
 * Daftar lengkap disimpan di Script Properties (KAT_LIST). Sebelum pernah diubah, daftar = bawaan (KATEGORI)
 * + kategori tambahan lama (KAT_CUSTOM). Konstanta KATEGORI hanya jadi nilai awal / tombol "kembalikan bawaan". */
const PROP_KAT = 'KAT_CUSTOM';
const PROP_KATLIST = 'KAT_LIST';
let KAT_CACHE_ = null;
function customKat_() {
  try {
    const j = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_KAT) || '[]');
    return Array.isArray(j) ? j : [];
  } catch (e) { return []; }
}
function katList_() {
  try {
    const j = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_KATLIST) || 'null');
    if (Array.isArray(j)) return j;
  } catch (e) { /* pakai awal */ }
  const list = KATEGORI_URUT.filter(function (k) { return KATEGORI[k]; }).map(function (k) { return { kode: k, nama: KATEGORI[k] }; });
  customKat_().forEach(function (k) { list.push({ kode: k.kode, nama: k.nama }); });
  return list;
}
function simpanKat_(list) {
  PropertiesService.getScriptProperties().setProperty(PROP_KATLIST, JSON.stringify(list));
  KAT_CACHE_ = null;
}
function katAll_() {
  if (!KAT_CACHE_) {
    const o = {};
    katList_().forEach(function (k) { o[k.kode] = k.nama; });
    KAT_CACHE_ = o;
  }
  return KAT_CACHE_;
}
function getKategori() { return katList_().map(function (k) { return { kode: k.kode, nama: k.nama }; }); }

// sel berisi kode kategori? ('000' kadang tersimpan Sheets sebagai angka 0)
function kodeCocok_(cell, kode) {
  const c = String(cell === null || cell === undefined ? '' : cell).toUpperCase();
  return c === kode || (/^0+$/.test(kode) && /^0+$/.test(c));
}
function cekKat_(kode, nama, lama) {
  if (!/^[0-9]{1,6}$/.test(kode) && !(lama && kode === lama && /^[A-Z0-9]{1,6}$/.test(kode))) return 'Kode harus angka 1-6 digit (contoh: 004)';
  if (!nama || nama.length > 40) return 'Nama kategori wajib diisi (maksimal 40 huruf)';
  return '';
}
function tambahKategori(kode, nama) {
  kode = String(kode || '').trim().toUpperCase();
  nama = String(nama || '').trim();
  const err = cekKat_(kode, nama, '');
  if (err) return { ok: false, msg: err };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const list = katList_();
    if (list.some(function (k) { return k.kode === kode; })) return { ok: false, msg: 'Kode "' + kode + '" sudah dipakai kategori lain' };
    list.push({ kode: kode, nama: nama });
    simpanKat_(list);
    return { ok: true, kode: kode, msg: 'Kategori "' + nama + '" ditambahkan', list: getKategori() };
  } finally { lock.releaseLock(); }
}

/* Ubah kode dan/atau nama. Buku yang memakai kategori ini ikut diperbarui (kode, nama, nomor panggil). */
function editKategori(lama, baru, nama) {
  lama = String(lama || '').trim().toUpperCase();
  baru = String(baru || '').trim().toUpperCase();
  nama = String(nama || '').trim();
  const err = cekKat_(baru, nama, lama);
  if (err) return { ok: false, msg: err };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const list = katList_();
    const i = list.findIndex(function (k) { return k.kode === lama; });
    if (i < 0) return { ok: false, msg: 'Kategori tidak ditemukan' };
    if (baru !== lama && list.some(function (k) { return k.kode === baru; })) return { ok: false, msg: 'Kode "' + baru + '" sudah dipakai kategori lain' };
    list[i] = { kode: baru, nama: nama };
    simpanKat_(list);
    let n = 0;
    const s = sheet_(SH_BUKU), last = s.getLastRow();
    if (last >= 2) {
      const v = s.getRange(2, 1, last - 1, H_BUKU.length).getValues();
      v.forEach(function (r) {
        const parts = ddcList_(r[11]);
        if (parts.some(function (p) { return kodeCocok_(p, lama); })) {
          const ks = parts.map(function (p) { return kodeCocok_(p, lama) ? baru : p; });
          const mp = {}; list.forEach(function (k) { mp[k.kode] = k.nama; });
          r[11] = ks.join(', '); r[12] = ks.map(function (k) { return mp[k] || k; }).join(', '); r[13] = panggil_(ks[0], r[3], r[2]); n++;
        }
      });
      if (n) {
        const rng = s.getRange(2, 12, last - 1, 3);
        rng.setNumberFormat('@'); // supaya kode seperti "000" tidak berubah jadi angka
        rng.setValues(v.map(function (r) { return [r[11], r[12], r[13]]; }));
      }
    }
    return { ok: true, msg: 'Kategori disimpan' + (n ? ' (' + n + ' buku ikut diperbarui)' : ''), list: getKategori() };
  } finally { lock.releaseLock(); }
}

/* Hapus kategori. Bila masih dipakai buku, minta konfirmasi (paksa=true): buku itu jadi "belum punya kategori". */
function hapusKategori(kode, paksa) {
  kode = String(kode || '').trim().toUpperCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const list = katList_();
    if (!list.some(function (k) { return k.kode === kode; })) return { ok: false, msg: 'Kategori tidak ditemukan' };
    const s = sheet_(SH_BUKU), last = s.getLastRow();
    let v = [], idx = [];
    if (last >= 2) {
      v = s.getRange(2, 1, last - 1, H_BUKU.length).getValues();
      v.forEach(function (r, i) { if (ddcList_(r[11]).some(function (p) { return kodeCocok_(p, kode); })) idx.push(i); });
    }
    if (idx.length && !paksa) {
      return { ok: false, dipakai: idx.length, msg: 'Kategori ini dipakai ' + idx.length + ' buku. Tekan "Yakin hapus?" sekali lagi untuk tetap menghapus (buku yang hanya punya kategori ini menjadi belum punya kategori, buku lain tetap memakai kategorinya yang tersisa).' };
    }
    if (idx.length) {
      const sisa = list.filter(function (k) { return k.kode !== kode; }), mp = {};
      sisa.forEach(function (k) { mp[k.kode] = k.nama; });
      idx.forEach(function (i) {
        const ks = ddcList_(v[i][11]).filter(function (p) { return !kodeCocok_(p, kode); });
        v[i][11] = ks.join(', '); v[i][12] = ks.map(function (k) { return mp[k] || k; }).join(', '); v[i][13] = panggil_(ks[0] || '', v[i][3], v[i][2]);
      });
      s.getRange(2, 12, last - 1, 3).setNumberFormat('@');
      s.getRange(2, 12, last - 1, 3).setValues(v.map(function (r) { return [r[11], r[12], r[13]]; }));
    }
    simpanKat_(list.filter(function (k) { return k.kode !== kode; }));
    return { ok: true, msg: 'Kategori dihapus' + (idx.length ? ' (' + idx.length + ' buku jadi belum punya kategori)' : ''), list: getKategori() };
  } finally { lock.releaseLock(); }
}

/* Terapkan daftar kategori yang disarankan (kode angka gaya DDC), tanpa menghapus kategori buatan sendiri:
 * 1) kode huruf lama (FIK, BP, KOM, ...) diganti angka dan semua buku ikut diperbarui,
 * 2) kategori yang belum ada ditambahkan, 3) daftar diurutkan menurut kode, 4) kolom Kategori semua buku disegarkan. */
const KAT_PINDAH = [['FIK', '813'], ['BP', '373'], ['REF', '030'], ['BIO', '920'], ['KMK', '741'], ['QRN', '2971'], ['HDS', '2972'], ['FQH', '2973'], ['SIR', '2979'], ['EKO', '330'], ['MNJ', '650'], ['HKM', '340'], ['SOS', '301'], ['PSI', '150'], ['PND', '370'], ['KMN', '070'], ['BIN', '499'], ['ING', '420'], ['ASG', '490'], ['MAT', '510'], ['FIS', '530'], ['KIM', '540'], ['BLG', '570'], ['TEK', '620'], ['KOM', '004'], ['KES', '610'], ['LNK', '630'], ['SKR', '808'], ['MET', '001'], ['UTB', '371'], ['KRR', '378'], ['MOT', '158']];
const KAT_NAMA_LAMA = { '000': 'Karya Umum', '800': 'Sastra' };
function terapkanKategoriSaran() {
  let pindah = 0, ditambah = 0, segar = 0, lewat = 0;
  KAT_PINDAH.forEach(function (x) {
    const list = katList_(), ada = list.filter(function (k) { return k.kode === x[0]; })[0];
    if (!ada) return;
    if (list.some(function (k) { return k.kode === x[1]; })) { lewat++; return; } // kode angka sudah dipakai kategori lain
    const r = editKategori(x[0], x[1], ada.nama);
    if (r.ok) pindah++; else lewat++;
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cur = katList_(), ada = {};
    cur.forEach(function (k) { ada[k.kode] = k.nama; });
    const hasil = [];
    KATEGORI_URUT.forEach(function (kode) {
      if (!KATEGORI[kode]) return;
      let nama = ada[kode];
      if (nama === undefined) { nama = KATEGORI[kode]; ditambah++; }
      else if (KAT_NAMA_LAMA[kode] && nama === KAT_NAMA_LAMA[kode]) nama = KATEGORI[kode];
      hasil.push({ kode: kode, nama: nama });
    });
    cur.forEach(function (k) { if (!KATEGORI[k.kode]) hasil.push(k); }); // kategori buatan sendiri tetap di akhir
    simpanKat_(hasil);
    const s = sheet_(SH_BUKU), last = s.getLastRow();
    if (last >= 2) {
      const mp = {}; hasil.forEach(function (k) { mp[k.kode] = k.nama; });
      const rng = s.getRange(2, 12, last - 1, 2), lama = rng.getValues();
      const baru = lama.map(function (r) { const ks = ddcList_(r[0]); return [ks.join(', '), ks.map(function (k) { return mp[k] || k; }).join(', ')]; });
      baru.forEach(function (r, i) { if (r[0] !== String(lama[i][0]) || r[1] !== String(lama[i][1])) segar++; });
      if (segar) { rng.setNumberFormat('@'); rng.setValues(baru); }
    }
    return { ok: true, msg: 'Kategori diterapkan: ' + pindah + ' kode diganti angka, ' + ditambah + ' ditambah' + (segar ? ', ' + segar + ' buku disegarkan' : '') + (lewat ? ' (' + lewat + ' dilewati karena kode angkanya sudah dipakai)' : ''), list: getKategori() };
  } finally { lock.releaseLock(); }
}

/* Kembalikan daftar ke kategori bawaan. Data buku tidak diubah. */
function resetKategori() {
  const p = PropertiesService.getScriptProperties();
  p.deleteProperty(PROP_KATLIST); p.deleteProperty(PROP_KAT);
  KAT_CACHE_ = null;
  return { ok: true, msg: 'Kategori dikembalikan ke bawaan', list: getKategori() };
}

/* ===== Folder sumber tambahan (folder Drive lain yang ikut disinkronkan) =====
 * Folder utama "Koleksi Digital" selalu ikut. Folder lain harus bisa diakses akun pemilik aplikasi
 * (bagikan folder ke akun itu, minimal sebagai Pelihat). */
const PROP_SUMBER = 'FOLDER_SUMBER';
function sumberTambahan_() {
  try {
    const j = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_SUMBER) || '[]');
    return Array.isArray(j) ? j : [];
  } catch (e) { return []; }
}
function getFolderSumber() {
  const d = folderDigital_();
  const out = [{ id: d.getId(), nama: d.getName(), url: d.getUrl(), utama: true }];
  sumberTambahan_().forEach(function (k) {
    let nama = k.nama, url = 'https://drive.google.com/drive/folders/' + k.id;
    try { const f = DriveApp.getFolderById(k.id); nama = f.getName(); url = f.getUrl(); }
    catch (e) { nama = (k.nama || k.id) + ' (tidak bisa diakses)'; }
    out.push({ id: k.id, nama: nama, url: url, utama: false });
  });
  return out;
}
function tambahFolderSumber(input) {
  const id = driveId_(input);
  if (!id) return { ok: false, msg: 'Tempel link folder Google Drive (https://drive.google.com/drive/folders/...)' };
  let f;
  try { f = DriveApp.getFolderById(id); }
  catch (e) { return { ok: false, msg: 'Folder tidak ditemukan, atau akun pemilik aplikasi belum punya akses. Bagikan folder itu ke akun tersebut (minimal Pelihat). Pastikan juga yang ditempel adalah link folder, bukan file.' }; }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (id === folderDigital_().getId()) return { ok: false, msg: 'Itu sudah folder utama' };
    const list = sumberTambahan_();
    if (list.some(function (k) { return k.id === id; })) return { ok: false, msg: 'Folder ini sudah ada di daftar' };
    list.push({ id: id, nama: f.getName() });
    PropertiesService.getScriptProperties().setProperty(PROP_SUMBER, JSON.stringify(list));
    return { ok: true, msg: 'Folder "' + f.getName() + '" ditambahkan. Tekan Sinkronkan untuk memindainya.', list: getFolderSumber() };
  } finally { lock.releaseLock(); }
}
function hapusFolderSumber(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const list = sumberTambahan_().filter(function (k) { return k.id !== id; });
    PropertiesService.getScriptProperties().setProperty(PROP_SUMBER, JSON.stringify(list));
    return { ok: true, msg: 'Folder dilepas dari sinkronisasi. Buku yang sudah masuk tetap ada.', list: getFolderSumber() };
  } finally { lock.releaseLock(); }
}

/* ===== Dashboard siswa: riwayat baca & halaman terakhir ===== */
const SH_BACA = 'Bacaan';
const H_BACA = ['Siswa', 'Kode', 'Judul', 'Halaman', 'Total', 'Terakhir', 'Mulai'];
function bacaSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH_BACA);
  if (!s) {
    s = ss.insertSheet(SH_BACA);
    s.getRange(1, 1, 1, H_BACA.length).setValues([H_BACA]).setFontWeight('bold').setBackground('#e8f0fe');
    s.setFrozenRows(1);
  }
  return s;
}
/* ----- Akses dashboard siswa: hanya anggota perpustakaan ----- */
const SISWA_TTL_ = 30 * 24 * 3600 * 1000; // masa berlaku sesi masuk: 30 hari
function norm_(x) { return String(x || '').trim().replace(/\s+/g, ' '); }
function membersFromSheet_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Anggota');
  if (!s || s.getLastRow() < 2) return [];
  const v = s.getDataRange().getValues(), h = v[0].map(function (x) { return String(x).toLowerCase(); });
  const col = function (re, def) { const i = h.findIndex(function (x) { return re.test(x); }); return i >= 0 ? i : def; };
  const ci = col(/^(id|no\.? ?anggota|nomor anggota|kode)/, 0), cn = col(/nama/, 1), cx = col(/induk|^nis/, 2), ck = col(/kelas|jabatan/, 3);
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][ci] && !v[i][cn]) continue;
    out.push({ id: String(v[i][ci] || '').trim(), nama: String(v[i][cn] || '').trim(), induk: String(v[i][cx] || '').trim(), kelas: String(v[i][ck] || '').trim() });
  }
  return out;
}
/* Daftar anggota: memakai getMembers() bila ada di proyek, kalau tidak baca sheet "Anggota" */
function memberList_() {
  let list = null;
  if (typeof getMembers === 'function') { try { list = getMembers(); } catch (e) { list = null; } }
  if (!list || typeof list.map !== 'function') list = membersFromSheet_();
  return list.map(function (m) {
    return { id: String(m.id || '').trim(), nama: String(m.nama || '').trim(), induk: String(m.induk || '').trim(), kelas: String(m.kelas || '').trim() };
  }).filter(function (m) { return m.id && m.nama; });
}
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SISWA_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SISWA_SECRET', s); }
  return s;
}
function sign_(txt) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(txt, secret_())); }
function buatToken_(id) {
  const p = id + '|' + (Date.now() + SISWA_TTL_);
  return Utilities.base64EncodeWebSafe(p) + '.' + sign_(p);
}
/* Mengembalikan data anggota bila token sah, belum kedaluwarsa, dan anggotanya masih terdaftar; selain itu null */
function cekToken_(tok) {
  try {
    const parts = String(tok || '').split('.');
    if (parts.length !== 2) return null;
    const p = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    if (sign_(p) !== parts[1]) return null;
    const x = p.split('|');
    if (Number(x[1]) < Date.now()) return null;
    const id = x[0].toUpperCase();
    return memberList_().filter(function (m) { return m.id.toUpperCase() === id; })[0] || null;
  } catch (e) { return null; }
}
/* Masuk dengan Nomor Anggota (mis. AG-001) atau No. Induk */
function loginSiswa(kode) {
  const k = norm_(kode).replace(/\s/g, '').toUpperCase();
  if (!k) return { ok: false, msg: 'Masukkan nomor anggota atau No. Induk.' };
  const list = memberList_();
  const ag = function (s) { const x = String(s).toUpperCase().match(/^AG-?(\d+)$/); return x ? 'AG-' + parseInt(x[1], 10) : String(s).toUpperCase(); };
  const m = list.filter(function (x) { return ag(x.id) === ag(k); })[0] ||
            list.filter(function (x) { return x.induk && x.induk.replace(/\s/g, '').toUpperCase() === k; })[0];
  if (!m) return { ok: false, msg: 'Nomor tidak terdaftar sebagai anggota perpustakaan. Hubungi petugas perpustakaan untuk mendaftar.' };
  return { ok: true, token: buatToken_(m.id), nama: m.nama, id: m.id, kelas: m.kelas };
}
/* Dipakai antarmuka untuk memeriksa sesi tersimpan */
function cekSesiSiswa(tok) {
  const m = cekToken_(tok);
  return m ? { ok: true, nama: m.nama, id: m.id, kelas: m.kelas } : { ok: false, auth: true };
}

function simpanProgres(token, kode, halaman, total) {
  const m = cekToken_(token);
  if (!m) return { ok: false, auth: true, msg: 'Sesi tidak valid. Silakan masuk lagi.' };
  const nama = m.nama, key = m.id.toLowerCase(), namaKey = nama.toLowerCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan' };
    const judul = String(sheet_(SH_BUKU).getRange(row, 3).getValue());
    halaman = Math.max(0, parseInt(halaman, 10) || 0);
    total = Math.max(0, parseInt(total, 10) || 0);
    const p = bacaSheet_(), last = p.getLastRow(), now = new Date();
    if (last >= 2) {
      const v = p.getRange(2, 1, last - 1, 2).getValues();
      for (let i = 0; i < v.length; i++) {
        const sv = String(v[i][0]).toLowerCase();
        // kunci baru = nomor anggota; baris lama (berdasarkan nama) ikut diperbarui
        if ((sv === key || sv === namaKey) && String(v[i][1]) === String(kode)) {
          p.getRange(i + 2, 1).setValue(m.id);
          p.getRange(i + 2, 3, 1, 4).setValues([[judul, halaman, total, now]]);
          return { ok: true };
        }
      }
    }
    p.appendRow([m.id, kode, judul, halaman, total, now, now]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function getBacaan(token) {
  const m = cekToken_(token);
  if (!m) return { ok: false, auth: true };
  const key = m.id.toLowerCase(), namaKey = m.nama.toLowerCase();
  const p = bacaSheet_(), last = p.getLastRow();
  if (last < 2) return { ok: true, list: [] };
  const sm = sembunyiSet_();
  const sb = sheet_(SH_BUKU), lb = sb.getLastRow(), buku = {};
  if (lb >= 2) sb.getRange(2, 1, lb - 1, H_BUKU.length).getValues().forEach(function (r) { buku[String(r[0])] = rowToBook_(r); });
  const tz = Session.getScriptTimeZone(), out = [];
  p.getRange(2, 1, last - 1, H_BACA.length).getValues().forEach(function (r) {
    const sv = String(r[0]).toLowerCase();
    if (sv !== key && sv !== namaKey) return;
    const b = buku[String(r[1])];
    if (!b || !b.fileId || sm[String(b.kode)]) return;
    const t = r[5] instanceof Date ? r[5] : new Date(0);
    out.push({ kode: b.kode, judul: b.judul, penulis: b.penulis, cover: b.cover, format: b.format,
               halaman: Number(r[3]) || 0, total: Number(r[4]) || 0,
               terakhir: Utilities.formatDate(t, tz, 'dd/MM/yyyy HH:mm'), ts: t.getTime() });
  });
  return { ok: true, list: out.sort(function (a, b) { return b.ts - a.ts; }) };
}

/* Terjemahan teks yang diblok di pembaca (memakai LanguageApp bawaan Apps Script) */
function terjemahkan(teks, bahasa) {
  try {
    let t = String(teks || '').replace(/\s+/g, ' ').trim();
    if (!t) return { ok: false, msg: 'Teks kosong' };
    const lang = String(bahasa || 'id');
    if (!/^[A-Za-z]{2,3}(-[A-Za-z]{2,4})?$/.test(lang)) return { ok: false, msg: 'Kode bahasa tidak valid' };
    const dipotong = t.length > 4500;
    if (dipotong) t = t.substring(0, 4500);
    const hasil = LanguageApp.translate(t, '', lang);
    return { ok: true, teks: hasil, dipotong: dipotong };
  } catch (e) { return { ok: false, msg: 'Terjemahan gagal: ' + e.message }; }
}

/* PDF hasil scan: baca teks dari gambar halaman (OCR Drive, bahasa dideteksi otomatis) lalu terjemahkan */
function terjemahHalamanScan(b64, bahasa) {
  if (typeof Drive === 'undefined') {
    return { ok: false, msg: 'Aktifkan layanan "Drive API" di Apps Script (menu Services, tombol +), lalu deploy ulang.' };
  }
  const lang = String(bahasa || 'id');
  if (!/^[A-Za-z]{2,3}(-[A-Za-z]{2,4})?$/.test(lang)) return { ok: false, msg: 'Kode bahasa tidak valid' };
  let fileId = null;
  try {
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'halaman-ocr.jpg');
    const f = withRetry_(function () {
      if (Drive.Files.insert) return Drive.Files.insert({ title: 'ocr-sementara', mimeType: 'image/jpeg' }, blob, { ocr: true });
      return Drive.Files.create({ name: 'ocr-sementara', mimeType: MimeType.GOOGLE_DOCS }, blob);
    });
    fileId = f.id;
    const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + fileId + '/export?mimeType=text%2Fplain', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) throw new Error('Ekspor teks gagal (' + res.getResponseCode() + ')');
    let asli = res.getContentText().replace(/^\uFEFF/, '').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
    if (asli.replace(/[\s_\-.|]/g, '').length < 3) return { ok: false, msg: 'Tidak ada teks yang terbaca di halaman ini (gambar terlalu buram, atau halaman berisi gambar saja).' };
    const dipotong = asli.length > 4500;
    const hasil = LanguageApp.translate(dipotong ? asli.substring(0, 4500) : asli, '', lang);
    return { ok: true, asli: asli, teks: hasil, dipotong: dipotong };
  } catch (e) {
    return { ok: false, msg: 'OCR/terjemahan gagal: ' + e.message };
  } finally {
    if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
  }
}

/* Info file untuk pembaca PDF di aplikasi */
function infoFileBaca(kode, token) {
  try {
    if (token && tersembunyi_(kode)) return { ok: false, msg: 'Buku ini tidak tersedia untuk siswa.' };
    const row = findRowByKode_(kode);
    if (!row) return { ok: false };
    const id = String(sheet_(SH_BUKU).getRange(row, 16).getValue() || '');
    if (!id) return { ok: false };
    const f = DriveApp.getFileById(id);
    const pdf = f.getMimeType() === 'application/pdf' || /\.pdf$/i.test(f.getName());
    const epub = f.getMimeType() === 'application/epub+zip' || /\.epub$/i.test(f.getName());
    return { ok: true, pdf: pdf, epub: epub, size: f.getSize() };
  } catch (e) { return { ok: false, msg: e.message }; }
}
/* Ambil potongan file (base64). Hanya file yang terdaftar di katalog yang bisa dibaca. */
function ambilPotongan(kode, mulai, panjang, token) {
  try {
    const row = findRowByKode_(kode);
    if (!row) return { ok: false, msg: 'Buku tidak ditemukan' };
    if (token && tersembunyi_(kode)) return { ok: false, msg: 'Buku ini tidak tersedia untuk siswa.' };
    const id = String(sheet_(SH_BUKU).getRange(row, 16).getValue() || '');
    if (!id) return { ok: false, msg: 'Buku belum punya file digital' };
    mulai = Math.max(0, Number(mulai) || 0);
    panjang = Math.min(3 * 1024 * 1024, Math.max(1, Number(panjang) || 0));
    let bytes = null;
    try {
      const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true', {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), Range: 'bytes=' + mulai + '-' + (mulai + panjang - 1) },
        muteHttpExceptions: true
      });
      const c = res.getResponseCode();
      if (c === 200 || c === 206) {
        bytes = res.getContent();
        if (c === 200 && bytes.length > panjang) bytes = bytes.slice(mulai, mulai + panjang);
      }
    } catch (e) { bytes = null; }
    if (!bytes) bytes = DriveApp.getFileById(id).getBlob().getBytes().slice(mulai, mulai + panjang); // cadangan (lebih lambat)
    return { ok: true, data: Utilities.base64Encode(bytes) };
  } catch (e) { return { ok: false, msg: e.message }; }
}
