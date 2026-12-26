/**
 * CatatanWali.js — catatan wali kelas untuk rapor.
 * Satu baris per siswa per semester: kata kunci yang diketik wali kelas dan
 * kalimat akhirnya. Kalimatnya disusun di halaman (scripts-walikelas.html).
 * Kolom ekstrakurikuler: satu kegiatan per baris, "nama | predikat | keterangan".
 * Tiap guru hanya membaca dan menulis barisnya sendiri (kolom email_guru).
 * Pilihan pribadi (menu aktif, kelas perwalian, daftar ekstra) ada di UserProperties;
 * web app berjalan sebagai pengguna yang membuka, jadi tiap guru punya sendiri.
 */
const KOLOM_CATATAN_WALI_ = ['tahun', 'semester', 'kelas', 'nis', 'nama', 'kata_kunci', 'catatan_rapor', 'updated_at', 'ekstrakurikuler', 'email_guru'];
const PREDIKAT_EKSTRA_ = ['Sangat Baik', 'Baik', 'Cukup', 'Kurang'];

function _bacaPengaturan_(kunci) { return PropertiesService.getUserProperties().getProperty(kunci) || ''; }
function _simpanPengaturan_(kunci, nilai) { PropertiesService.getUserProperties().setProperty(kunci, String(nilai)); }

/** Dipakai index.html supaya menu tampil tanpa panggilan server tambahan */
function waliKelasAktif_() {
  try { return _bacaPengaturan_('wali_kelas') === '1'; } catch (e) { return false; }
}

/** Hampir semua guru menjadi Guru Wali: menunya aktif sampai guru menonaktifkannya */
function guruWaliAktif_() {
  try { return _bacaPengaturan_('guru_wali') !== '0'; } catch (e) { return true; }
}

function aturGuruWali(aktif) {
  authAdmin_();
  _simpanPengaturan_('guru_wali', aktif ? '1' : '0');
  return !!aktif;
}

function aturWaliKelas(aktif) {
  authAdmin_();
  _simpanPengaturan_('wali_kelas', aktif ? '1' : '');
  return !!aktif;
}

/**
 * Catatan perilaku siswa tidak boleh masuk spreadsheet pusat yang dipakai bersama.
 * Guru dengan spreadsheet sendiri memakai spreadsheet itu; yang datanya di pusat
 * (superadmin) memakai berkas pribadi di Drive-nya. Hasil null = belum ada berkas.
 */
function _bukuCatatanWali_(email, buat) {
  const id = _bacaPengaturan_('buku_catatan_wali');
  if (id) {
    try { return SpreadsheetApp.openById(id); }
    catch (e) { throw new Error('File "SAG Catatan Wali Kelas" di Google Drive Anda tidak bisa dibuka. Muat ulang halaman; kalau terhapus, pulihkan dari Sampah.'); }
  }
  const ss = getSpreadsheet_(), pusat = getCentralSpreadsheet_().getId();
  if (ss.getId() !== pusat) return ss;
  const milik = getStorageMode_() === 'per_guru' ? resolveSpreadsheetIdForUser_(email) : '';
  if (milik && milik !== pusat) throw new Error('Spreadsheet Anda sedang tidak bisa dibuka. Coba lagi sebentar.');
  if (!buat) return null;
  const baru = SpreadsheetApp.create('SAG Catatan Wali Kelas');
  baru.getSheets()[0].setName('CATATAN_WALI_KELAS');
  _simpanPengaturan_('buku_catatan_wali', baru.getId());
  return baru;
}

function _lembarCatatanWali_(ss) {
  let sh = ss.getSheetByName('CATATAN_WALI_KELAS');
  if (!sh || sh.getLastColumn() < KOLOM_CATATAN_WALI_.length) {
    ensureSheetWithHeader_(ss, 'CATATAN_WALI_KELAS', KOLOM_CATATAN_WALI_);
    sh = ss.getSheetByName('CATATAN_WALI_KELAS');
    // Teks biasa: catatan yang diawali "=" atau "-" tidak boleh dibaca sebagai rumus
    sh.getRange(1, 1, sh.getMaxRows(), 7).setNumberFormat('@');
    sh.getRange(1, 9, sh.getMaxRows(), 2).setNumberFormat('@');
  }
  return sh;
}

function _rapiEkstra_(x, n) { return String(x || '').replace(/[|\s]+/g, ' ').trim().slice(0, n); }

function _daftarEkstra_() {
  try { return JSON.parse(_bacaPengaturan_('daftar_ekstra') || '[]'); } catch (e) { return []; }
}

/** Nama ekstrakurikuler milik sekolah guru ini. Isian siswa tidak ikut berubah. */
function simpanDaftarEkstra(daftar) {
  assertLicenseActive();
  authAdmin_();
  const ada = {}, hasil = (Array.isArray(daftar) ? daftar : []).map(function(x) { return _rapiEkstra_(x, 60); }).filter(function(x) {
    const k = x.toLowerCase();
    return x && !ada[k] && (ada[k] = true);
  }).slice(0, 60);
  _simpanPengaturan_('daftar_ekstra', JSON.stringify(hasil));
  return hasil;
}

function _ekstraKeTeks_(a) {
  const bersih = _rapiEkstra_;
  return (Array.isArray(a) ? a : []).slice(0, 8).map(function(e) {
    const nama = bersih(e && e.nama, 60);
    return nama ? [nama, PREDIKAT_EKSTRA_.indexOf(e.predikat) < 0 ? 'Baik' : e.predikat, bersih(e.ket, 300)].join(' | ') : '';
  }).filter(Boolean).join('\n');
}

function _teksKeEkstra_(t) {
  return String(t || '').split('\n').filter(function(x) { return x.trim(); }).map(function(x) {
    const p = x.split('|').map(function(y) { return y.trim(); });
    return { nama: p[0], predikat: PREDIKAT_EKSTRA_.indexOf(p[1]) < 0 ? 'Baik' : p[1], ket: p[2] || '' };
  });
}

/** Kelas yang sudah punya data siswa di tahun ajaran ini: [{kelas, jumlah siswa aktif}] */
function _kelasBerdataSiswa_(email) {
  const tahun = getSetting().tahun_pelajaran || '', n = {};
  (sheet('SISWA') ? getSheetCached('SISWA', 120).slice(1) : []).forEach(function(r) {
    const k = String(r[0] || '').trim();
    if (k && k.toUpperCase() !== 'ALUMNI' && String(r[5]).toLowerCase().trim() === email && _siswaRowAktif_(r, tahun)) n[k] = (n[k] || 0) + 1;
  });
  return Object.keys(n).sort().map(function(k) { return { kelas: k, jumlah: n[k] }; });
}

/** Isi pilihan "Kelas perwalian" di Setting */
function getPilihanKelasWali() {
  const daftar = _kelasBerdataSiswa_(authAdmin_().email), kelas = _bacaPengaturan_('kelas_perwalian');
  return { daftar: daftar, kelas: daftar.some(function(x) { return x.kelas === kelas; }) ? kelas : '' };
}

function aturKelasPerwalian(kelas) {
  kelas = String(kelas || '').trim();
  if (!_kelasBerdataSiswa_(authAdmin_().email).some(function(x) { return x.kelas === kelas; })) throw new Error('Kelas ini belum punya data siswa.');
  _simpanPengaturan_('kelas_perwalian', kelas);
  return kelas;
}

/** kelas kosong = pakai kelas perwalian yang terakhir dipilih */
function getCatatanWaliKelas(kelas) {
  const email = authAdmin_().email;
  // Kelas perwalian belum tentu kelas yang diajar: kelas di Data Siswa ikut ditawarkan
  const daftar = Array.from(new Set(getKelasDiampuAktifForUser_(email).concat(getKelasUntukImportBinaan()))).sort();
  const dipilih = String(kelas || '').trim();
  kelas = dipilih || _bacaPengaturan_('kelas_perwalian');
  if (daftar.indexOf(kelas) < 0) kelas = '';
  if (dipilih && kelas && kelas !== _bacaPengaturan_('kelas_perwalian')) _simpanPengaturan_('kelas_perwalian', kelas);
  const s = getSetting();
  const hasil = { daftarKelas: daftar, kelas: kelas, tahun: s.tahun_pelajaran, semester: s.semester, siswa: [], daftarEkstra: _daftarEkstra_() };
  if (!kelas) return hasil;

  const nis = {}, nama = {}, buku = _bukuCatatanWali_(email, false);
  const sh = buku && buku.getSheetByName('CATATAN_WALI_KELAS');
  (sh ? sh.getDataRange().getValues().slice(1) : []).forEach(function(r) {
    if (String(r[9]) !== email || String(r[0]) !== s.tahun_pelajaran || String(r[1]) !== s.semester) return;
    const isi = { kunci: String(r[5] || ''), catatan: String(r[6] || ''), ekstra: _teksKeEkstra_(r[8]) };
    nis[String(r[3])] = isi;
    if (String(r[2]) === kelas) nama[String(r[4]).toLowerCase()] = isi;
  });
  hasil.siswa = getDataSiswaUntukNilai(kelas).map(function(x) {
    // Cadangan lewat nama: NIS sementara bisa berubah saat daftar siswa dilengkapi
    const isi = nis[String(x.nis)] || nama[String(x.nama).toLowerCase()] || { kunci: '', catatan: '', ekstra: [] };
    return { no: String(x.no_absen || ''), nis: String(x.nis), nama: String(x.nama), kunci: isi.kunci, catatan: isi.catatan, ekstra: isi.ekstra };
  });
  return hasil;
}

/** d: {tahun, semester, kelas, baris: [{nis, nama, kunci, catatan, ekstra: [{nama, predikat, ket}]}]} — hanya siswa yang berubah */
function simpanCatatanWaliKelas(d) {
  if (!d || !d.kelas || !d.tahun || !d.semester || !Array.isArray(d.baris) || !d.baris.length) throw new Error('Catatan yang dikirim tidak lengkap.');
  assertLicenseActive();
  const email = authAdmin_().email;
  const lock = LockService.getUserLock();   // data milik satu guru: jangan menahan simpanan guru lain
  lock.waitLock(20000);
  try {
    const sh = _lembarCatatanWali_(_bukuCatatanWali_(email, true));
    const data = sh.getDataRange().getValues();
    const letak = {}, letakNama = {};
    data.forEach(function(r, i) {
      if (!i || String(r[9]) !== email || String(r[0]) !== d.tahun || String(r[1]) !== d.semester) return;
      letak[String(r[3])] = i;
      if (String(r[2]) === d.kelas) letakNama[String(r[4]).toLowerCase()] = i;
    });
    d.baris.forEach(function(b) {
      const nis = String(b.nis || '').trim(), nama = String(b.nama || '').trim();
      if (!nis) throw new Error('Ada siswa tanpa NIS.');
      const isi = [d.tahun, d.semester, d.kelas, nis, nama, String(b.kunci || '').trim().slice(0, 500), String(b.catatan || '').trim().slice(0, 2000), new Date(), _ekstraKeTeks_(b.ekstra), email];
      let i = letak[nis];
      if (i === undefined) i = letakNama[nama.toLowerCase()];
      if (i === undefined) i = data.length;
      data[i] = isi;
      letak[nis] = i;
    });
    sh.getRange(1, 1, data.length, 10).setValues(data.map(function(r) { return r.slice(0, 10); }));
    return { tersimpan: d.baris.length };
  } finally {
    lock.releaseLock();
  }
}
