// =============================================================
// api_nilai.js  –  Modul Input & Pengolahan Nilai Siswa
// Jurnal Guru Digital v3.2  |  Modular – tidak ubah Code.js
// =============================================================
'use strict';

/* ==================== PRIVATE HELPERS ==================== */

/** Pastikan sheet NILAI_SISWA ada + header lengkap */
function sheetNilai_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('NILAI_SISWA');
  if (!sh) {
    sh = ss.insertSheet('NILAI_SISWA');
    sh.appendRow([
      'id', 'nis', 'nama_siswa', 'kelas', 'mapel',
      'uh1', 'uh2', 'uh3',
      'tgs1', 'tgs2', 'tgs3',
      'tgsk1', 'tgsk2', 'tgsk3',
      'pts', 'pas', 'pat',
      'rata_uh', 'rata_tugas', 'nilai_fix', 'nilai_asli', 'nilai_katrol',
      'nilai_remedial', 'nilai_akhir',
      'tahun', 'semester', 'owner_email', 'rapor_tetap'
    ]);
    sh.setFrozenRows(1);
  } else {
    const lastCol = sh.getLastColumn();
    const header  = lastCol > 0
      ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').toLowerCase().trim())
      : [];
    const missing = ['tgsk1', 'tgsk2', 'tgsk3', 'rapor_tetap'].filter(c => header.indexOf(c) === -1);
    if (missing.length) {
      sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]);
    }
  }
  return sh;
}

/** Pastikan sheet SETTING_NILAI ada + header lengkap */
function sheetSettingNilai_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('SETTING_NILAI');
  if (!sh) {
    sh = ss.insertSheet('SETTING_NILAI');
    sh.appendRow([
      'kelas', 'mapel', 'tahun', 'semester',
      'nilai_min_target', 'nilai_max_target', 'kkm', 'owner_email'
    ]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Cek hak akses admin/superadmin, kembalikan objek auth */
function authAdmin_() {
  const auth = getAuth();
  if (auth.role !== 'admin' && auth.role !== 'superadmin') {
    throw new Error('AKSES_DITOLAK');
  }
  return auth;
}

/**
 * Hitung nilai turunan untuk 1 baris.
 * @param {object} r  – raw row: {uh1,uh2,uh3,tgs1,tgs2,tgs3,pts,pas,pat,semester}
 * @returns {object}  – {rata_uh, rata_tugas, nilai_fix, nilai_asli}
 */
function hitungNilaiRow_(r) {
  const parse = (v) => {
    if (v === null || v === undefined || v === '') return null;
    const n = Number(v);
    return isNaN(n) ? null : n;
  };

  const avg = (arr) => {
    const vals = arr.map(parse).filter(v => v !== null);
    return vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : null;
  };

  const rata_uh     = avg([r.uh1, r.uh2, r.uh3]);
  const rata_tugas  = avg([r.tgs1, r.tgs2, r.tgs3, r.tgsk1, r.tgsk2, r.tgsk3]);

  // nilai_fix ("Rata Total") = rata Tugas & UH — sejak v144 hanya informasi
  // (kolom opsional), TIDAK lagi dipakai di rumus Nilai Akhir Murni.
  let nilai_fix = null;
  if (rata_uh !== null && rata_tugas !== null) {
    nilai_fix = (rata_uh + rata_tugas) / 2;
  } else if (rata_uh !== null) {
    nilai_fix = rata_uh;
  } else if (rata_tugas !== null) {
    nilai_fix = rata_tugas;
  }

  // Ganjil → PAS  |  Genap → PAT
  const isGenap   = String(r.semester || '').toLowerCase().includes('genap');
  const uas       = isGenap ? parse(r.pat) : parse(r.pas);
  const pts_num   = parse(r.pts);

  // Nilai Akhir Murni (v144, Sistem Pengolahan Nilai Rapor sekolah):
  // 30% rata Tugas (formatif: TGS + TK) + 20% rata UH (sumatif materi)
  // + 25% PTS + 25% ASAS/ASAT. Kalau belum semua komponen terisi (mis.
  // ASAS/ASAT belum diujikan), dihitung dari komponen yang SUDAH ADA saja
  // dengan bobot dinormalisasi ulang, supaya ada progres sementara. Kalau
  // keempatnya lengkap, bobot totalnya tepat 1.0.
  // HARUS identik dengan nilaiHitungRow_() di scripts-nilai.html.
  // v152 (keputusan guru 2026-12-05) — MENGGANTIKAN 30/20/25/25 di atas:
  // Skema 50:50 Panduan Pembelajaran & Asesmen. Sumatif Lingkup Materi =
  // rata-rata SEMUA nilai TGS1-3 + TK1-3 + UH1-3 + PTS (tiap nilai bobot sama,
  // yang kosong tidak dihitung); Nilai Akhir Murni = (Lingkup + ASAS/ASAT) / 2.
  // Bila ASAS/ASAT belum ada → Lingkup saja (dan sebaliknya).
  const lingkup = avg([r.tgs1, r.tgs2, r.tgs3, r.tgsk1, r.tgsk2, r.tgsk3, r.uh1, r.uh2, r.uh3, r.pts]);
  const nilai_asli = (lingkup !== null && uas !== null) ? (lingkup + uas) / 2
    : (lingkup !== null ? lingkup : uas);

  return { rata_uh, rata_tugas, nilai_fix, nilai_asli };
}

/**
 * Normalisasi nilai katrol untuk seluruh batch.
 * @param {Array}  rows       – input rows dengan field nilai_asli
 * @param {number} minTarget  – nilai katrol terendah yg diinginkan
 * @param {number} maxTarget  – nilai katrol tertinggi yg diinginkan
 * @returns {Array} rows + nilai_katrol + nilai_akhir
 */
/* ---- Aturan Rapor (v144) — identik dengan versi UI di scripts-nilai.html ----
 * 1. Katrol rentang Min–Max Target (seperti sebelumnya), lalu ambil yang
 *    tertinggi dari katrol & remedial, dibulatkan ke bilangan bulat.
 * 2. Siswa TUNTAS (semua komponen yang sudah dinilai di kelasnya terisi)
 *    yang punya Nilai Rapor semester sebelumnya (mapel sama, guru sama,
 *    dicocokkan lewat NIS): Nilai Rapor minimal = rapor lalu + 1.
 * 3. Batas atas Nilai Rapor = 94 (NILAI_RAPOR_MAKS_), kecuali tingkat yang
 *    punya batas sendiri di BATAS_RAPOR_PER_TINGKAT_ (keputusan guru 2026-12-05:
 *    HANYA kelas 8 → Nilai Rapor min 77, maks 90).
 */
const NILAI_RAPOR_MAKS_ = 94;
const BATAS_RAPOR_PER_TINGKAT_ = { '8': { min: 77, max: 90 }, 'VIII': { min: 77, max: 90 } };
function _batasRapor_(kelas) {
  const b = BATAS_RAPOR_PER_TINGKAT_[_extractTingkatNilai_(kelas)];
  return { min: b ? b.min : null, max: b ? b.max : NILAI_RAPOR_MAKS_ };
}
const KOMPONEN_TUNTAS_NILAI_ = ['tgs1','tgs2','tgs3','tgsk1','tgsk2','tgsk3','uh1','uh2','uh3','pts'];

function _isiNilai_(v) {
  return v !== null && v !== undefined && v !== '' && !isNaN(Number(v));
}
/** Komponen yang sudah dinilai (minimal 1 siswa punya nilainya) di batch ini */
function _komponenDinilai_(rows, semester) {
  const isGenap = String(semester || '').toLowerCase().includes('genap');
  const daftar = KOMPONEN_TUNTAS_NILAI_.concat(isGenap ? 'pat' : 'pas');
  return daftar.filter(f => rows.some(r => _isiNilai_(r[f])));
}
function _siswaTuntas_(r, komponen) {
  return komponen.length > 0 && komponen.every(f => _isiNilai_(r[f]));
}
/** Nilai Rapor final dari katrol, remedial, rapor lalu & status tuntas */
// Grafik rapor stabil/naik pelan (keputusan guru 2026-12-05, revisi terakhir):
// bila ada rapor semester lalu, Nilai Rapor = rapor lalu (STABIL), kecuali
// siswa tuntas (semua nilai terisi) yang nilai katrol/remedial semester ini
// LEBIH TINGGI dari rapor lalu → +1. Rapor lalu di atas 87 → tetap stabil.
// Tidak pernah turun, naik maksimal 1.
const RAPOR_STABIL_DI_ATAS_ = 87;
function _nilaiRaporFinal_(katrol, remedial, raporLalu, tuntas, kelas) {
  let akhir = Math.round(remedial !== null ? Math.max(katrol, remedial) : katrol);
  if (raporLalu !== null && raporLalu !== undefined && raporLalu !== '' && !isNaN(raporLalu)) {
    const lalu = Math.round(Number(raporLalu));
    const naik = tuntas && lalu <= RAPOR_STABIL_DI_ATAS_ && akhir > lalu;
    akhir = lalu + (naik ? 1 : 0);
  }
  const batas = _batasRapor_(kelas);
  if (batas.min !== null) akhir = Math.max(akhir, batas.min);
  return Math.min(akhir, batas.max);
}

/** Periode sebelumnya: Genap → Ganjil tahun yang sama; Ganjil → Genap tahun lalu */
function _tahunKey_(t) {
  const m = String(t || '').match(/(\d{4})\D+(\d{4})/);
  return m ? m[1] + '-' + m[2] : String(t || '').trim();
}
function _periodeSebelum_(tahun, semester) {
  const sem = normalizeSemesterServer_(semester);
  const key = _tahunKey_(tahun);
  if (sem === 'Genap') return { tahunKey: key, semester: 'Ganjil' };
  const m = key.match(/^(\d{4})-(\d{4})$/);
  if (!m) return null;
  return { tahunKey: (Number(m[1]) - 1) + '-' + (Number(m[2]) - 1), semester: 'Genap' };
}
/**
 * Peta NIS → Nilai Rapor semester sebelumnya (mapel & guru yang sama).
 * @param {Array[]} data  isi NILAI_SISWA (baris 0 = header)
 */
function _raporLaluMap_(data, mapel, tahun, semester, email) {
  const out = {};
  const prev = _periodeSebelum_(tahun, semester);
  if (!prev || !data || data.length < 2) return out;
  const h = data[0].map(x => String(x || '').toLowerCase().trim());
  const ix = n => h.indexOf(n);
  const em = String(email || '').toLowerCase().trim();
  const mp = String(mapel || '').toLowerCase().trim();
  data.slice(1).forEach(r => {
    if (String(r[ix('owner_email')]).toLowerCase().trim() !== em) return;
    if (String(r[ix('mapel')]).toLowerCase().trim() !== mp) return;
    if (_tahunKey_(r[ix('tahun')]) !== prev.tahunKey) return;
    if (normalizeSemesterServer_(r[ix('semester')]) !== prev.semester) return;
    const nis = String(r[ix('nis')] || '').trim();
    const v = r[ix('nilai_akhir')];
    if (!nis || !_isiNilai_(v)) return;
    const n = Number(v);
    if (out[nis] === undefined || n > out[nis]) out[nis] = n;
  });
  return out;
}

/** Kolom rapor_tetap = Nilai Rapor yang ditetapkan guru untuk satu siswa di satu
 *  periode; kalau terisi, dipakai apa adanya dan tidak dihitung ulang. */
function _raporTetap_(r) {
  const v = r ? r.rapor_tetap : '';
  return _isiNilai_(v) && !isNaN(Number(v)) ? Number(v) : null;
}

function hitungKatrolBatch_(rows, minTarget, maxTarget, raporLalu, semester, kelas) {
  raporLalu = raporLalu || {};
  const komponen = _komponenDinilai_(rows, semester);
  const validAsli = rows
    .map(r => r.nilai_asli)
    .filter(v => v !== null && v !== undefined && !isNaN(v));

  if (!validAsli.length) return rows;

  const minAsli = Math.min(...validAsli);
  const maxAsli = Math.max(...validAsli);

  return rows.map(r => {
    const asli = r.nilai_asli;
    if (asli === null || asli === undefined || isNaN(asli)) {
      return { ...r, nilai_katrol: null, nilai_akhir: _raporTetap_(r) };
    }

    let katrol;
    if (maxAsli === minAsli) {
      // Edge case: semua siswa nilai sama → semua dapat minTarget
      katrol = minTarget;
    } else {
      katrol = ((asli - minAsli) / (maxAsli - minAsli)) * (maxTarget - minTarget) + minTarget;
    }
    katrol = Math.round(katrol * 100) / 100;

    const remedial = r.nilai_remedial !== null && r.nilai_remedial !== undefined && r.nilai_remedial !== ''
      ? Number(r.nilai_remedial) : null;
    // Nilai Akhir (Rapor) = bilangan bulat — lihat _nilaiRaporFinal_.
    // Identik dengan nilaiHitungKatrolBatch_UI() di scripts-nilai.html.
    const lalu = raporLalu[String(r.nis || '').trim()];
    const tetap = _raporTetap_(r);
    const nilai_akhir = tetap !== null ? tetap : _nilaiRaporFinal_(katrol, remedial, lalu === undefined ? null : lalu,
      _siswaTuntas_(r, komponen), kelas !== undefined ? kelas : r.kelas, asli);

    return { ...r, nilai_katrol: katrol, nilai_akhir };
  });
}

/** Helper: round 2 desimal atau kosong */
function rnd2_(v) {
  if (v === null || v === undefined || v === '') return '';
  const n = Number(v);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

/** Helper: parse number atau empty string */
function num_(v) {
  if (v === null || v === undefined || v === '') return '';
  const n = Number(v);
  return isNaN(n) ? '' : n;
}

/** Versi data untuk deteksi konflik edit paralel */
function getNilaiDataVersion_(kelas, mapel, tahun, semester, ownerEmail, sheetRef) {
  const sh   = sheetRef || sheetNilai_();
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return 0;

  const h   = rows[0];
  const idx = (n) => h.indexOf(n);

  let latest = 0;
  rows.slice(1).forEach(r => {
    const ownerOk = String(r[idx('owner_email')]).toLowerCase().trim() === String(ownerEmail || '').toLowerCase().trim();
    const match = ownerOk
      && String(r[idx('kelas')]).trim()    === String(kelas).trim()
      && String(r[idx('mapel')]).trim()    === String(mapel).trim()
      && String(r[idx('tahun')]).trim()    === String(tahun).trim()
      && String(r[idx('semester')]).trim() === String(semester).trim();
    if (!match) return;

    const id = String(r[idx('id')] || '');
    const m  = id.match(/^NL_(\d+)_/);
    const ts = m ? Number(m[1]) : 0;
    if (!isNaN(ts) && ts > latest) latest = ts;
  });

  return latest;
}

/**
 * Ringkasan {kelas,mapel,tahun,semester} milik satu owner dari NILAI_SISWA,
 * di-cache 3 menit supaya dropdown Tahun/Semester/Kelas/Mapel di tab Nilai
 * tidak perlu getDataRange().getValues() dari sheet (bisa besar & lambat)
 * berkali-kali setiap kali salah satu dropdown diganti. Cache dihapus begitu
 * ada perubahan nyata lewat simpanNilaiSiswa().
 */
function _nilaiOwnerIndex_(ownerEmail) {
  const email = String(ownerEmail || '').toLowerCase().trim();
  const cacheKey = 'NILAI_IDX_' + email.replace(/[^a-z0-9]/gi, '_');
  const cache = CacheService.getScriptCache();

  try {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (e) { /* cache miss/corrupt, lanjut baca sheet */ }

  const sh   = sheetNilai_();
  const rows = sh.getDataRange().getValues();
  const h    = rows[0];
  const idx  = (n) => h.indexOf(n);

  const list = rows.slice(1)
    .filter(r => String(r[idx('owner_email')]).toLowerCase().trim() === email)
    .map(r => ({
      kelas   : String(r[idx('kelas')]    || '').trim(),
      mapel   : String(r[idx('mapel')]    || '').trim(),
      tahun   : String(r[idx('tahun')]    || '').trim(),
      semester: String(r[idx('semester')] || '').trim()
    }));

  try { cache.put(cacheKey, JSON.stringify(list), 180); } catch (e) { /* > 100KB, biarkan tanpa cache */ }
  return list;
}

function _nilaiOwnerIndexClear_(ownerEmail) {
  try {
    const email = String(ownerEmail || '').toLowerCase().trim();
    CacheService.getScriptCache().remove('NILAI_IDX_' + email.replace(/[^a-z0-9]/gi, '_'));
  } catch (e) { /* no-op */ }
}


/* ==================== PUBLIC API ==================== */

/**
 * Daftar kelas milik user saat ini (berdasarkan email uploader di sheet SISWA).
 * Superadmin maupun Admin hanya melihat kelas yang mereka upload sendiri.
 */
function getAllKelasUntukNilai() {
  const auth = authAdmin_();
  const sh = sheet('SISWA');
  if (!sh) return [];

  const email = auth.email.toLowerCase().trim();
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data  = sh.getDataRange().getValues().slice(1);
  const filtered = data.filter(r =>
    String(r[5]).toLowerCase().trim() === email && _siswaRowMatchesPeriode_(r, tahunAktif)
  );
  const kelas = [...new Set(filtered.map(r => String(r[0]).trim()).filter(Boolean))];
  return kelas.sort();
}

/**
 * Data siswa pada kelas tertentu — hanya siswa yang diupload oleh user ini.
 * @param {string} kelas
 * @returns {Array} [{no_absen, nis, nama, jk}]
 */
function getDataSiswaUntukNilai(kelas) {
  const auth = authAdmin_();
  const sh = sheet('SISWA');
  if (!sh) return [];

  const email = auth.email.toLowerCase().trim();
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data  = sh.getDataRange().getValues().slice(1);
  return data
    .filter(r =>
      String(r[0]).trim() === String(kelas).trim()
      && String(r[5]).toLowerCase().trim() === email
      && _siswaRowAktif_(r, tahunAktif)
    )
    .map(r => ({
      no_absen: r[1],
      nis     : r[2],
      nama    : r[3],
      jk      : r[4]
    }))
    .sort((a, b) => Number(a.no_absen) - Number(b.no_absen));
}

// =====================================================================
// KELOLA SISWA (guru sendiri) — versi self-service dari
// superadminGetSiswaUntukKelola/TambahSiswaKeKelas/HapusSiswaDariKelas
// (SuperAdmin.js), supaya guru TIDAK PERLU minta SuperAdmin tiap ada
// siswa pindah masuk/keluar di tengah semester. Selalu beroperasi di
// SISWA milik akun yang login sendiri (authAdmin_()) — tidak bisa
// menyentuh data guru lain, beda dengan versi SuperAdmin yang eksplisit
// pilih guru target. Kolom SISWA tetap (lihat Jurnal.js): 0=Kelas,
// 1=no_absen, 2=NIS, 3=nama_lengkap, 4=jk, 5=owner_email,
// 6=tahun_pelajaran.
// =====================================================================

/** Kelas yang diajar ditambah kelas lain yang data siswanya sudah dimasukkan (mis. kelas perwalian) */
function getKelasUntukKelola() {
  authAdmin_();
  return Array.from(new Set(getKelas().concat(getAllKelasUntukNilai()))).filter(function(k) { return String(k).toUpperCase() !== 'ALUMNI'; }).sort();
}

function guruGetSiswaUntukKelola(kelas) {
  const auth = authAdmin_();
  const kls = String(kelas || '').trim();
  if (!kls) throw new Error('Pilih kelas.');
  const sh = sheet('SISWA');
  if (!sh) return [];

  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0] || '').trim() !== kls) continue;
    if (String(r[5] || '').toLowerCase().trim() !== auth.email) continue;
    if (!_siswaRowMatchesPeriode_(r, tahunAktif)) continue;
    out.push({ rowNumber: i + 1, no_absen: r[1] || '', nis: r[2] || '', nama: r[3] || '', jk: r[4] || '', aktif: !_siswaNonaktif_(r) });
  }
  out.sort((a, b) => (b.aktif - a.aktif) || Number(a.no_absen) - Number(b.no_absen));
  return out;
}

function guruTambahSiswaKeKelas(kelas, data) {
  const auth = authAdmin_();
  const kls = String(kelas || '').trim();
  if (!kls) throw new Error('Pilih kelas.');
  const nama = String(data && data.nama || '').trim();
  if (!nama) throw new Error('Nama siswa wajib diisi.');

  let sh = sheet('SISWA');
  if (!sh) {
    sh = getSpreadsheet_().insertSheet('SISWA');
    sh.appendRow(['Kelas', 'no_absen', 'NIS', 'nama_lengkap', 'jk', 'owner_email', 'tahun_pelajaran']);
  }
  const setting = getSetting();
  const tahunAktif = setting.tahun_pelajaran || '';
  sh.appendRow([kls, data.no_absen || '', data.nis || '', nama, data.jk || '', auth.email, tahunAktif]);
  invalidateCache_('SISWA');
  _syncSiswaTambahKeRiwayat_({ nis: data.nis, nama, jk: data.jk }, tahunAktif, setting.semester || '', kls);
  logAudit('TAMBAH_SISWA', kls, nama);
  return { ok: true };
}

function guruHapusSiswaDariKelas(kelas, rowNumber, namaKonfirmasi) {
  const auth = authAdmin_();
  const kls = String(kelas || '').trim();
  const row = Number(rowNumber);
  if (!kls || !row) throw new Error('Data tidak lengkap.');
  const sh = sheet('SISWA');
  if (!sh) throw new Error('Belum ada data siswa.');

  const rowVals = sh.getRange(row, 1, 1, 7).getValues()[0];
  if (String(rowVals[0] || '').trim() !== kls || String(rowVals[5] || '').toLowerCase().trim() !== auth.email) {
    throw new Error('Baris tidak cocok (data mungkin sudah berubah di tempat lain) — muat ulang daftar siswa.');
  }
  const nama = String(rowVals[3] || '');
  if (namaKonfirmasi && nama.trim() !== String(namaKonfirmasi).trim()) {
    throw new Error('Baris tidak cocok (data mungkin sudah berubah di tempat lain) — muat ulang daftar siswa.');
  }
  const nis = String(rowVals[2] || '');

  sh.deleteRow(row);
  invalidateCache_('SISWA');
  const setting = getSetting();
  _syncSiswaKeluarKeRiwayat_(nis, nama, setting.tahun_pelajaran || '', setting.semester || '', kls);
  logAudit('HAPUS_SISWA', kls, nama);
  return { ok: true };
}

/**
 * Aktifkan / nonaktifkan siswa, mis. pindah sekolah di tengah semester. Baris, nilai,
 * absensi, dan catatannya tidak dihapus: siswa hanya tidak ikut di daftar kelas aktif.
 * Riwayat kelas (dipakai Promosi Siswa) dan daftar murid binaan guru ini ikut disesuaikan.
 */
function guruAturStatusSiswa(kelas, rowNumber, nama, aktif) {
  assertLicenseActive();
  const auth = authAdmin_();
  const kls = String(kelas || '').trim(), row = Number(rowNumber), sh = sheet('SISWA');
  if (!kls || !(row > 1) || !sh) throw new Error('Data tidak lengkap.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    ensureSiswaTahunKolom_();
    if (String(sh.getRange(1, SISWA_STATUS_COL_ + 1).getValue()).toLowerCase().trim() !== 'status') throw new Error('Kolom status di data siswa tidak dikenali. Unggah ulang data siswa kelas ini dari template.');
    const r = sh.getRange(row, 1, 1, SISWA_STATUS_COL_ + 1).getValues()[0];
    if (String(r[0]).trim() !== kls || String(r[5]).toLowerCase().trim() !== auth.email || String(r[3]).trim() !== String(nama).trim()) {
      throw new Error('Daftar siswa sudah berubah. Tampilkan ulang daftarnya, lalu coba lagi.');
    }
    sh.getRange(row, SISWA_STATUS_COL_ + 1).setValue(aktif ? '' : 'NONAKTIF');
    invalidateCache_('SISWA');
    const s = getSetting(), nis = String(r[2] || '').trim(), tahun = s.tahun_pelajaran || '';
    if (aktif && !_syncSiswaKeluarKeRiwayat_(nis, String(r[3]), tahun, s.semester || '', kls, undefined, true)) _syncSiswaTambahKeRiwayat_({ nis: nis, nama: String(r[3]), jk: r[4] }, tahun, s.semester || '', kls);
    if (!aktif) _syncSiswaKeluarKeRiwayat_(nis, String(r[3]), tahun, s.semester || '', kls);
    _aturStatusBinaan_(auth.email, nis, String(r[3]), kls, tahun, aktif);
  } finally {
    lock.releaseLock();
  }
  invalidateDashboardCache_();
  logAudit(aktif ? 'AKTIFKAN_SISWA' : 'NONAKTIFKAN_SISWA', kls, String(nama));
  return { ok: true };
}

function _aturStatusBinaan_(email, nis, nama, kelas, tahun, aktif) {
  const sh = getSpreadsheet_().getSheetByName('SISWA_BINAAN');
  if (!sh || sh.getLastRow() < 2) return;
  const k = _siswaBinaanColIdx_(sh), kunci = nama.toLowerCase().trim();
  sh.getDataRange().getValues().forEach(function(r, i) {
    if (!i || String(r[k.guru_wali]).toLowerCase().trim() !== email) return;
    const t = String(r[k.tahun_pelajaran] || '').trim();
    if (t && tahun && t !== tahun) return;
    const sama = nis ? String(r[k.nis]).trim() === nis : String(r[k.nama_siswa]).toLowerCase().trim() === kunci && String(r[k.kelas]).trim() === kelas;
    if (sama) sh.getRange(i + 1, k.status + 1).setValue(aktif ? 'aktif' : 'nonaktif');
  });
  invalidateCache_('SISWA_BINAAN');
}

/**
 * _siswaAktifSet_(kelas, ownerEmail)
 * NIS + nama siswa yang MASIH ADA di roster SISWA sekarang (periode
 * aktif) untuk kelas+guru ini — dipakai "Kelola Siswa per Kelas" (tab
 * Setting) baru dikeluarkan masih muncul di Riwayat Nilai/Ketuntasan
 * Kelas/remedial walau sudah tidak di roster (nilai_siswa TIDAK dihapus
 * saat "Keluarkan", sengaja, supaya histori aman — tapi harus
 * disembunyikan dari tampilan periode AKTIF biar tidak membingungkan).
 * Cocokkan lewat NIS (utama) atau nama (fallback kalau NIS kosong).
 */
function _siswaAktifSet_(kelas, ownerEmail) {
  const result = { nisSet: new Set(), namaSet: new Set(), jkByNis: {}, jkByNama: {} };
  const sh = sheet('SISWA');
  if (!sh) return result;
  const email = String(ownerEmail || '').toLowerCase().trim();
  const kls = String(kelas || '').trim();
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0] || '').trim() !== kls) continue;
    if (String(r[5] || '').toLowerCase().trim() !== email) continue;
    if (!_siswaRowAktif_(r, tahunAktif)) continue;
    const nis = String(r[2] || '').trim();
    const nama = String(r[3] || '').trim().toLowerCase();
    const jk = String(r[4] || '').trim();
    if (nis) { result.nisSet.add(nis); if (jk) result.jkByNis[nis] = jk; }
    if (nama) { result.namaSet.add(nama); if (jk) result.jkByNama[nama] = jk; }
  }
  return result;
}

/** true kalau (tahun,semester) yang diminta SAMA dengan periode aktif akun ini sekarang. */
function _samaPeriodeAktif_(tahun, semester) {
  let setting = {};
  try { setting = getSetting() || {}; } catch (e) { return false; }
  return String(setting.tahun_pelajaran || '').trim() === String(tahun || '').trim()
    && String(setting.semester || '').toLowerCase().trim() === String(semester || '').toLowerCase().trim();
}

/**
 * Saring baris nilai supaya siswa yang sudah "Keluarkan" dari roster
 * SISWA (periode AKTIF saja — lihat _samaPeriodeAktif_) tidak ikut
 * tampil. Periode HISTORIS sengaja TIDAK disaring — roster SISWA cuma
 * mencerminkan kondisi SEKARANG, tidak valid utk merekonstruksi siapa
 * aktif di periode lama (sama alasannya dengan komentar di
 * scripts-nilai.html soal roster periode riwayat).
 */
function _saringSiswaAktif_(hasil, kelas, ownerEmail, tahun, semester) {
  if (!_samaPeriodeAktif_(tahun, semester)) return hasil;
  const aktif = _siswaAktifSet_(kelas, ownerEmail);

  // Tempel JK (L/P) ke tiap baris sekalian — NILAI_SISWA sendiri tidak
  // simpan JK, cuma ada di roster SISWA. Dilakukan di sini (bukan baca
  // ulang sheet SISWA di tempat lain) supaya satu kali baca saja dipakai
  // utk filter aktif DAN pelabelan JK.
  hasil.forEach(r => {
    const nis = String(r.nis || '').trim();
    const nama = String(r.nama_siswa || '').trim().toLowerCase();
    r.jk = (nis && aktif.jkByNis[nis]) || (nama && aktif.jkByNama[nama]) || '';
  });

  if (!aktif.nisSet.size && !aktif.namaSet.size) return hasil; // roster kosong/gagal baca — jangan sembunyikan semua
  return hasil.filter(r => {
    const nis  = String(r.nis || r[1] || '').trim();
    const nama = String(r.nama_siswa || r[2] || '').trim().toLowerCase();
    return (nis && aktif.nisSet.has(nis)) || (nama && aktif.namaSet.has(nama));
  });
}

/**
 * Ambil nilai tersimpan untuk kombinasi kelas/mapel/tahun/semester.
 * @returns {Array} array of row objects
 */
function getNilaiSiswa(kelas, mapel, tahun, semester) {
  const auth = authAdmin_();
  const sh = sheetNilai_();
  const rows = sh.getDataRange().getValues();
  const h = rows[0];
  const idx = (n) => h.indexOf(n);

  const hasil = rows.slice(1)
    .filter(r => {
      const ownerOk = String(r[idx('owner_email')]).toLowerCase().trim() === auth.email;
      return ownerOk
        && String(r[idx('kelas')]).trim()    === String(kelas).trim()
        && String(r[idx('mapel')]).trim()    === String(mapel).trim()
        && String(r[idx('tahun')]).trim()    === String(tahun).trim()
        && String(r[idx('semester')]).trim() === String(semester).trim();
    })
    .map(r => ({
      nis           : r[idx('nis')],
      nama_siswa    : r[idx('nama_siswa')],
      uh1           : r[idx('uh1')],
      uh2           : r[idx('uh2')],
      uh3           : r[idx('uh3')],
      tgs1          : r[idx('tgs1')],
      tgs2          : r[idx('tgs2')],
      tgs3          : r[idx('tgs3')],
      tgsk1         : r[idx('tgsk1')],
      tgsk2         : r[idx('tgsk2')],
      tgsk3         : r[idx('tgsk3')],
      pts           : r[idx('pts')],
      pas           : r[idx('pas')],
      pat           : r[idx('pat')],
      rata_uh       : r[idx('rata_uh')],
      rata_tugas    : r[idx('rata_tugas')],
      nilai_fix     : r[idx('nilai_fix')],
      nilai_asli    : r[idx('nilai_asli')],
      nilai_katrol  : r[idx('nilai_katrol')],
      nilai_remedial: r[idx('nilai_remedial')],
      nilai_akhir   : r[idx('nilai_akhir')],
      rapor_tetap   : idx('rapor_tetap') >= 0 ? r[idx('rapor_tetap')] : ''
    }));

  return _saringSiswaAktif_(hasil, kelas, auth.email, tahun, semester);
}

/**
 * Ambil data nilai + versi dataset untuk proteksi konflik edit.
 */
function getNilaiBundle(kelas, mapel, tahun, semester) {
  const auth = authAdmin_();
  const sh   = sheetNilai_();
  let catatan = {};
  try { catatan = _bacaCatatanNilai_(kelas, mapel, tahun, semester, auth.email); }
  catch (e) { console.warn('[CATATAN_NILAI] gagal baca: ' + (e && e.message)); }
  let raporLalu = {};
  try { raporLalu = _raporLaluMap_(sh.getDataRange().getValues(), mapel, tahun, semester, auth.email); }
  catch (e) { console.warn('[RAPOR_LALU] gagal baca: ' + (e && e.message)); }
  return {
    rows   : getNilaiSiswa(kelas, mapel, tahun, semester),
    version: getNilaiDataVersion_(kelas, mapel, tahun, semester, auth.email, sh),
    catatan: catatan,
    rapor_lalu: raporLalu
  };
}

/**
 * Rekap Nilai Rapor (nilai_akhir = rapor setelah katrol) per semester untuk
 * semua siswa yang pernah diampu guru ini — termasuk rapor hasil impor
 * (kelas tersimpan "7 (kini 8A)"). Siswa dikelompokkan per NIS + mapel;
 * kelas_kini = kelas pada periode terbaru (bagian "kini ..." untuk impor).
 * @returns {{periode: Array<{key,tahun,semester}>, siswa: Array}}
 */
function getRekapRaporSemester() {
  const auth = authAdmin_();
  const data = sheetNilai_().getDataRange().getValues();
  const out = { periode: [], siswa: [] };
  if (data.length < 2) return out;
  const h = data[0].map(x => String(x || '').toLowerCase().trim());
  const ix = n => h.indexOf(n);
  const per = {}, sis = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[ix('owner_email')]).toLowerCase().trim() !== auth.email) continue;
    const v = r[ix('nilai_akhir')];
    if (!_isiNilai_(v)) continue;
    const tKey = _tahunKey_(r[ix('tahun')]);
    const sem = normalizeSemesterServer_(r[ix('semester')]);
    if (!tKey || (sem !== 'Ganjil' && sem !== 'Genap')) continue;
    const pKey = tKey + '|' + sem;
    if (!per[pKey]) per[pKey] = { key: pKey, tahun: tKey.replace('-', '/'), semester: sem };
    const kelasRaw = String(r[ix('kelas')] || '').trim();
    const m = kelasRaw.match(/^(.+?)\s*\(\s*kini\s+([^)]+)\)\s*$/i);
    const kelasSaat = m ? m[1].trim() : kelasRaw;
    const kelasKini = m ? m[2].trim() : kelasRaw;
    const nis = String(r[ix('nis')] || '').trim();
    const nama = String(r[ix('nama_siswa')] || '').trim();
    const mapel = String(r[ix('mapel')] || '').trim();
    const key = mapel + '|' + (nis || nama.toLowerCase());
    const s = sis[key] || (sis[key] = { nis, nama, mapel, kelas_kini: kelasKini, _last: '', nilai: {}, kelas: {} });
    s.nilai[pKey] = Number(v);
    s.kelas[pKey] = kelasSaat;
    if (pKey >= s._last) { s._last = pKey; s.kelas_kini = kelasKini; if (nama) s.nama = nama; }
  }
  out.periode = Object.keys(per).sort().map(k => per[k]);
  out.siswa = Object.keys(sis).map(k => { const s = sis[k]; delete s._last; return s; })
    .sort((a, b) => a.kelas_kini.localeCompare(b.kelas_kini) || a.nama.localeCompare(b.nama));
  return out;
}

/* ==================== CATATAN KOMPONEN NILAI ====================
 * Guru bisa memberi catatan singkat per kolom komponen (mis. TGS1 =
 * "Membuat flowchart menanak nasi") supaya ingat tugas inti apa yang
 * diberikan. Lingkup: per kelas + mapel + tahun + semester + guru.
 * Untuk Tugas Kelompok (tgsk1-3), adanya baris di sheet ini juga berarti
 * "kolom TK ini sudah ditambahkan guru" — kolom tetap tampil walau nilainya
 * belum diisi. Catatan hanya tampil di Input Nilai (tidak ikut dicetak).
 * ================================================================ */
const KOMPONEN_CATATAN_NILAI_ = ['tgs1','tgs2','tgs3','tgsk1','tgsk2','tgsk3','uh1','uh2','uh3'];

function sheetCatatanNilai_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('CATATAN_NILAI');
  if (!sh) {
    sh = ss.insertSheet('CATATAN_NILAI');
    sh.appendRow(['kelas', 'mapel', 'tahun', 'semester', 'komponen', 'catatan', 'owner_email', 'updated_at']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function _cocokCatatanNilai_(r, kelas, mapel, tahun, semester, email) {
  return String(r[0]).trim() === String(kelas).trim()
    && String(r[1]).trim() === String(mapel).trim()
    && String(r[2]).trim() === String(tahun).trim()
    && String(r[3]).trim() === String(semester).trim()
    && String(r[6]).toLowerCase().trim() === email;
}

/** @returns {Object} { komponen: catatan } — kunci ada = kolom sudah ditambahkan */
function _bacaCatatanNilai_(kelas, mapel, tahun, semester, email) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName('CATATAN_NILAI');
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach(r => {
    if (!_cocokCatatanNilai_(r, kelas, mapel, tahun, semester, email)) return;
    const k = String(r[4]).toLowerCase().trim();
    if (KOMPONEN_CATATAN_NILAI_.indexOf(k) !== -1) out[k] = String(r[5] || '');
  });
  return out;
}

function getCatatanNilai(kelas, mapel, tahun, semester) {
  const auth = authAdmin_();
  return _bacaCatatanNilai_(kelas, mapel, tahun, semester, auth.email);
}

/**
 * Simpan / hapus catatan satu komponen.
 * obj = { kelas, mapel, tahun, semester, komponen, catatan, hapus }
 * hapus:true → baris catatan dihapus (untuk TK: kolomnya ikut disembunyikan).
 * Baris dicari ulang di dalam lock & dicocokkan isinya sebelum diubah/dihapus.
 */
function simpanCatatanNilai(obj) {
  const auth = authAdmin_();
  obj = obj || {};
  const komponen = String(obj.komponen || '').toLowerCase().trim();
  if (KOMPONEN_CATATAN_NILAI_.indexOf(komponen) === -1) throw new Error('Komponen tidak dikenal: ' + komponen);
  if (!obj.kelas || !obj.mapel || !obj.tahun || !obj.semester) throw new Error('Kelas/mapel/periode belum lengkap');
  const catatan = String(obj.catatan || '').trim().slice(0, 300);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetCatatanNilai_();
    const last = sh.getLastRow();
    const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 8).getValues() : [];
    const cocok = [];
    rows.forEach((r, i) => {
      if (_cocokCatatanNilai_(r, obj.kelas, obj.mapel, obj.tahun, obj.semester, auth.email)
        && String(r[4]).toLowerCase().trim() === komponen) cocok.push(i + 2);
    });

    if (obj.hapus) {
      for (let j = cocok.length - 1; j >= 0; j--) sh.deleteRow(cocok[j]);
    } else if (cocok.length) {
      sh.getRange(cocok[0], 6, 1, 3).setValues([[catatan, auth.email, new Date()]]);
      for (let j = cocok.length - 1; j >= 1; j--) sh.deleteRow(cocok[j]);  // bersihkan dobel
    } else {
      sh.appendRow([obj.kelas, obj.mapel, obj.tahun, obj.semester, komponen, catatan, auth.email, new Date()]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return _bacaCatatanNilai_(obj.kelas, obj.mapel, obj.tahun, obj.semester, auth.email);
}

/**
 * exportNilaiKeGoogleSheet(payload)
 * Alternatif untuk export Excel client-side (lihat exportNilaiExcelUI di
 * scripts-nilai.html) — dipakai saat unduhan file diblokir browser/
 * perangkat (mis. Chromebook sekolah dengan kebijakan unduhan dibatasi,
 * keluhan guru: "export Excel tidak berhasil, tidak ada tanda-tanda apa
 * pun"). Dibuat SATU spreadsheet Google Sheets baru langsung di Drive
 * guru lewat SpreadsheetApp.create() — proses ini TIDAK melalui mekanisme
 * unduhan file browser sama sekali (beda dengan XLSX.writeFile yang
 * memicu unduhan blob), jadi tidak bisa diblokir kebijakan unduhan.
 * Guru cukup buka link hasilnya seperti membuka Google Sheets biasa.
 * meta/colHdr/dataRows sudah dibangun di client (_buildNilaiExportTable_)
 * supaya rumus katrol & isi tabel SELALU identik dengan jalur Excel —
 * fungsi ini cuma menulis apa adanya ke sheet baru, tidak menghitung ulang.
 */
function exportNilaiKeGoogleSheet(payload) {
  const auth = authAdmin_();
  payload = payload || {};
  const meta     = Array.isArray(payload.meta) ? payload.meta : [];
  const colHdr   = Array.isArray(payload.colHdr) ? payload.colHdr : [];
  const dataRows = Array.isArray(payload.dataRows) ? payload.dataRows : [];
  if (!colHdr.length || !dataRows.length) throw new Error('Tidak ada data nilai untuk diekspor.');

  const kelas = String(payload.kelas || 'Nilai').trim();
  const judul = String(payload.judul || 'Daftar Nilai').trim();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');

  const ss = SpreadsheetApp.create(judul + ' - ' + kelas + ' - ' + stamp);
  const sh = ss.getSheets()[0];
  const sheetName = kelas.replace(/[\\\/*?:[\]]/g, '').slice(0, 99);
  sh.setName(sheetName || 'Nilai');

  const numCols = colHdr.length;
  const allRows = meta
    .map(r => { const row = r.slice(); while (row.length < numCols) row.push(''); return row; })
    .concat([colHdr], dataRows);
  sh.getRange(1, 1, allRows.length, numCols).setValues(allRows);

  const headerRow = meta.length + 1;
  sh.getRange(headerRow, 1, 1, numCols).setFontWeight('bold').setBackground('#dde0f0');
  sh.setFrozenRows(headerRow);
  try { sh.autoResizeColumns(1, numCols); } catch (e) {}

  // PENTING: SpreadsheetApp.create() di deployment ini berjalan sebagai
  // SCRIPT OWNER (SuperAdmin, "Execute as: Me" — lihat catatan panjang di
  // DriveConnect.js soal masalah yang sama persis untuk auto-provisioning
  // spreadsheet guru), BUKAN sebagai guru yang sedang memakai fitur ini —
  // jadi file baru ini otomatis dimiliki SuperAdmin, guru TIDAK PUNYA akses
  // sama sekali kalau tidak diberi eksplisit di sini. addEditor dicoba dulu
  // (akses presisi, cuma guru ybs), fallback ke link-sharing satu domain
  // kalau addEditor gagal (sama pola fallback dengan upload Kop Sekolah di
  // SuperAdmin.js) — supaya guru TETAP bisa buka linknya walau salah satu
  // cara berbagi diblokir kebijakan Workspace sekolah.
  const file = DriveApp.getFileById(ss.getId());
  try {
    file.addEditor(auth.email);
  } catch (shareErr) {
    try {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.EDIT);
    } catch (shareErr2) {
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT); } catch (shareErr3) {}
    }
  }

  // Pindahkan ke folder export guru kalau memungkinkan (konsisten dengan
  // folder backup/export lain, lihat getUserResourceFolder_) — cuma
  // best-effort, file TETAP bisa dibuka guru dari link lewat sharing di
  // atas apa pun hasilnya di sini.
  try {
    const folder = getUserResourceFolder_(auth.email, 'export_folder', 'EXPORT_NILAI');
    file.moveTo(folder);
  } catch (e) {}

  logAudit('EXPORT_NILAI_GSHEET', auth.email, kelas + ' | ' + (payload.mapel || '') + ' | ' + judul);
  return { url: ss.getUrl(), name: ss.getName() };
}

/**
 * Simpan seluruh nilai siswa (upsert per kelas/mapel/tahun/semester).
 * Menghapus data lama terlebih dahulu, kemudian tulis ulang.
 * @param {object} payload  { kelas, mapel, tahun, semester, setting:{...}, rows:[...] }
 */
function simpanNilaiSiswa(payload) {
  const auth  = authAdmin_();
  const sh    = sheetNilai_();
  const setting   = payload.setting   || {};
  const minTarget = Number(setting.nilai_min_target ?? 60);
  const maxTarget = Number(setting.nilai_max_target ?? 95);
  const semester  = String(payload.semester || '');

  // 0. Cek konflik edit paralel (optimistic locking)
  const currentVersion = getNilaiDataVersion_(payload.kelas, payload.mapel, payload.tahun, semester, auth.email, sh);
  const baseVersion    = Number(payload.base_version ?? 0);
  if (baseVersion !== currentVersion) {
    throw new Error('KONFLIK_DATA: Data nilai sudah diubah user lain/perangkat lain. Muat ulang data terbaru sebelum menyimpan.');
  }

  // 1. Validasi nilai (0–100)
  for (const r of payload.rows) {
    const fields = ['uh1','uh2','uh3','tgs1','tgs2','tgs3','tgsk1','tgsk2','tgsk3','pts','pas','pat','nilai_remedial'];
    for (const f of fields) {
      const v = r[f];
      if (v !== null && v !== undefined && v !== '') {
        const n = Number(v);
        if (isNaN(n) || n < 0 || n > 100) {
          throw new Error(`Nilai ${f} untuk siswa "${r.nama_siswa}" tidak valid (${v}). Harus 0–100.`);
        }
      }
    }
  }

  // 2. Hitung nilai turunan per baris
  let rows = payload.rows.map(r => {
    const calc = hitungNilaiRow_({ ...r, semester });
    return { ...r, ...calc };
  });

  // 3. Hitung katrol + nilai_akhir (butuh semua nilai_asli + rapor semester lalu)
  const allRows = sh.getDataRange().getValues();
  const raporLalu = _raporLaluMap_(allRows, payload.mapel, payload.tahun, semester, auth.email);
  // Nilai Rapor yang ditetapkan guru diambil dari sheet (bukan kiriman browser),
  // supaya tidak hilang walau halaman yang terbuka masih versi lama.
  const hTetap = allRows[0], iT = n => hTetap.indexOf(n), tetapMap = {};
  allRows.slice(1).forEach(r => {
    if (String(r[iT('owner_email')]).toLowerCase().trim() !== auth.email) return;
    if (String(r[iT('kelas')]).trim() !== String(payload.kelas).trim() || String(r[iT('mapel')]).trim() !== String(payload.mapel).trim()) return;
    if (String(r[iT('tahun')]).trim() !== String(payload.tahun).trim() || String(r[iT('semester')]).trim() !== semester) return;
    const nis = String(r[iT('nis')] || '').trim();
    if (nis && _isiNilai_(r[iT('rapor_tetap')])) tetapMap[nis] = r[iT('rapor_tetap')];
  });
  rows.forEach(r => { const t = tetapMap[String(r.nis || '').trim()]; r.rapor_tetap = t === undefined ? '' : t; });
  rows = hitungKatrolBatch_(rows, minTarget, maxTarget, raporLalu, semester, payload.kelas);

  // 4. Pisahkan data lama yang bukan milik filter ini
  const hdr     = allRows[0];
  const ci      = (n) => hdr.indexOf(n);

  const keepRows = allRows.slice(1).filter(r => {
    const ownerOk = String(r[ci('owner_email')]).toLowerCase().trim() === auth.email;
    const isTarget = ownerOk
      && String(r[ci('kelas')]).trim()    === String(payload.kelas).trim()
      && String(r[ci('mapel')]).trim()    === String(payload.mapel).trim()
      && String(r[ci('tahun')]).trim()    === String(payload.tahun).trim()
      && String(r[ci('semester')]).trim() === semester;
    return !isTarget;
  });

  // 4b. Nilai Rapor hasil IMPOR (rapor semester lalu tanpa nilai komponen,
  //     lihat imporRaporLaluDariSheet) jangan sampai hilang kalau periode itu
  //     dibuka lalu disimpan lewat Input Nilai: baris yang nilai murninya
  //     tetap kosong mempertahankan nilai_akhir lamanya.
  const raporImpor = {};
  const keepSet = new Set(keepRows);
  allRows.slice(1).forEach(r => {
    if (keepSet.has(r)) return;
    const nis = String(r[ci('nis')] || '').trim();
    if (nis && !_isiNilai_(r[ci('nilai_asli')]) && _isiNilai_(r[ci('nilai_akhir')])) raporImpor[nis] = Number(r[ci('nilai_akhir')]);
  });
  rows.forEach(r => {
    const nis = String(r.nis || '').trim();
    if (!_isiNilai_(r.nilai_asli) && raporImpor[nis] !== undefined) r.nilai_akhir = raporImpor[nis];
  });

  // 5. Bangun baris baru — dipetakan lewat nama kolom header (bukan posisi tetap),
  //    supaya tahan terhadap kolom baru (mis. tgsk1-3) yang ditambahkan di ujung
  //    header pada sheet lama hasil migrasi, bukan di posisi "logis"-nya.
  const ts = Date.now();
  const newRows = rows.map((r, i) => {
    const rec = {
      id            : 'NL_' + ts + '_' + i,
      nis           : r.nis        || '',
      nama_siswa    : r.nama_siswa || '',
      kelas         : payload.kelas,
      mapel         : payload.mapel,
      uh1: num_(r.uh1), uh2: num_(r.uh2), uh3: num_(r.uh3),
      tgs1: num_(r.tgs1), tgs2: num_(r.tgs2), tgs3: num_(r.tgs3),
      tgsk1: num_(r.tgsk1), tgsk2: num_(r.tgsk2), tgsk3: num_(r.tgsk3),
      pts: num_(r.pts), pas: num_(r.pas), pat: num_(r.pat),
      rata_uh       : rnd2_(r.rata_uh),
      rata_tugas    : rnd2_(r.rata_tugas),
      nilai_fix     : rnd2_(r.nilai_fix),
      nilai_asli    : rnd2_(r.nilai_asli),
      nilai_katrol  : rnd2_(r.nilai_katrol),
      nilai_remedial: num_(r.nilai_remedial),
      nilai_akhir   : rnd2_(r.nilai_akhir),
      tahun         : payload.tahun,
      semester      : semester,
      owner_email   : auth.email,
      rapor_tetap   : num_(r.rapor_tetap)
    };
    return hdr.map(colName => rec[colName] !== undefined ? rec[colName] : '');
  });

  // 6. Tulis ulang sheet (clear lama, set semua)
  const numCols = hdr.length;
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    sh.getRange(2, 1, lastRow - 1, numCols).clearContent();
  }

  const allNew = [...keepRows, ...newRows];
  if (allNew.length > 0) {
    const normalized = allNew.map(r => {
      if (r.length >= numCols) return r.slice(0, numCols);
      return [...r, ...Array(numCols - r.length).fill('')];
    });
    sh.getRange(2, 1, normalized.length, numCols).setValues(normalized);
  }

  // 7. Audit trail
  appendAuditNilai_(auth.email, 'SAVE', payload.kelas, payload.mapel, payload.tahun, semester, newRows.length);
  trySyncGuruSummaryAfterMutation_(auth.email, 'SIMPAN_NILAI');
  _nilaiOwnerIndexClear_(auth.email);

  return { success: true, jumlah: newRows.length, version: ts };
}

/**
 * Ambil tingkat (jenjang) dari nama kelas, mis. "7B" -> "7", "XI IPA 1" -> "XI".
 * Dipakai untuk menebak KKM default per jenjang saat belum ada setting tersimpan.
 */
function _extractTingkatNilai_(kelasName) {
  const s = String(kelasName || '').trim();
  if (!s) return '';
  const mNum = s.match(/^(\d+)/);
  if (mNum) return mNum[1];
  const mRoman = s.match(/^([IVX]+)\b/i);
  if (mRoman) return mRoman[1].toUpperCase();
  return s;
}

/** KKM default per jenjang (SMP), dipakai kalau guru belum pernah simpan setting nilai. */
const KKM_DEFAULT_PER_TINGKAT_ = { '7': 76, '8': 77, '9': 78 };

/**
 * Ambil pengaturan nilai (KKM + target katrol) untuk filter tertentu.
 * Kalau belum pernah disimpan, KKM & batas bawah katrol ditebak otomatis
 * dari jenjang kelas (7/8/9) supaya guru tidak perlu isi manual tiap kelas.
 */
function getSettingNilai(kelas, mapel, tahun, semester) {
  const auth = authAdmin_();
  const sh   = sheetSettingNilai_();
  const rows = sh.getDataRange().getValues();
  const h    = rows[0];
  const idx  = (n) => h.indexOf(n);

  const found = rows.slice(1).find(r =>
    String(r[idx('kelas')]).trim()    === String(kelas).trim()
    && String(r[idx('mapel')]).trim()    === String(mapel).trim()
    && String(r[idx('tahun')]).trim()    === String(tahun).trim()
    && String(r[idx('semester')]).trim() === String(semester).trim()
    && String(r[idx('owner_email')]).toLowerCase().trim() === auth.email
  );

  if (!found) {
    const tingkat    = _extractTingkatNilai_(kelas);
    const kkmDefault = KKM_DEFAULT_PER_TINGKAT_[tingkat] || 70;
    return { nilai_min_target: kkmDefault, nilai_max_target: 95, kkm: kkmDefault };
  }

  return {
    nilai_min_target: num_(found[idx('nilai_min_target')]) || 60,
    nilai_max_target: num_(found[idx('nilai_max_target')]) || 95,
    kkm             : num_(found[idx('kkm')]) || 70
  };
}

/**
 * PREDIKAT_BANDS_NILAI_
 * Rubrik predikat A-D tetap (bukan berdasarkan KKM per mapel) — dipakai
 * KPI "Ketuntasan Kelas" di Dashboard untuk mengelompokkan nilai EFEKTIF
 * (Nilai Akhir setelah Katrol/Remedial kalau sudah dihitung, fallback ke
 * Nilai Murni/nilai_asli kalau guru belum sempat Hitung Ulang) tiap siswa
 * ke kategori pencapaian + saran tindak lanjut baku, terpisah dari status
 * Tuntas/Belum Tuntas berbasis KKM yang sudah ada di fitur lain (Riwayat
 * Nilai/Rekap Sekolah).
 * Rentang & teks sesuai KKTP Fase D (SMP kelas 7-9) — selaras dengan
 * KKTP_BANDS_D_ di Kepsek.js dan legend di layout.html.
 */
const PREDIKAT_BANDS_NILAI_ = [
  { min: 86, max: 100, kode: 'A', status: 'Sudah Mencapai Ketuntasan',
    tindak: 'Diberikan pengayaan (misal: analisis data tingkat lanjut atau rumus logika kompleks).' },
  { min: 66, max: 85, kode: 'B', status: 'Sudah Mencapai Ketuntasan',
    tindak: 'Tidak perlu remedial, dapat melanjutkan ke materi berikutnya.' },
  { min: 41, max: 65, kode: 'C', status: 'Belum Mencapai Ketuntasan',
    tindak: 'Remedial pada bagian tertentu (misal: hanya pada teknik visualisasi grafik saja).' },
  { min: 0, max: 40, kode: 'D', status: 'Belum Mencapai Ketuntasan',
    tindak: 'Remedial di seluruh bagian (pemahaman rumus dasar dan pembuatan grafik).' }
];

function _predikatDariNilaiEfektif_(n) {
  // Array terurut DESCENDING (86,66,41,0) — ambil band PERTAMA yang
  // min-nya sudah terlampaui. Sengaja TIDAK cek "n <= b.max": nilai hasil
  // rata-rata bisa desimal (mis. 85.67), dan threshold integer (65/66,
  // 85/86) bikin celah — 85.67 gagal max:85 (B) MAUPUN min:86 (A), lalu
  // jatuh ke fallback D walau seharusnya A. Ini bug yang bikin nilai 86
  // sempat salah tampil predikat D di Ketuntasan Kelas/remedial.
  for (let i = 0; i < PREDIKAT_BANDS_NILAI_.length; i++) {
    const b = PREDIKAT_BANDS_NILAI_[i];
    if (n >= b.min) return b;
  }
  return PREDIKAT_BANDS_NILAI_[PREDIKAT_BANDS_NILAI_.length - 1];
}

/**
 * getKetuntasanPredikatKelas()
 * KPI "Ketuntasan Kelas" untuk Dashboard — kelompokkan nilai EFEKTIF tiap
 * siswa (Nilai Akhir setelah Katrol/Remedial kalau sudah ada, fallback ke
 * Nilai Murni kalau belum) per (kelas, mapel) periode aktif guru ke
 * predikat A/B/C/D (lihat PREDIKAT_BANDS_NILAI_), plus daftar nama siswa
 * berpredikat C/D (perlu tindak lanjut) diurutkan dari nilai terendah
 * supaya yang paling butuh perhatian tampil duluan.
 */
// Label komponen dipakai utk rincian "komponen rendah" per siswa C/D —
// sama pengelompokan dgn KOMPONEN_LABEL di getSiswaPotensiBelumAdaNilai()
// (Tugas Mandiri = rata tgs1-3, Tugas Kelompok = rata tgsk1-3) supaya
// konsisten istilah di seluruh Dashboard.
function _komponenLabelKetuntasan_(isGenap) {
  return { uh1: 'UH1', uh2: 'UH2', uh3: 'UH3', tgsM: 'Tugas Mandiri', tgsK: 'Tugas Kelompok', pts: 'PTS', uas: isGenap ? 'ASAT' : 'ASAS' };
}

function getKetuntasanPredikatKelas() {
  const auth    = getAuth();
  const setting = getSetting();
  const tahunAktif    = setting.tahun_pelajaran || '';
  const semesterAktif = setting.semester || '';
  let tahun    = tahunAktif;
  let semester = semesterAktif;

  const sh = sheetNilai_();
  const rows = sh.getDataRange().getValues();
  const emptyResult_ = () => ({ list: [], periode: { tahun: tahunAktif, semester: semesterAktif }, periodeAktif: { tahun: tahunAktif, semester: semesterAktif }, pakaiFallbackPeriode: false });
  if (rows.length < 2) return emptyResult_();
  const h = rows[0];
  const idx = (n) => h.indexOf(n);

  // Nilai Murni dipakai di SELURUH fungsi ini (deteksi periode maupun
  // pengelompokan utama) dihitung ULANG dari komponen mentah, bukan
  // dipercaya dari kolom nilai_asli tersimpan — kolom itu bisa basi kalau
  // baris terakhir disimpan SEBELUM formula direnormalisasi, dan baris
  // itu belum pernah disentuh ulang sejak itu. Satu sumber kebenaran
  // dipakai di dua fase ini supaya tidak ada ketidakcocokan (mis. deteksi
  // bilang periode aktif "kosong" padahal pengelompokan utama sebenarnya
  // bisa menghitungnya).
  const hitungAsliRow_ = (r, sem) => hitungNilaiRow_({
    uh1: r[idx('uh1')], uh2: r[idx('uh2')], uh3: r[idx('uh3')],
    tgs1: r[idx('tgs1')], tgs2: r[idx('tgs2')], tgs3: r[idx('tgs3')],
    tgsk1: r[idx('tgsk1')], tgsk2: r[idx('tgsk2')], tgsk3: r[idx('tgsk3')],
    pts: r[idx('pts')], pas: r[idx('pas')], pat: r[idx('pat')],
    semester: sem
  }).nilai_asli;

  const ownerRowsCount_ = (t, s) => rows.slice(1).filter(r =>
    String(r[idx('owner_email')]).toLowerCase().trim() === auth.email &&
    String(r[idx('tahun')]).trim() === String(t).trim() &&
    String(r[idx('semester')]).trim().toLowerCase() === String(s).trim().toLowerCase() &&
    hitungAsliRow_(r, s) !== null
  ).length;

  // "Periode aktif" (Pengaturan Umum) kadang belum diperbarui guru saat
  // ganti tahun ajaran/semester, padahal nilai sudah disimpan di periode
  // yang BARU dipilih langsung di Input Nilai/Riwayat Nilai (keduanya
  // punya dropdown tahun/semester sendiri, tidak terikat Pengaturan
  // Umum) — akibatnya KPI ini selalu kosong meski nilai sudah ada.
  // Kalau periode aktif tidak punya baris yang bisa dihitung sama sekali,
  // jangan tampilkan kosong — fallback ke periode (tahun+semester) yang
  // PALING BANYAK punya baris terhitung milik guru ini, supaya KPI tetap
  // berguna walau Pengaturan Umum belum disinkronkan manual.
  if (!tahun || !semester || !ownerRowsCount_(tahun, semester)) {
    const counts = {};
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[idx('owner_email')]).toLowerCase().trim() !== auth.email) continue;
      const semRow = String(r[idx('semester')] || '').trim();
      if (hitungAsliRow_(r, semRow) === null) continue;
      const key = String(r[idx('tahun')] || '').trim() + '||' + semRow;
      counts[key] = (counts[key] || 0) + 1;
    }
    const best = Object.keys(counts).sort((a, b) => counts[b] - counts[a])[0];
    if (best) {
      const parts = best.split('||');
      tahun = parts[0];
      semester = parts[1];
    }
  }
  if (!tahun || !semester) return emptyResult_();

  const isGenap = String(semester).toLowerCase().indexOf('genap') > -1;
  const KOMPONEN_LABEL = _komponenLabelKetuntasan_(isGenap);
  const compKeys = Object.keys(KOMPONEN_LABEL);

  const num_ = (v) => (v !== '' && v !== null && v !== undefined && !isNaN(Number(v))) ? Number(v) : null;
  const avgRaw_ = (vals) => {
    const nums = vals.filter(v => v !== null);
    return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
  };

  // Siswa yang sudah "Keluarkan" (Kelola Siswa, tab Setting) dari roster
  // SISWA jangan ikut tampil di KPI ini — tapi HANYA kalau tahun/semester
  // yang dipakai di sini memang periode aktif sekarang (bukan hasil
  // fallback ke periode lama, lihat blok di atas) — roster SISWA cuma
  // valid utk kondisi SEKARANG, bukan periode historis.
  const periodeIniAktif = _samaPeriodeAktif_(tahun, semester);
  const aktifCache = {};
  const getAktifSet_ = (kls) => {
    if (!aktifCache[kls]) aktifCache[kls] = _siswaAktifSet_(kls, auth.email);
    return aktifCache[kls];
  };

  const groups = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[idx('owner_email')]).toLowerCase().trim() !== auth.email) continue;
    if (String(r[idx('tahun')]).trim() !== String(tahun).trim()) continue;
    if (String(r[idx('semester')]).trim().toLowerCase() !== String(semester).trim().toLowerCase()) continue;

    const kelas = String(r[idx('kelas')] || '').trim();
    const mapel = String(r[idx('mapel')] || '').trim();
    const nama  = String(r[idx('nama_siswa')] || '').trim();
    if (!kelas) continue;

    if (periodeIniAktif) {
      const aktif = getAktifSet_(kelas);
      if (aktif.nisSet.size || aktif.namaSet.size) {
        const nis = String(r[idx('nis')] || '').trim();
        const masihAktif = (nis && aktif.nisSet.has(nis)) || (nama && aktif.namaSet.has(nama.toLowerCase()));
        if (!masihAktif) continue;
      }
    }

    // Nilai Murni dihitung ULANG dari komponen mentah (bukan dipercaya dari
    // kolom nilai_asli tersimpan) — kolom tersimpan bisa basi kalau baris
    // itu terakhir disimpan SEBELUM formula direnormalisasi (lihat
    // hitungNilaiRow_), dan guru belum sempat menyentuh ulang baris itu
    // (Simpan Nilai tanpa edit apa pun tetap menulis ulang via
    // hitungNilaiRow_ sebenarnya — tapi menghitung ulang di sini membuat
    // KPI ini SELALU benar terlepas dari riwayat simpan, tanpa guru perlu
    // tahu kapan harus simpan ulang).
    const calc = hitungNilaiRow_({
      uh1: r[idx('uh1')], uh2: r[idx('uh2')], uh3: r[idx('uh3')],
      tgs1: r[idx('tgs1')], tgs2: r[idx('tgs2')], tgs3: r[idx('tgs3')],
      tgsk1: r[idx('tgsk1')], tgsk2: r[idx('tgsk2')], tgsk3: r[idx('tgsk3')],
      pts: r[idx('pts')], pas: r[idx('pas')], pat: r[idx('pat')],
      semester: semester
    });
    if (calc.nilai_asli === null) continue;
    const nilai = calc.nilai_asli;

    const rataHarianRaw = r[idx('rata_uh')];
    const rataHarian = (rataHarianRaw !== '' && rataHarianRaw !== null && rataHarianRaw !== undefined && !isNaN(Number(rataHarianRaw)))
      ? Number(rataHarianRaw) : calc.rata_uh;
    const nilaiAkhirRaw = r[idx('nilai_akhir')];
    const nilaiAkhir = (nilaiAkhirRaw !== '' && nilaiAkhirRaw !== null && nilaiAkhirRaw !== undefined && !isNaN(Number(nilaiAkhirRaw)))
      ? Number(nilaiAkhirRaw) : null;

    // Nilai per komponen (dari skala 0-100 mentah, bukan hasil rumus
    // Katrol) — dipakai utk bandingkan siswa C/D vs rata-rata kelas per
    // komponen, supaya guru tahu PERSISNYA bagian mana yang lemah.
    const komponen = {
      uh1: num_(r[idx('uh1')]), uh2: num_(r[idx('uh2')]), uh3: num_(r[idx('uh3')]),
      tgsM: avgRaw_([num_(r[idx('tgs1')]), num_(r[idx('tgs2')]), num_(r[idx('tgs3')])]),
      tgsK: avgRaw_([num_(r[idx('tgsk1')]), num_(r[idx('tgsk2')]), num_(r[idx('tgsk3')])]),
      pts: num_(r[idx('pts')]),
      uas: num_(r[idx(isGenap ? 'pat' : 'pas')])
    };

    const key = kelas + '||' + mapel;
    if (!groups[key]) groups[key] = { kelas, mapel, siswa: [] };
    // efektif = Nilai Murni — predikat A-D/KKTP/daftar remedial di KPI ini
    // SENGAJA berbasis Nilai Murni (bukan Nilai Akhir/Katrol), sesuai
    // permintaan eksplisit: "berdasarkan nilai murni/mentah".
    groups[key].siswa.push({ nama, nilai, rataHarian, nilaiAkhir, efektif: nilai, komponen });
  }

  const avg_ = (vals) => vals.length ? Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 100) / 100 : null;
  const pakaiFallbackPeriode = (tahun !== tahunAktif) || (String(semester).toLowerCase() !== String(semesterAktif).toLowerCase());

  const keys = Object.keys(groups).sort();
  const list = keys.map((key) => {
    const g = groups[key];
    const counts = { A: 0, B: 0, C: 0, D: 0 };

    // Rata-rata kelas per komponen (dari SEMUA siswa, bukan cuma yang
    // C/D) — acuan pembanding "rendah" nggak masuk akal kalau cuma
    // dihitung dari siswa yang sudah pasti lemah.
    const komponenAvgKelas = {};
    compKeys.forEach(k => { komponenAvgKelas[k] = avgRaw_(g.siswa.map(s => s.komponen[k])); });

    const perluTindakLanjut = [];
    g.siswa.forEach((s) => {
      const band = _predikatDariNilaiEfektif_(s.efektif);
      counts[band.kode]++;
      if (band.kode === 'C' || band.kode === 'D') {
        const komponenRendah = compKeys
          .filter(k => s.komponen[k] !== null && komponenAvgKelas[k] !== null && s.komponen[k] < komponenAvgKelas[k])
          .map(k => ({ label: KOMPONEN_LABEL[k], nilai: Math.round(s.komponen[k] * 100) / 100 }));
        perluTindakLanjut.push({ nama: s.nama, nilai: s.efektif, predikat: band.kode, komponenRendah });
      }
    });
    perluTindakLanjut.sort((a, b) => a.nilai - b.nilai);

    const total  = g.siswa.length;
    const tuntas = counts.A + counts.B;

    const rataHarianKelas = avg_(g.siswa.map(s => s.rataHarian).filter(v => v !== null));
    const nilaiAkhirList  = g.siswa.map(s => s.nilaiAkhir).filter(v => v !== null);
    const adaNilaiAkhir   = nilaiAkhirList.length > 0;
    const nilaiMurniList  = g.siswa.map(s => s.nilai);
    const rataTotalKelas  = avg_(nilaiMurniList);

    return {
      kelas: g.kelas,
      mapel: g.mapel,
      total,
      counts,
      persenTuntas: total ? Math.round((tuntas / total) * 100) : 0,
      perluTindakLanjut,
      rataHarian  : rataHarianKelas,
      // Nilai Akhir kelas kalau sudah ada siswa yang di-Katrol/disimpan
      // ulang (lihat nilaiHitungKatrolBatch_UI di scripts-nilai.html);
      // kalau belum ada SAMA SEKALI, fallback ke Rata-rata Total (nilai
      // murni) supaya kolom tidak kosong sebelum guru sempat Hitung Ulang.
      nilaiAkhir      : adaNilaiAkhir ? avg_(nilaiAkhirList) : null,
      rataTotal       : rataTotalKelas,
      pakaiNilaiAkhir : adaNilaiAkhir,
      // Nilai Murni tertinggi/terendah di kelas ini — dasar permintaan
      // eksplisit "nilai terendah, nilai tertinggi" di kartu Ketuntasan Kelas.
      nilaiMurniMax   : Math.round(Math.max(...nilaiMurniList) * 100) / 100,
      nilaiMurniMin   : Math.round(Math.min(...nilaiMurniList) * 100) / 100
    };
  });

  return {
    list: list,
    periode: { tahun: tahun, semester: semester },
    periodeAktif: { tahun: tahunAktif, semester: semesterAktif },
    pakaiFallbackPeriode: pakaiFallbackPeriode
  };
}

/**
 * getSiswaPotensiBelumAdaNilai()
 * KPI Dashboard — deteksi dini siswa yang "berpotensi belum ada nilai" di
 * BEBERAPA komponen sekaligus (Tugas Mandiri/Kelompok, UH1-3, PTS,
 * ASAS/ASAT), dibandingkan RELATIF terhadap teman sekelasnya (sama seperti
 * tanda ⚠️ di Riwayat Nilai) — bukan absolut, supaya komponen yang memang
 * belum diisi SIAPA PUN di kelas itu (guru belum sempat input) tidak ikut
 * menandai siswa seolah dia yang bermasalah. Siswa ditandai kalau MINIMAL
 * 2 komponen kosong padahal komponen itu sudah diisi untuk siswa lain di
 * kelas+mapel yang sama — sinyal dini "berpotensi belum ada nilai/kurang
 * aktif", BUKAN vonis pasti (guru yang menentukan tindak lanjutnya).
 */
function getSiswaPotensiBelumAdaNilai() {
  const auth    = getAuth();
  const setting = getSetting();
  const tahun   = setting.tahun_pelajaran || '';
  const semester= setting.semester || '';
  if (!tahun || !semester) return [];
  const isGenap = normalizeSemesterServer_(semester) === 'Genap';

  const kosong_ = (v) => v === '' || v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
  const avgOrKosong_ = (vals) => {
    const nums = vals.filter(v => !kosong_(v)).map(Number).filter(n => !isNaN(n));
    return nums.length ? (nums.reduce((a, b) => a + b, 0) / nums.length) : '';
  };

  const sh = sheetNilai_();
  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return [];
  const h = rows[0];
  const idx = (n) => h.indexOf(n);

  const KOMPONEN_LABEL = {
    tgsM: 'Tugas Mandiri', tgsK: 'Tugas Kelompok',
    uh1: 'UH1', uh2: 'UH2', uh3: 'UH3',
    pts: 'PTS', uas: isGenap ? 'ASAT' : 'ASAS'
  };
  const compKeys = Object.keys(KOMPONEN_LABEL);

  // Periode di fungsi ini SELALU periode aktif (tidak ada fallback ke
  // periode lain seperti getKetuntasanPredikatKelas) — jadi siswa yang
  // sudah "Keluarkan" dari roster SISWA (Kelola Siswa, tab Setting) bisa
  // langsung disaring tanpa syarat tambahan.
  const aktifCache = {};
  const getAktifSet_ = (kls) => {
    if (!aktifCache[kls]) aktifCache[kls] = _siswaAktifSet_(kls, auth.email);
    return aktifCache[kls];
  };

  const groups = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[idx('owner_email')]).toLowerCase().trim() !== auth.email) continue;
    if (String(r[idx('tahun')]).trim() !== String(tahun).trim()) continue;
    if (String(r[idx('semester')]).trim().toLowerCase() !== String(semester).trim().toLowerCase()) continue;

    const kelas = String(r[idx('kelas')] || '').trim();
    const mapel = String(r[idx('mapel')] || '').trim();
    if (!kelas) continue;

    const namaSiswa = String(r[idx('nama_siswa')] || '').trim();
    const nisSiswa  = String(r[idx('nis')] || '').trim();
    const aktif = getAktifSet_(kelas);
    if (aktif.nisSet.size || aktif.namaSet.size) {
      const masihAktif = (nisSiswa && aktif.nisSet.has(nisSiswa)) || (namaSiswa && aktif.namaSet.has(namaSiswa.toLowerCase()));
      if (!masihAktif) continue;
    }

    const key = kelas + '||' + mapel;
    if (!groups[key]) groups[key] = { kelas, mapel, siswa: [] };

    groups[key].siswa.push({
      nama: namaSiswa,
      nis:  nisSiswa,
      komponen: {
        tgsM: avgOrKosong_([r[idx('tgs1')], r[idx('tgs2')], r[idx('tgs3')]]),
        tgsK: avgOrKosong_([r[idx('tgsk1')], r[idx('tgsk2')], r[idx('tgsk3')]]),
        uh1: r[idx('uh1')], uh2: r[idx('uh2')], uh3: r[idx('uh3')],
        pts: r[idx('pts')],
        uas: isGenap ? r[idx('pat')] : r[idx('pas')]
      }
    });
  }

  const keys = Object.keys(groups).sort();
  const result = [];
  keys.forEach((key) => {
    const g = groups[key];
    if (g.siswa.length < 2) return; // butuh minimal 2 siswa buat pembanding relatif

    const hasAny = {};
    compKeys.forEach((ck) => {
      hasAny[ck] = g.siswa.some((s) => !kosong_(s.komponen[ck]));
    });

    const flagged = [];
    g.siswa.forEach((s) => {
      const missing = [];
      compKeys.forEach((ck) => {
        if (hasAny[ck] && kosong_(s.komponen[ck])) missing.push(KOMPONEN_LABEL[ck]);
      });
      if (missing.length >= 2) {
        flagged.push({ nama: s.nama, nis: s.nis, jumlahKosong: missing.length, komponenKosong: missing });
      }
    });

    if (flagged.length) {
      flagged.sort((a, b) => b.jumlahKosong - a.jumlahKosong);
      result.push({
        kelas: g.kelas,
        mapel: g.mapel,
        totalSiswa: g.siswa.length,
        siswaBerpotensi: flagged
      });
    }
  });

  return result;
}

/**
 * getDashboardNilaiInsight_(email, tahun, semester)
 * Insight ringkas nilai untuk Dashboard — kelas/mapel dengan rata-rata
 * TERBAIK & TERENDAH (dari nilai_akhir; fallback ke nilai_asli kalau
 * belum sempat di-Katrol/disimpan ulang), plus persentase ketuntasan
 * KKM masing-masing. Dikelompokkan per (kelas, mapel) karena KKM
 * disetel per kombinasi itu, bukan per kelas saja. null kalau belum
 * ada nilai sama sekali untuk periode aktif — supaya insight ini
 * TIDAK ditampilkan sama sekali (bukan tampil dengan angka 0/kosong).
 */
function getDashboardNilaiInsight_(email, tahun, semester) {
  const sh = sheetNilai_();
  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return null;
  const h = rows[0];
  const idx = (n) => h.indexOf(n);

  const groups = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[idx('owner_email')]).toLowerCase().trim() !== email) continue;
    if (String(r[idx('tahun')]).trim() !== String(tahun).trim()) continue;
    if (String(r[idx('semester')]).trim().toLowerCase() !== String(semester).trim().toLowerCase()) continue;

    let nilai = r[idx('nilai_akhir')];
    if (nilai === '' || nilai === null || nilai === undefined) nilai = r[idx('nilai_asli')];
    if (nilai === '' || nilai === null || nilai === undefined || isNaN(Number(nilai))) continue;

    const kelas = String(r[idx('kelas')] || '').trim();
    const mapel = String(r[idx('mapel')] || '').trim();
    if (!kelas) continue;
    const key = kelas + '||' + mapel;
    if (!groups[key]) groups[key] = { kelas, mapel, nilaiList: [] };
    groups[key].nilaiList.push(Number(nilai));
  }

  const keys = Object.keys(groups);
  if (!keys.length) return null;

  const summaries = keys.map(key => {
    const g = groups[key];
    const avg = g.nilaiList.reduce((a, b) => a + b, 0) / g.nilaiList.length;
    let kkm = 70;
    try { kkm = getSettingNilai(g.kelas, g.mapel, tahun, semester).kkm || 70; } catch (e) {}
    const tuntas = g.nilaiList.filter(n => n >= kkm).length;
    return {
      kelas: g.kelas, mapel: g.mapel,
      jumlahSiswa: g.nilaiList.length,
      rata2: Math.round(avg * 100) / 100,
      kkm: kkm,
      persenTuntas: Math.round((tuntas / g.nilaiList.length) * 100)
    };
  });

  summaries.sort((a, b) => b.rata2 - a.rata2);

  return {
    terbaik: summaries[0],
    terendah: summaries[summaries.length - 1],
    jumlahKelasMapel: summaries.length
  };
}

/**
 * Simpan pengaturan nilai (upsert).
 */
function simpanSettingNilai(obj) {
  const auth = authAdmin_();
  const sh   = sheetSettingNilai_();
  const rows = sh.getDataRange().getValues();
  const h    = rows[0];
  const idx  = (n) => h.indexOf(n);

  // Hapus existing (bottom-to-top)
  for (let i = rows.length - 1; i >= 1; i--) {
    const r      = rows[i];
    const ownerOk = String(r[idx('owner_email')]).toLowerCase().trim() === auth.email;
    if (ownerOk
      && String(r[idx('kelas')]).trim()    === String(obj.kelas).trim()
      && String(r[idx('mapel')]).trim()    === String(obj.mapel).trim()
      && String(r[idx('tahun')]).trim()    === String(obj.tahun).trim()
      && String(r[idx('semester')]).trim() === String(obj.semester).trim()) {
      sh.deleteRow(i + 1);
    }
  }

  sh.appendRow([
    obj.kelas, obj.mapel, obj.tahun, obj.semester,
    Number(obj.nilai_min_target ?? 60),
    Number(obj.nilai_max_target ?? 95),
    Number(obj.kkm ?? 70),
    auth.email
  ]);

  trySyncGuruSummaryAfterMutation_(auth.email, 'SIMPAN_SETTING_NILAI');

  return { success: true };
}

/**
 * Parse data impor dari Excel (sudah dikonversi ke array oleh SheetJS di browser).
 * @param {Array} rows  – array of arrays (baris 0 = header)
 * @returns {object}    – { success, data: [...], errors: [...] }
 */
function importNilaiData(rows) {
  authAdmin_();
  if (!rows || rows.length < 2) return { success: false, message: 'Data kosong' };

  const rawHeader = rows[0].map(h => String(h).toLowerCase().trim().replace(/\s+/g, '_'));

  // Flexible header mapping
  const colMap = {
    nis            : ['nis', 'no_induk', 'nisn'],
    nama_siswa     : ['nama', 'nama_siswa', 'nama_lengkap'],
    kelas          : ['kelas', 'class'],
    uh1            : ['uh1', 'uh_1', 'ulangan_harian_1', 'hasil_uh1'],
    uh2            : ['uh2', 'uh_2', 'ulangan_harian_2'],
    uh3            : ['uh3', 'uh_3', 'ulangan_harian_3'],
    tgs1           : ['tgs1', 'tugas1', 'tugas_1', 'nilai_tugas_1'],
    tgs2           : ['tgs2', 'tugas2', 'tugas_2'],
    tgs3           : ['tgs3', 'tugas3', 'tugas_3'],
    tgsk1          : ['tgsk1', 'tugas_kelompok_1', 'tugas_kelompok1'],
    tgsk2          : ['tgsk2', 'tugas_kelompok_2', 'tugas_kelompok2'],
    tgsk3          : ['tgsk3', 'tugas_kelompok_3', 'tugas_kelompok3'],
    pts            : ['pts', 'penilaian_tengah_semester', 'uts'],
    pas            : ['pas', 'penilaian_akhir_semester', 'uas'],
    pat            : ['pat', 'penilaian_akhir_tahun'],
    nilai_remedial : ['remedial', 'nilai_remedial', 'remidi']
  };

  const findIdx = (aliases) => {
    for (const a of aliases) {
      const i = rawHeader.indexOf(a);
      if (i >= 0) return i;
    }
    return -1;
  };

  const idxMap = {};
  Object.keys(colMap).forEach(k => { idxMap[k] = findIdx(colMap[k]); });

  const getVal = (row, key) => {
    const i = idxMap[key];
    return (i >= 0 && row[i] !== undefined && row[i] !== null) ? row[i] : '';
  };

  const data = [];
  const errors = [];

  rows.slice(1).forEach((row, ri) => {
    const nama = String(getVal(row, 'nama_siswa') || '').trim();
    if (!nama) return; // skip baris kosong

    // Validasi nilai numerik
    const numFields = ['uh1','uh2','uh3','tgs1','tgs2','tgs3','tgsk1','tgsk2','tgsk3','pts','pas','pat','nilai_remedial'];
    let rowError = null;
    for (const f of numFields) {
      const v = getVal(row, f);
      if (v !== '' && v !== null) {
        const n = Number(v);
        if (isNaN(n) || n < 0 || n > 100) {
          rowError = `Baris ${ri + 2}: ${f} = "${v}" tidak valid (0–100)`;
          break;
        }
      }
    }
    if (rowError) { errors.push(rowError); return; }

    data.push({
      nis           : String(getVal(row, 'nis') || '').trim(),
      nama_siswa    : nama,
      kelas         : String(getVal(row, 'kelas') || '').trim(),
      uh1           : getVal(row, 'uh1'),
      uh2           : getVal(row, 'uh2'),
      uh3           : getVal(row, 'uh3'),
      tgs1          : getVal(row, 'tgs1'),
      tgs2          : getVal(row, 'tgs2'),
      tgs3          : getVal(row, 'tgs3'),
      tgsk1         : getVal(row, 'tgsk1'),
      tgsk2         : getVal(row, 'tgsk2'),
      tgsk3         : getVal(row, 'tgsk3'),
      pts           : getVal(row, 'pts'),
      pas           : getVal(row, 'pas'),
      pat           : getVal(row, 'pat'),
      nilai_remedial: getVal(row, 'nilai_remedial')
    });
  });

  return { success: true, data, errors };
}

/**
 * Ambil data nilai + ranking untuk keperluan cetak/ekspor.
 * @returns {Array} rows diurutkan berdasarkan nilai_akhir desc, dengan field ranking
 */
function getRankingNilai(kelas, mapel, tahun, semester) {
  authAdmin_();
  const rows = getNilaiSiswa(kelas, mapel, tahun, semester);
  if (!rows.length) return [];

  // Ranking berdasarkan nilai_akhir
  const sorted = [...rows]
    .filter(r => r.nilai_akhir !== null && r.nilai_akhir !== '')
    .sort((a, b) => Number(b.nilai_akhir) - Number(a.nilai_akhir));

  let rank = 1;
  sorted.forEach((r, i) => {
    if (i > 0 && Number(r.nilai_akhir) < Number(sorted[i - 1].nilai_akhir)) rank = i + 1;
    r.ranking = rank;
  });

  // Siswa tanpa nilai_akhir → ranking terakhir
  const noVal = rows.filter(r => r.nilai_akhir === null || r.nilai_akhir === '');
  noVal.forEach(r => { r.ranking = '-'; });

  return [...sorted, ...noVal];
}

/**
 * Daftar tahun ajaran + semester yang punya data nilai tersimpan milik user ini,
 * digabung dengan periode aktif saat ini (walaupun belum ada data) supaya selalu
 * bisa dipilih untuk mulai input nilai baru. Dipakai untuk mengisi dropdown
 * Tahun Pelajaran/Semester di tab Nilai (tidak lagi terkunci ke periode aktif saja).
 */
function getRiwayatPeriodeNilai() {
  const auth  = authAdmin_();
  const index = _nilaiOwnerIndex_(auth.email);

  const seen = {};
  const periods = [];
  index.forEach(r => {
    const tahun = r.tahun, semester = r.semester;
    if (!tahun || !semester) return;
    const key = tahun + '|' + semester;
    if (seen[key]) return;
    seen[key] = true;
    periods.push({ tahun, semester });
  });

  let setting = {};
  try { setting = getSetting() || {}; } catch (e) { setting = {}; }
  const activeTahun = String(setting.tahun_pelajaran || '').trim();
  const activeSem   = normalizeSemesterServer_(setting.semester);
  if (activeTahun && activeSem) {
    const key = activeTahun + '|' + activeSem;
    if (!seen[key]) periods.push({ tahun: activeTahun, semester: activeSem });
  }

  periods.sort((a, b) => {
    if (a.tahun !== b.tahun) return b.tahun.localeCompare(a.tahun);
    return a.semester === 'Genap' && b.semester === 'Ganjil' ? -1 : (a.semester === b.semester ? 0 : 1);
  });

  return {
    periods,
    active: { tahun: activeTahun, semester: activeSem }
  };
}

/** Versi server-side dari normalizeSemester_ di scripts-nilai.html */
function normalizeSemesterServer_(raw) {
  const s = String(raw || '').toLowerCase().trim();
  if (s.includes('genap') || s.includes('ii') || s === '2' || s.endsWith(' 2')) return 'Genap';
  if (s.includes('ganjil') || s.endsWith(' i') || s === 'i' || s === '1' || s.endsWith(' 1')) return 'Ganjil';
  return raw || '';
}

/**
 * Daftar kelas untuk dropdown Input Nilai pada tahun/semester tertentu milik
 * user ini. Untuk periode AKTIF selalu digabung dengan seluruh kelas yang
 * diampu (dari sheet SISWA) — bukan cuma kelas yang KEBETULAN sudah ada
 * nilainya — supaya kelas yang belum mulai diisi nilai tetap muncul di
 * dropdown (bug lama: begitu 1 kelas sudah ada nilainya, kelas lain yang
 * diampu tapi belum diisi jadi hilang dari pilihan). Untuk periode LAMPAU
 * (bukan aktif) tetap hanya menampilkan kelas yang benar-benar punya data,
 * supaya tidak mengundang isi data baru ke periode yang sudah lewat.
 */
function getKelasNilaiUntukPeriode(tahun, semester) {
  const auth  = authAdmin_();
  const index = _nilaiOwnerIndex_(auth.email);

  const kelasSet = new Set();
  index.forEach(r => {
    if (r.tahun === String(tahun).trim() && r.semester === String(semester).trim()) {
      kelasSet.add(r.kelas);
    }
  });

  let setting = {};
  try { setting = getSetting() || {}; } catch (e) { setting = {}; }
  const activeTahun = String(setting.tahun_pelajaran || '').trim();
  const activeSem   = normalizeSemesterServer_(setting.semester);
  if (activeTahun === String(tahun).trim() && activeSem === String(semester).trim()) {
    getAllKelasUntukNilai().forEach(k => kelasSet.add(k));
  }

  return [...kelasSet].filter(Boolean).sort();
}

/**
 * Daftar mapel yang punya data nilai untuk kelas/tahun/semester tertentu
 * milik user ini. Kalau periode ini adalah periode aktif dan belum ada data,
 * fallback ke daftar mapel dari Setting (Mata Pelajaran Diampu).
 */
function getMapelNilaiUntukPeriode(kelas, tahun, semester) {
  const auth  = authAdmin_();
  const index = _nilaiOwnerIndex_(auth.email);

  const mapelSet = new Set();
  index.forEach(r => {
    if (r.kelas === String(kelas).trim()
      && r.tahun === String(tahun).trim()
      && r.semester === String(semester).trim()) {
      mapelSet.add(r.mapel);
    }
  });

  if (mapelSet.size === 0) {
    let setting = {};
    try { setting = getSetting() || {}; } catch (e) { setting = {}; }
    const activeTahun = String(setting.tahun_pelajaran || '').trim();
    const activeSem   = normalizeSemesterServer_(setting.semester);
    if (activeTahun === String(tahun).trim() && activeSem === String(semester).trim() && setting.mata_pelajaran) {
      return String(setting.mata_pelajaran).split(/,\s*/).map(m => m.trim()).filter(Boolean);
    }
  }

  return [...mapelSet].filter(Boolean).sort();
}

/**
 * Daftar kelas yang memiliki data nilai untuk mapel/tahun/semester tertentu.
 * Digunakan untuk multi-kelas cetak pada modal.
 */
function getKelasYangAdaNilai(mapel, tahun, semester) {
  const auth  = authAdmin_();
  const index = _nilaiOwnerIndex_(auth.email);

  const kelasList = new Set();
  index.forEach(r => {
    if (r.mapel === String(mapel).trim()
      && r.tahun === String(tahun).trim()
      && r.semester === String(semester).trim()) {
      kelasList.add(r.kelas);
    }
  });
  return [...kelasList].sort();
}

/**
 * Recalculate semua nilai turunan untuk baris yang dikirim (tanpa simpan).
 * Digunakan saat user ubah setting katrol lalu minta recalc.
 * @param {object} payload { rows, setting:{min,max}, semester }
 */
function recalcNilai(payload) {
  const auth = authAdmin_();
  const minTarget = Number(payload.setting?.nilai_min_target ?? 60);
  const maxTarget = Number(payload.setting?.nilai_max_target ?? 95);
  const semester  = String(payload.semester || '');

  let rows = payload.rows.map(r => {
    const calc = hitungNilaiRow_({ ...r, semester });
    return { ...r, ...calc };
  });
  const raporLalu = (payload.mapel && payload.tahun)
    ? _raporLaluMap_(sheetNilai_().getDataRange().getValues(), payload.mapel, payload.tahun, semester, auth.email)
    : {};
  rows = hitungKatrolBatch_(rows, minTarget, maxTarget, raporLalu, semester, payload.kelas);

  return rows.map(r => ({
    nis           : r.nis,
    nama_siswa    : r.nama_siswa,
    rata_uh       : rnd2_(r.rata_uh),
    rata_tugas    : rnd2_(r.rata_tugas),
    nilai_fix     : rnd2_(r.nilai_fix),
    nilai_asli    : rnd2_(r.nilai_asli),
    nilai_katrol  : rnd2_(r.nilai_katrol),
    nilai_akhir   : rnd2_(r.nilai_akhir)
  }));
}

/* =========================================================
   MIGRASI SEKALI JALAN — Nilai Akhir lama → bilangan bulat
   Sejak v136 Nilai Akhir = Math.round(max(nilai_katrol, remedial)).
   Data yang tersimpan sebelumnya masih 2 desimal; fungsi ini
   menyesuaikannya di SEMUA spreadsheet data (central + tiap guru di
   RESOURCE_MAP/DEPLOYMENTS) dengan rumus yang sama persis.
   - Jalankan dari editor Apps Script oleh SuperAdmin (Run).
   - Aman diulang: baris yang sudah bulat tidak diubah lagi.
   - Sebelum mengubah, sheet NILAI_SISWA disalin utuh ke sheet
     tersembunyi "NILAI_SISWA_SEBELUM_BULAT" (cadangan, sekali saja).
   - Hanya kolom nilai_akhir yang ditulis; id baris tidak berubah,
     jadi deteksi konflik edit (getNilaiDataVersion_) tidak terpengaruh.
   ========================================================= */
function migrasiNilaiAkhirBulat() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK: hanya SuperAdmin.');
  // Sudah dijalankan 2026-11-19. Sejak v144 rumus Rapor memakai aturan
  // rapor lalu +1 & batas 94 — menjalankan fungsi lama ini akan
  // menimpanya. Pakai migrasiRumusNilaiBaru().
  throw new Error('Sudah digantikan migrasiRumusNilaiBaru() (v144).');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Proses lain sedang berjalan, coba lagi sebentar.');
  try {
    // 1. Kumpulkan semua spreadsheet data (unik)
    const ids = {};
    const central = getCentralSpreadsheet_();
    ids[central.getId()] = 'Central';
    const addFrom = (sheetName, pick) => {
      const sh = central.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() < 2) return;
      const data = sh.getDataRange().getValues();
      const h = data[0].map(x => String(x || '').toLowerCase().trim());
      data.slice(1).forEach(r => {
        const o = {}; h.forEach((k, i) => o[k] = r[i]);
        const got = pick(o);
        if (got && got.id && !ids[got.id]) ids[got.id] = got.name;
      });
    };
    addFrom('RESOURCE_MAP', o => {
      const type = String(o.resource_type || '').toLowerCase().trim();
      const st   = String(o.status || 'active').toLowerCase().trim();
      if (type !== 'data_spreadsheet' || st !== 'active') return null;
      return { id: String(o.resource_id || '').trim(), name: String(o.email_guru || o.resource_name || '') };
    });
    addFrom('DEPLOYMENTS', o => ({ id: String(o.spreadsheet_id || '').trim(), name: String(o.owner_email || '') }));

    const num = v => {
      if (v === null || v === undefined || v === '') return null;
      const n = Number(String(v).replace(',', '.'));
      return isNaN(n) ? null : n;
    };

    // 2. Proses tiap spreadsheet
    const laporan = [];
    let totalUbah = 0;
    Object.keys(ids).forEach(id => {
      const item = { pemilik: ids[id], spreadsheet_id: id, baris: 0, diubah: 0, catatan: '' };
      try {
        const ss = SpreadsheetApp.openById(id);
        const sh = ss.getSheetByName('NILAI_SISWA');
        if (!sh || sh.getLastRow() < 2) { item.catatan = 'tidak ada data nilai'; laporan.push(item); return; }

        const data = sh.getDataRange().getValues();
        const h  = data[0].map(x => String(x || '').toLowerCase().trim());
        const ia = h.indexOf('nilai_akhir'), ik = h.indexOf('nilai_katrol'), ir = h.indexOf('nilai_remedial');
        if (ia < 0) { item.catatan = 'kolom nilai_akhir tidak ada'; laporan.push(item); return; }

        let ubah = 0;
        const kolom = data.slice(1).map(r => {
          const lama = num(r[ia]);
          const k    = ik >= 0 ? num(r[ik]) : null;
          const rem  = ir >= 0 ? num(r[ir]) : null;
          let baru;
          if (k !== null)         baru = Math.round(rem !== null ? Math.max(k, rem) : k);
          else if (lama !== null) baru = Math.round(lama);
          else                    return [r[ia]];          // kosong → biarkan
          if (lama === null || baru !== lama) { ubah++; return [baru]; }
          return [r[ia]];
        });
        item.baris = kolom.length;

        if (ubah > 0) {
          if (!ss.getSheetByName('NILAI_SISWA_SEBELUM_BULAT')) {
            const cadangan = sh.copyTo(ss).setName('NILAI_SISWA_SEBELUM_BULAT');
            try { cadangan.hideSheet(); } catch (e) {}
          }
          sh.getRange(2, ia + 1, kolom.length, 1).setValues(kolom);
          SpreadsheetApp.flush();
        }
        item.diubah = ubah;
        totalUbah += ubah;
      } catch (e) {
        item.catatan = 'GAGAL: ' + (e && e.message ? e.message : e);
      }
      laporan.push(item);
    });

    try { logAudit('MIGRASI_NILAI_AKHIR_BULAT', 'semua', JSON.stringify({ spreadsheet: laporan.length, diubah: totalUbah })); } catch (e) {}
    laporan.forEach(x => Logger.log([x.pemilik, x.spreadsheet_id, 'baris=' + x.baris, 'diubah=' + x.diubah, x.catatan].join(' | ')));
    Logger.log('TOTAL baris Nilai Akhir disesuaikan: ' + totalUbah + ' dari ' + laporan.length + ' spreadsheet');
    return { total_diubah: totalUbah, laporan: laporan };
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================
   MIGRASI v144 — hitung ulang SEMUA nilai tersimpan dengan rumus baru
   (30% Tugas + 20% UH + 25% PTS + 25% ASAS/ASAT; Rapor = katrol rentang,
   min. rapor lalu + 1 untuk siswa tuntas, maks 94).
   - Jalankan dari editor oleh SuperAdmin: cekMigrasiRumusNilaiBaru dulu
     (hanya hitung, tidak menulis), lalu migrasiRumusNilaiBaru.
   - Diproses urut waktu (tahun, Ganjil → Genap) supaya aturan +1 memakai
     rapor semester lalu yang SUDAH dihitung ulang.
   - Cadangan: sheet tersembunyi NILAI_SISWA_SEBELUM_V144 (sekali saja).
   - Hanya kolom rata_uh, rata_tugas, nilai_fix, nilai_asli, nilai_katrol,
     nilai_akhir yang ditulis; nilai komponen & id baris tidak berubah.
   ========================================================= */
function _semuaSpreadsheetDataNilai_() {
  const ids = {};
  const central = getCentralSpreadsheet_();
  ids[central.getId()] = 'Central';
  const addFrom = (sheetName, pick) => {
    const sh = central.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    const data = sh.getDataRange().getValues();
    const h = data[0].map(x => String(x || '').toLowerCase().trim());
    data.slice(1).forEach(r => {
      const o = {}; h.forEach((k, i) => o[k] = r[i]);
      const got = pick(o);
      if (got && got.id && !ids[got.id]) ids[got.id] = got.name;
    });
  };
  addFrom('RESOURCE_MAP', o => {
    const type = String(o.resource_type || '').toLowerCase().trim();
    const st   = String(o.status || 'active').toLowerCase().trim();
    if (type !== 'data_spreadsheet' || st !== 'active') return null;
    return { id: String(o.resource_id || '').trim(), name: String(o.email_guru || o.resource_name || '') };
  });
  addFrom('DEPLOYMENTS', o => ({ id: String(o.spreadsheet_id || '').trim(), name: String(o.owner_email || '') }));
  return ids;
}

function cekMigrasiRumusNilaiBaru() { return migrasiRumusNilaiBaru(true); }

/* =========================================================
   IMPOR RAPOR SEMESTER LALU (mis. rapor kelas 7 untuk siswa yang
   sekarang kelas 8) — supaya aturan "rapor lalu + 1" bisa berlaku.
   Cara pakai (SuperAdmin/guru pemilik data, dari editor):
   1. Buat sheet IMPOR_RAPOR_LALU di spreadsheet data guru, kolom:
      nis | nama | kelas_sekarang | smt1 | smt2
   2. Atur IMPOR_RAPOR_LALU_CFG_ (tahun & mapel), Run imporRaporLaluDariSheet.
   - NIS dicocokkan dengan NILAI_SISWA periode aktif; NIS yang tidak
     ditemukan DILEWATI dan dilaporkan di log.
   - Disimpan sebagai baris NILAI_SISWA tahun lalu (smt1 = Ganjil,
     smt2 = Genap) hanya berisi nilai_akhir; impor ulang menimpa baris
     impor lama untuk NIS yang sama.
   - Setelah itu aturan "rapor lalu + 1" diterapkan ke Nilai Rapor yang
     sudah tersimpan (_terapkanRaporLaluSaja_) TANPA mengkatrol ulang.
   ========================================================= */
const IMPOR_RAPOR_LALU_CFG_ = { tahun: '2025/2026', mapel: 'Informatika' };

function imporRaporLaluDariSheet() {
  const auth = authAdmin_();
  const cfg = IMPOR_RAPOR_LALU_CFG_;
  const ss = getSpreadsheet_();
  const src = ss.getSheetByName('IMPOR_RAPOR_LALU');
  if (!src || src.getLastRow() < 2) throw new Error('Sheet IMPOR_RAPOR_LALU kosong / tidak ada.');
  const inData = src.getDataRange().getValues();
  const ih = inData[0].map(x => String(x || '').toLowerCase().trim());
  const ii = n => ih.indexOf(n);
  ['nis', 'smt1', 'smt2'].forEach(c => { if (ii(c) < 0) throw new Error('Kolom ' + c + ' tidak ada di IMPOR_RAPOR_LALU'); });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Proses lain sedang berjalan, coba lagi sebentar.');
  let laporan;
  try {
    const sh = sheetNilai_();
    const data = sh.getDataRange().getValues();
    const h = data[0].map(x => String(x || '').toLowerCase().trim());
    const ix = n => h.indexOf(n);
    const tKey = _tahunKey_(cfg.tahun);
    const mp = cfg.mapel.toLowerCase();

    // NIS yang dikenal = siswa guru ini di NILAI_SISWA (periode mana pun selain tahun impor)
    const kenal = {};
    data.slice(1).forEach(r => {
      if (String(r[ix('owner_email')]).toLowerCase().trim() !== auth.email) return;
      if (_tahunKey_(r[ix('tahun')]) === tKey) return;
      kenal[String(r[ix('nis')]).trim()] = String(r[ix('nama_siswa')] || '');
    });

    const baru = [], lewati = [], nisImpor = {};
    const ts = Date.now();
    inData.slice(1).forEach((r, k) => {
      const nis = String(r[ii('nis')] || '').trim();
      if (!nis) return;
      if (!kenal[nis]) { lewati.push(nis + ' ' + (ii('nama') >= 0 ? r[ii('nama')] : '')); return; }
      nisImpor[nis] = true;
      const kelasLama = '7 (kini ' + String(ii('kelas_sekarang') >= 0 ? r[ii('kelas_sekarang')] : '').trim() + ')';
      [['smt1', 'Ganjil'], ['smt2', 'Genap']].forEach(([col, sem], j) => {
        const v = r[ii(col)];
        if (!_isiNilai_(v)) return;
        const rec = {
          id: 'NL_' + ts + '_imp' + k + '_' + j, nis: nis, nama_siswa: kenal[nis], kelas: kelasLama,
          mapel: cfg.mapel, nilai_akhir: Math.round(Number(v)), tahun: cfg.tahun, semester: sem, owner_email: auth.email
        };
        baru.push(h.map(c => rec[c] !== undefined ? rec[c] : ''));
      });
    });

    // Hapus baris impor lama (tahun & mapel sama, NIS yang diimpor ulang) — dicek isinya
    const idxHapus = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (String(r[ix('owner_email')]).toLowerCase().trim() === auth.email
        && _tahunKey_(r[ix('tahun')]) === tKey
        && String(r[ix('mapel')]).toLowerCase().trim() === mp
        && nisImpor[String(r[ix('nis')]).trim()]
        && !_isiNilai_(r[ix('nilai_asli')])) idxHapus.push(i);
    }
    // hapus per blok berurutan, dari bawah ke atas (nomor baris di atasnya tidak bergeser)
    const hapus = idxHapus.length;
    for (let e = idxHapus.length - 1; e >= 0;) {
      let s = e;
      while (s > 0 && idxHapus[s - 1] === idxHapus[s] - 1) s--;
      sh.deleteRows(idxHapus[s] + 1, e - s + 1);
      e = s - 1;
    }
    if (baru.length) sh.getRange(sh.getLastRow() + 1, 1, baru.length, h.length).setValues(baru);
    SpreadsheetApp.flush();
    try { _nilaiOwnerIndexClear_(auth.email); } catch (e) {}
    laporan = { siswa: Object.keys(nisImpor).length, baris_baru: baru.length, baris_lama_diganti: hapus, dilewati: lewati };
    Logger.log('IMPOR rapor ' + cfg.tahun + ' ' + cfg.mapel + ': ' + JSON.stringify(laporan));
    try { logAudit('IMPOR_RAPOR_LALU', auth.email, JSON.stringify(laporan)); } catch (e) {}

    // Terapkan aturan "rapor lalu + 1" HANYA pada Nilai Rapor yang sudah tersimpan.
    // Katrol TIDAK dihitung ulang: nilai yang disimpan guru (dengan target katrol
    // yang dipakai saat Simpan) dipertahankan. Dulu di sini dipanggil
    // migrasiRumusNilaiBaru() yang mengkatrol ulang semua kelas memakai
    // SETTING_NILAI — bisa beda dari target yang guru pakai saat menyimpan.
    laporan.disesuaikan_rapor_lalu = _terapkanRaporLaluSaja_(sh, auth.email, cfg.mapel, tKey);
    Logger.log('Nilai Rapor disesuaikan ke rentang rapor lalu (+0..+2): ' + laporan.disesuaikan_rapor_lalu);
  } finally {
    lock.releaseLock();
  }
  return { impor: laporan };
}

/**
 * Untuk periode tepat SETELAH tahun impor (Genap tahun impor & Ganjil tahun
 * berikutnya): Nilai Rapor dihitung ulang dari nilai_katrol/remedial yang
 * TERSIMPAN lewat _nilaiRaporFinal_ (rentang rapor lalu +0/+1 .. +2, maks 94).
 * Katrol tidak dihitung ulang; hanya kolom nilai_akhir yang ditulis.
 */
function _terapkanRaporLaluSaja_(sh, email, mapel, tahunImporKey) {
  const data = sh.getDataRange().getValues();
  const h = data[0].map(x => String(x || '').toLowerCase().trim());
  const ix = n => h.indexOf(n);
  const mp = String(mapel).toLowerCase().trim();
  const grup = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[ix('owner_email')]).toLowerCase().trim() !== email) continue;
    if (String(r[ix('mapel')]).toLowerCase().trim() !== mp) continue;
    if (!_isiNilai_(r[ix('nilai_asli')])) continue;           // baris impor / belum dinilai
    const prev = _periodeSebelum_(r[ix('tahun')], r[ix('semester')]);
    if (!prev || prev.tahunKey !== tahunImporKey) continue;   // bukan periode sesudah impor
    const k = [r[ix('kelas')], r[ix('tahun')], r[ix('semester')]].map(x => String(x).trim()).join('|');
    (grup[k] = grup[k] || []).push(i);
  }
  const kolAkhir = ix('nilai_akhir') + 1;
  let naik = 0;
  Object.keys(grup).forEach(k => {
    const idxs = grup[k];
    const r0 = data[idxs[0]];
    const semester = String(r0[ix('semester')] || '');
    const objs = idxs.map(i => { const o = {}; h.forEach((c, j) => o[c] = data[i][j]); return o; });
    const komponen = _komponenDinilai_(objs, semester);
    const lalu = _raporLaluMap_(data, mapel, r0[ix('tahun')], semester, email);
    objs.forEach((o, n) => {
      const nis = String(o.nis || '').trim();
      if (_raporTetap_(o) !== null) return;                    // ditetapkan guru
      if (lalu[nis] === undefined || !_isiNilai_(o.nilai_katrol)) return;
      // katrol yang TERSIMPAN (target saat guru Simpan) dipakai apa adanya
      const rem = _isiNilai_(o.nilai_remedial) ? Number(o.nilai_remedial) : null;
      const target = _nilaiRaporFinal_(Number(o.nilai_katrol), rem, lalu[nis], _siswaTuntas_(o, komponen), o.kelas, o.nilai_asli);
      if (target !== Number(o.nilai_akhir)) { sh.getRange(idxs[n] + 1, kolAkhir).setValue(target); naik++; }
    });
  });
  SpreadsheetApp.flush();
  return naik;
}

/* =========================================================
   SIMPAN ULANG NILAI DENGAN RUMUS 50:50 (v153, keputusan guru 2026-12-05)
   Untuk semua kelas milik akun yang menjalankan, KECUALI tingkat 8
   (permintaan guru: kelas 8 dibiarkan). Sama seperti klik Simpan di Input
   Nilai, TETAPI rentang katrol TIDAK diambil dari SETTING_NILAI — diambil
   dari nilai katrol yang SUDAH TERSIMPAN per kelas (min/max nilai_katrol =
   target yang dipakai guru saat terakhir Simpan), supaya targetnya tidak
   berubah. Kolom yang ditulis: rata_uh, rata_tugas, nilai_fix, nilai_asli,
   nilai_katrol, nilai_akhir. Cadangan sheet: NILAI_SISWA_SEBELUM_V153.
   Jalankan dulu cekSimpanUlangNilai5050 (hanya laporan, tidak menyimpan).
   ========================================================= */
function cekSimpanUlangNilai5050() { return _simpanUlangNilai5050_(true); }
function simpanUlangNilai5050() { return _simpanUlangNilai5050_(false); }
function _simpanUlangNilai5050_(hanyaCek) {
  const auth = authAdmin_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Proses lain sedang berjalan, coba lagi sebentar.');
  try {
    const sh = sheetNilai_();
    const data = sh.getDataRange().getValues();
    const h = data[0].map(x => String(x || '').toLowerCase().trim());
    const ix = n => h.indexOf(n);
    const KOLOM = ['rata_uh', 'rata_tugas', 'nilai_fix', 'nilai_asli', 'nilai_katrol', 'nilai_akhir'];
    if (KOLOM.some(k => ix(k) < 0)) throw new Error('Kolom NILAI_SISWA tidak lengkap.');
    const sama = (a, b) => (a === '' || a === null || a === undefined)
      ? (b === '' || b === null || b === undefined)
      : (b !== '' && b !== null && b !== undefined && Math.abs(Number(a) - Number(b)) < 0.005);

    const grup = {};
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (String(r[ix('owner_email')]).toLowerCase().trim() !== auth.email) continue;
      const kelas = String(r[ix('kelas')] || '').trim();
      if (_extractTingkatNilai_(kelas) === '8' || /kini/i.test(kelas)) continue;   // kelas 8 dibiarkan
      const k = [kelas, r[ix('mapel')], r[ix('tahun')], r[ix('semester')]].map(x => String(x).trim()).join('|');
      (grup[k] = grup[k] || []).push(i);
    }

    const laporan = [];
    let totalUbah = 0;
    Object.keys(grup).sort().forEach(k => {
      const idxs = grup[k];
      const r0 = data[idxs[0]];
      const kelas = String(r0[ix('kelas')]).trim();
      const semester = String(r0[ix('semester')] || '');
      const katrolLama = idxs.map(i => data[i][ix('nilai_katrol')]).filter(_isiNilai_).map(Number);
      if (!katrolLama.length) return;                         // belum pernah dinilai/katrol
      const minT = Math.min(...katrolLama), maxT = Math.max(...katrolLama);
      const rows = idxs.map(i => {
        const o = {}; h.forEach((c, j) => o[c] = data[i][j]);
        return { ...o, ...hitungNilaiRow_({ ...o, semester }), _i: i };
      });
      const lalu = _raporLaluMap_(data, r0[ix('mapel')], r0[ix('tahun')], semester, auth.email);
      const hasil = hitungKatrolBatch_(rows, minT, maxT, lalu, semester, kelas);
      const info = { kelas, mapel: String(r0[ix('mapel')]), tahun: String(r0[ix('tahun')]), semester,
        target: minT + '–' + maxT, siswa: idxs.length, rapor_berubah: 0, rapor_naik: 0, rapor_turun: 0,
        rata_rapor_lama: 0, rata_rapor_baru: 0 };
      let sLama = 0, sBaru = 0, n = 0;
      hasil.forEach(r => {
        const baris = data[r._i];
        const baru = {
          rata_uh: rnd2_(r.rata_uh), rata_tugas: rnd2_(r.rata_tugas), nilai_fix: rnd2_(r.nilai_fix),
          nilai_asli: rnd2_(r.nilai_asli), nilai_katrol: rnd2_(r.nilai_katrol),
          nilai_akhir: (r.nilai_akhir === null || r.nilai_akhir === undefined) ? '' : r.nilai_akhir
        };
        if (baru.nilai_asli === '') return;                   // tanpa komponen (mis. rapor impor) — biarkan
        const akhirLama = baris[ix('nilai_akhir')];
        if (_isiNilai_(akhirLama) && baru.nilai_akhir !== '') {
          sLama += Number(akhirLama); sBaru += Number(baru.nilai_akhir); n++;
          const d = Number(baru.nilai_akhir) - Number(akhirLama);
          if (d !== 0) { info.rapor_berubah++; if (d > 0) info.rapor_naik++; else info.rapor_turun++; }
        }
        if (KOLOM.some(c => !sama(baru[c], baris[ix(c)]))) {
          totalUbah++;
          KOLOM.forEach(c => { baris[ix(c)] = baru[c]; });
        }
      });
      if (n) { info.rata_rapor_lama = Math.round(sLama / n * 100) / 100; info.rata_rapor_baru = Math.round(sBaru / n * 100) / 100; }
      laporan.push(info);
    });

    if (!hanyaCek && totalUbah > 0) {
      const ss = sh.getParent();
      if (!ss.getSheetByName('NILAI_SISWA_SEBELUM_V153')) {
        const cadangan = sh.copyTo(ss).setName('NILAI_SISWA_SEBELUM_V153');
        try { cadangan.hideSheet(); } catch (e) {}
      }
      KOLOM.forEach(c => {
        const col = ix(c) + 1;
        sh.getRange(2, col, data.length - 1, 1).setValues(data.slice(1).map(r => [r[ix(c)]]));
      });
      SpreadsheetApp.flush();
      _nilaiOwnerIndexClear_(auth.email);
    }
    const ringkas = { mode: hanyaCek ? 'CEK (tidak disimpan)' : 'DISIMPAN', baris_diubah: totalUbah, kelas: laporan };
    console.log(JSON.stringify(ringkas));
    return ringkas;
  } finally {
    lock.releaseLock();
  }
}

function migrasiRumusNilaiBaru(hanyaCek) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK: hanya SuperAdmin.');
  hanyaCek = hanyaCek === true;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Proses lain sedang berjalan, coba lagi sebentar.');
  try {
    const ids = _semuaSpreadsheetDataNilai_();
    const KOLOM = ['rata_uh', 'rata_tugas', 'nilai_fix', 'nilai_asli', 'nilai_katrol', 'nilai_akhir'];
    const sama = (a, b) => (a === '' || a === null || a === undefined)
      ? (b === '' || b === null || b === undefined)
      : (b !== '' && b !== null && b !== undefined && Math.abs(Number(a) - Number(b)) < 0.005);
    const laporan = [];
    let totalUbah = 0, totalNaikLalu = 0;

    Object.keys(ids).forEach(id => {
      const item = { pemilik: ids[id], spreadsheet_id: id, baris: 0, diubah: 0, naik_lalu: 0, catatan: '' };
      try {
        const ss = SpreadsheetApp.openById(id);
        const sh = ss.getSheetByName('NILAI_SISWA');
        if (!sh || sh.getLastRow() < 2) { item.catatan = 'tidak ada data nilai'; laporan.push(item); return; }
        const data = sh.getDataRange().getValues();
        const h = data[0].map(x => String(x || '').toLowerCase().trim());
        const ix = n => h.indexOf(n);
        if (KOLOM.some(k => ix(k) < 0)) { item.catatan = 'kolom tidak lengkap'; laporan.push(item); return; }
        item.baris = data.length - 1;

        // Setting katrol per kelas/mapel/periode/guru (default = getSettingNilai)
        const setMap = {};
        const shSet = ss.getSheetByName('SETTING_NILAI');
        if (shSet && shSet.getLastRow() >= 2) {
          const sd = shSet.getDataRange().getValues();
          const sh0 = sd[0].map(x => String(x || '').toLowerCase().trim());
          const si = n => sh0.indexOf(n);
          sd.slice(1).forEach(r => {
            const k = [r[si('owner_email')], r[si('kelas')], r[si('mapel')], r[si('tahun')], r[si('semester')]]
              .map(x => String(x).toLowerCase().trim()).join('|');
            setMap[k] = { min: num_(r[si('nilai_min_target')]) || 60, max: num_(r[si('nilai_max_target')]) || 95 };
          });
        }

        // Kelompokkan baris per guru+kelas+mapel+tahun+semester
        const grup = {};
        for (let i = 1; i < data.length; i++) {
          const r = data[i];
          const k = [r[ix('owner_email')], r[ix('kelas')], r[ix('mapel')], r[ix('tahun')], r[ix('semester')]]
            .map(x => String(x).toLowerCase().trim()).join('|');
          (grup[k] = grup[k] || []).push(i);
        }
        const urutan = Object.keys(grup).sort((a, b) => {
          const ra = data[grup[a][0]], rb = data[grup[b][0]];
          const ta = _tahunKey_(ra[ix('tahun')]), tb = _tahunKey_(rb[ix('tahun')]);
          if (ta !== tb) return ta < tb ? -1 : 1;
          const sa = normalizeSemesterServer_(ra[ix('semester')]) === 'Genap' ? 1 : 0;
          const sb = normalizeSemesterServer_(rb[ix('semester')]) === 'Genap' ? 1 : 0;
          return sa - sb;
        });

        let ubah = 0, naik = 0;
        urutan.forEach(k => {
          const idxs = grup[k];
          const r0 = data[idxs[0]];
          const semester = String(r0[ix('semester')] || '');
          const kelas = String(r0[ix('kelas')] || '');
          const set = setMap[k] || (() => {
            const kkm = KKM_DEFAULT_PER_TINGKAT_[_extractTingkatNilai_(kelas)] || 70;
            return { min: kkm, max: 95 };
          })();
          const rows = idxs.map(i => {
            const o = {}; h.forEach((c, j) => o[c] = data[i][j]);
            return { ...o, ...hitungNilaiRow_({ ...o, semester }), _i: i };
          });
          const lalu = _raporLaluMap_(data, r0[ix('mapel')], r0[ix('tahun')], semester, r0[ix('owner_email')]);
          const hasil = hitungKatrolBatch_(rows, set.min, set.max, lalu, semester, kelas);
          hasil.forEach(r => {
            const baris = data[r._i];
            const baru = {
              rata_uh: rnd2_(r.rata_uh), rata_tugas: rnd2_(r.rata_tugas), nilai_fix: rnd2_(r.nilai_fix),
              nilai_asli: rnd2_(r.nilai_asli), nilai_katrol: rnd2_(r.nilai_katrol),
              nilai_akhir: (r.nilai_akhir === null || r.nilai_akhir === undefined) ? '' : r.nilai_akhir
            };
            // Siswa tanpa nilai sama sekali: biarkan apa adanya
            if (baru.nilai_asli === '') return;
            // Hitung berapa siswa yang naik karena aturan rapor lalu +1
            const rem = _isiNilai_(r.nilai_remedial) ? Number(r.nilai_remedial) : null;
            const tanpaAturan = _nilaiRaporFinal_(r.nilai_katrol, rem, null, false, kelas);
            if (baru.nilai_akhir !== '' && baru.nilai_akhir > tanpaAturan) naik++;
            if (KOLOM.some(c => !sama(baru[c], baris[ix(c)]))) {
              ubah++;
              KOLOM.forEach(c => { baris[ix(c)] = baru[c]; });   // data diperbarui di memori → dipakai semester berikutnya
            }
          });
        });

        if (ubah > 0 && !hanyaCek) {
          if (!ss.getSheetByName('NILAI_SISWA_SEBELUM_V144')) {
            const cadangan = sh.copyTo(ss).setName('NILAI_SISWA_SEBELUM_V144');
            try { cadangan.hideSheet(); } catch (e) {}
          }
          KOLOM.forEach(c => {
            const col = ix(c);
            sh.getRange(2, col + 1, data.length - 1, 1).setValues(data.slice(1).map(r => [r[col]]));
          });
          SpreadsheetApp.flush();
        }
        item.diubah = ubah; item.naik_lalu = naik;
        totalUbah += ubah; totalNaikLalu += naik;
      } catch (e) {
        item.catatan = 'GAGAL: ' + (e && e.message ? e.message : e);
      }
      laporan.push(item);
    });

    if (!hanyaCek) {
      try { logAudit('MIGRASI_RUMUS_NILAI_V144', 'semua', JSON.stringify({ spreadsheet: laporan.length, diubah: totalUbah })); } catch (e) {}
    }
    laporan.forEach(x => Logger.log([x.pemilik, x.spreadsheet_id, 'baris=' + x.baris, 'diubah=' + x.diubah,
      'naik_rapor_lalu=' + x.naik_lalu, x.catatan].join(' | ')));
    Logger.log((hanyaCek ? '[CEK SAJA, belum ditulis] ' : '') + 'TOTAL baris dihitung ulang: ' + totalUbah +
      ' | memakai aturan rapor lalu +1: ' + totalNaikLalu + ' | spreadsheet: ' + laporan.length);
    return { hanya_cek: hanyaCek, total_diubah: totalUbah, naik_rapor_lalu: totalNaikLalu, laporan: laporan };
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================
   AUDIT TRAIL — log setiap perubahan nilai
   ========================================================= */

function sheetAuditNilai_() {
  const ss = getSpreadsheet_();
  let sh   = ss.getSheetByName('AUDIT_NILAI');
  if (!sh) {
    sh = ss.insertSheet('AUDIT_NILAI');
    sh.appendRow(['timestamp','email','aksi','kelas','mapel','tahun','semester','jumlah_siswa']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function appendAuditNilai_(email, aksi, kelas, mapel, tahun, semester, jumlah) {
  try {
    const sh = sheetAuditNilai_();
    const tz = Session.getScriptTimeZone();
    const ts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([ts, email, aksi, kelas, mapel, tahun, semester, jumlah]);
  } catch(e) {
    console.error('[AUDIT_NILAI] Gagal catat audit:', e.message || e);
  }
}

/**
 * Ambil audit trail nilai milik user sendiri (max 100 entri terbaru)
 */
function getAuditNilai() {
  const auth = authAdmin_();
  const sh   = sheetAuditNilai_();
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1)
    .filter(r => String(r[1]||'').toLowerCase().trim() === auth.email)
    .reverse()
    .slice(0, 100)
    .map(r => ({
      timestamp : r[0] || '-',
      aksi      : r[2] || '-',
      kelas     : r[3] || '-',
      mapel     : r[4] || '-',
      tahun     : r[5] || '-',
      semester  : r[6] || '-',
      jumlah    : r[7] || 0
    }));
}
