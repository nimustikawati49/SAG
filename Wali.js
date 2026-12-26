/**
 * Wali.js — Jurnal Guru Wali & Siswa Binaan
 * Dipecah dari Code.js untuk kemudahan pemeliharaan.
 */

// Kolom opsional tambahan supaya template Siswa Binaan sejajar dengan
// template Data Siswa (kolom wajib nama_siswa/nis/kelas/tahun_masuk/status
// tetap seperti semula, ini murni tambahan di akhir).
const SISWA_BINAAN_OPTIONAL_COLS_ = ['no_absen', 'jk', 'ttl', 'alamat', 'orang_tua', 'kontak'];

function ensureSiswaBinaanSheet_(){
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('SISWA_BINAAN');
  if(!sh){
    sh = ss.insertSheet('SISWA_BINAAN');
    sh.appendRow([
      'id','nama_siswa','nis','kelas',
      'guru_wali','tahun_masuk','status','tahun_pelajaran'
    ].concat(SISWA_BINAAN_OPTIONAL_COLS_));
    sh.getRange(1, 1, sh.getMaxRows(), sh.getLastColumn()).setNumberFormat('@');
  } else {
    // Migrasi idempoten: tambahkan kolom yang belum ada di akhir sheet
    // (index kolom lama tidak berubah) — baik tahun_pelajaran (migrasi
    // sebelumnya) maupun kolom opsional baru ini.
    let lastCol = sh.getLastColumn();
    let header = lastCol > 0
      ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h||'').toLowerCase().trim(); })
      : [];
    ['tahun_pelajaran'].concat(SISWA_BINAAN_OPTIONAL_COLS_).forEach(function(col){
      if (header.indexOf(col) === -1) {
        lastCol = sh.getLastColumn();
        sh.getRange(1, lastCol + 1).setValue(col);
        header.push(col);
      }
    });
  }
  return sh;
}

/**
 * _siswaBinaanColIdx_(sh)
 * Peta nama kolom -> index (0-based) di SISWA_BINAAN, dicari lewat header
 * (bukan hardcode) supaya tahan terhadap migrasi kolom baru.
 */
function _siswaBinaanColIdx_(sh){
  const lastCol = sh.getLastColumn();
  const header = lastCol > 0
    ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h||'').toLowerCase().trim(); })
    : [];
  const idx = {};
  header.forEach(function(h, i){ if(h) idx[h] = i; });
  return idx;
}

/** Index kolom tahun_pelajaran — dipertahankan untuk kompatibilitas kode lama. */
function _siswaBinaanTahunColIdx_(sh){
  const idx = _siswaBinaanColIdx_(sh).tahun_pelajaran;
  return idx === undefined ? 7 : idx;
}

// Kolom tambahan Individu/Kelompok — digabung dari fitur Catatan Murid
// (tab terpisah yang sudah dihapus) supaya guru wali cuma punya 1 tempat
// mencatat pendampingan siswa binaan. Ditambahkan idempoten di akhir
// sheet (index kolom lama tidak berubah), sama seperti migrasi
// SISWA_BINAAN_OPTIONAL_COLS_ di atas.
const JURNAL_GURU_WALI_SISWA_COLS_ = ['tipe', 'nis_siswa', 'nama_siswa', 'pihak'];

/** Isian teks tetap teks: NIS 0101 tidak menjadi 101, catatan berawalan "-" tidak menjadi rumus */
function _teksJurnalWali_(sh) {
  sh.getRange(1, 5, sh.getMaxRows(), 4).setNumberFormat('@');
  sh.getRange(1, 13, sh.getMaxRows(), 4).setNumberFormat('@');
}

function _tanggalIndo_(tgl, tz) {
  const p = Utilities.formatDate(tgl, tz, 'dd MM yyyy').split(' ');
  return p[0] + ' ' + ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'][p[1] - 1] + ' ' + p[2];
}

function ensureJurnalGuruWaliSheet_(){
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('JURNAL_GURU_WALI');
  if(!sh){
    sh = ss.insertSheet('JURNAL_GURU_WALI');
    sh.appendRow([
      'id','tanggal','hari','waktu',
      'fokus_pendampingan','topik_pendampingan',
      'catatan','tindak_lanjut','dokumentasi',
      'guru_wali','nip','tahun_pelajaran'
    ].concat(JURNAL_GURU_WALI_SISWA_COLS_));
    _teksJurnalWali_(sh);
  } else {
    let lastCol = sh.getLastColumn();
    let header = lastCol > 0
      ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h||'').toLowerCase().trim(); })
      : [];
    JURNAL_GURU_WALI_SISWA_COLS_.forEach(function(col){
      if (header.indexOf(col) === -1) {
        lastCol = sh.getLastColumn();
        sh.getRange(1, lastCol + 1).setValue(col);
        header.push(col);
        if (col === 'pihak') _teksJurnalWali_(sh);
      }
    });
  }
  return sh;
}

function getInfoGuruWali(){
  const auth    = getAuth();
  const setting = getSetting();
  const sh      = ensureSiswaBinaanSheet_();
  const tIdx    = _siswaBinaanTahunColIdx_(sh);
  const data    = getSheetValuesCached_('SISWA_BINAAN', sh);
  const email   = auth.email;
  const tahunAktif = setting.tahun_pelajaran || '';

  let jumlah = 0;
  for(let i = 1; i < data.length; i++){
    const guruWali = String(data[i][4] || '').toLowerCase().trim();
    const status   = String(data[i][6] || '').toLowerCase().trim();
    if(guruWali !== email || status === 'nonaktif') continue;
    const rowTahun = String(data[i][tIdx] || '').trim();
    if(rowTahun && tahunAktif && rowTahun !== tahunAktif) continue;
    jumlah++;
  }

  return {
    nama_guru   : setting.nama_guru || '-',
    nip         : setting.nip_guru  || '-',
    jumlah_siswa: jumlah
  };
}

function getSiswaBinaan(page, pageSize){
  const auth  = getAuth();
  const sh    = ensureSiswaBinaanSheet_();
  const tIdx  = _siswaBinaanTahunColIdx_(sh);
  const data  = getSheetValuesCached_('SISWA_BINAAN', sh);
  const email = auth.email;
  const tahunAktif = getSetting().tahun_pelajaran || '';

  const PAGE_SIZE = Number(pageSize) || 20;
  const PAGE      = Math.max(1, Number(page) || 1);

  const all = [];
  for(let i = 1; i < data.length; i++){
    const guruWali = String(data[i][4] || '').toLowerCase().trim();
    const status   = String(data[i][6] || '').toLowerCase().trim();
    if(guruWali !== email) continue;
    if(status === 'nonaktif') continue;
    // Baris lama (sebelum kolom tahun_pelajaran ada) dianggap cocok ke
    // periode manapun — baris baru yang sudah punya tahun WAJIB cocok,
    // supaya siswa binaan tahun ajaran lalu tidak nyangkut tampil lagi.
    const rowTahun = String(data[i][tIdx] || '').trim();
    if(rowTahun && tahunAktif && rowTahun !== tahunAktif) continue;
    all.push({
      nama_siswa: String(data[i][1] || '-'),
      nis       : String(data[i][2] || '-'),
      kelas     : String(data[i][3] || '-')
    });
  }

  const total  = all.length;
  const start  = (PAGE - 1) * PAGE_SIZE;
  const sliced = all.slice(start, start + PAGE_SIZE);

  return {
    data    : sliced.map((s, i) => ({ no: start + i + 1, ...s })),
    total,
    page    : PAGE,
    pageSize: PAGE_SIZE,
    totalPages: Math.ceil(total / PAGE_SIZE)
  };
}

function simpanJurnalGuruWali(data){

  assertLicenseActive();

  const auth    = getAuth();
  const setting = getSetting();

  if(!data.tanggal)            throw new Error('Tanggal wajib diisi');
  if(!data.hari)               throw new Error('Hari wajib diisi');
  if(!data.waktu_mulai)        throw new Error('Waktu mulai wajib diisi');
  if(!data.waktu_selesai)      throw new Error('Waktu selesai wajib diisi');
  if(!data.fokus_pendampingan) throw new Error('Fokus pendampingan wajib dipilih');
  if(!data.topik_pendampingan) throw new Error('Topik pendampingan wajib diisi');

  // Individu/Kelompok — digabung dari fitur Catatan Murid, jadi 1 entri
  // jurnal ini WAJIB menunjuk ke minimal 1 siswa binaan yang didampingi.
  const tipe = data.tipe === 'kelompok' ? 'kelompok' : 'individu';
  const siswaList = Array.isArray(data.siswa) ? data.siswa.filter(function(s){ return s && s.nis; }) : [];
  if(!siswaList.length) throw new Error('Pilih minimal satu siswa binaan yang didampingi');

  const sh     = ensureJurnalGuruWaliSheet_();
  const id     = Date.now().toString();

  const wMulai   = String(data.waktu_mulai).replace(':','.');
  const wSelesai = String(data.waktu_selesai).replace(':','.');
  const waktu    = wMulai + ' - ' + wSelesai;

  // ── Upload photos to Drive if provided ──
  // Dibungkus try/catch terpisah dari sisa proses simpan (sama seperti
  // simpanJurnal di Jurnal.js) — kalau DriveApp diblokir kebijakan domain
  // Google Workspace (pernah terjadi di deployment ini), jurnal TETAP
  // tersimpan (cuma butuh akses Sheets), fotoGagal dikirim balik ke
  // client supaya guru diberi tahu jelas, bukan diam-diam kehilangan foto.
  let dokumentasi = data.dokumentasi || '-';
  let fotoGagal = false;
  if(data.fotos && Array.isArray(data.fotos) && data.fotos.length > 0){
    try {
      const urls = _uploadFotoWali_(auth.email, id, data.fotos);
      if(urls.length > 0) dokumentasi = urls.join(',');
      else fotoGagal = true;
    } catch(e){
      fotoGagal = true;
      Logger.log('Foto upload warning: ' + e.message);
    }
  }

  sh.appendRow([
    id,
    new Date(data.tanggal + 'T00:00:00'),
    String(data.hari).toUpperCase(),
    waktu,
    data.fokus_pendampingan,
    data.topik_pendampingan,
    data.catatan     || '-',
    data.tindak_lanjut || '-',
    dokumentasi,
    auth.email,
    setting.nip_guru || '-',
    setting.tahun_pelajaran || '',
    tipe,
    siswaList.map(function(s){ return s.nis; }).join(','),
    siswaList.map(function(s){ return s.nama; }).join(', '),
    String(data.pihak || '')
  ]);

  logAudit('SIMPAN_JURNAL_WALI', auth.email, data.topik_pendampingan);
  trySyncGuruSummaryAfterMutation_(auth.email, 'SIMPAN_JURNAL_WALI');
  invalidateCache_('JURNAL_GURU_WALI');

  return { status: true, id, fotoGagal };
}

/**
 * getJurnalGuruWaliTerakhir()
 * Entri Jurnal Guru Wali TERBARU milik guru ini — dipakai supaya tombol
 * "Salin dari entri terakhir" bisa isi ulang Fokus/Topik Pendampingan,
 * Catatan, dan Tindak Lanjut tanpa perlu ketik ulang, tetap bisa diedit
 * sebelum simpan.
 */
/**
 * _resolveDokumentasiWali_(email, id, fotos)
 * fotos: array campuran { data, type, name } (foto BARU, perlu diupload)
 * dan/atau { existingUrl } (foto LAMA yang dipertahankan saat Edit, cukup
 * dipakai lagi URL-nya tanpa upload ulang) — dipakai simpanJurnalGuruWali
 * (selalu foto baru semua) maupun updateJurnalGuruWali (bisa campuran).
 */
function _resolveDokumentasiWali_(email, id, fotos){
  const urls = [];
  const newFotos = [];
  const newFotoPositions = [];
  (fotos || []).forEach(function(f, i){
    if(f && f.existingUrl){
      urls[i] = f.existingUrl;
    } else if(f && f.data){
      newFotoPositions.push(i);
      newFotos.push(f);
    }
  });
  let fotoGagal = false;
  if(newFotos.length){
    try {
      const uploaded = _uploadFotoWali_(email, id, newFotos);
      newFotoPositions.forEach(function(pos, k){ if(uploaded[k]) urls[pos] = uploaded[k]; });
      if(uploaded.length < newFotos.length) fotoGagal = true;
    } catch(e){
      fotoGagal = true;
      Logger.log('Foto upload warning (update): ' + e.message);
    }
  }
  return { dokumentasi: urls.filter(Boolean).join(',') || '-', fotoGagal: fotoGagal };
}

/**
 * updateJurnalGuruWali(data)
 * Edit entri jurnal pendampingan yang sudah tersimpan. Pola sama seperti
 * updateJurnal() di Jurnal.js: data.id menunjuk baris yang diedit, guru_wali/
 * nip/tahun_pelajaran baris asli TIDAK berubah (tetap kepunyaan pemilik asli
 * & periode aslinya), cuma field yang bisa diisi ulang di form yang ditimpa.
 */
function updateJurnalGuruWali(data){

  assertLicenseActive();

  const auth = getAuth();
  const sh = ensureJurnalGuruWaliSheet_();
  const numCols = sh.getLastColumn();
  const rows = sh.getDataRange().getValues();

  for(let i = 1; i < rows.length; i++){
    if(String(rows[i][0]) !== String(data.id)) continue;

    const owner = String(rows[i][9] || '').toLowerCase().trim();
    if(auth.role !== 'superadmin' && owner !== auth.email){
      throw new Error('AKSES_DITOLAK');
    }

    if(!data.tanggal)            throw new Error('Tanggal wajib diisi');
    if(!data.hari)               throw new Error('Hari wajib diisi');
    if(!data.waktu_mulai)        throw new Error('Waktu mulai wajib diisi');
    if(!data.waktu_selesai)      throw new Error('Waktu selesai wajib diisi');
    if(!data.fokus_pendampingan) throw new Error('Fokus pendampingan wajib dipilih');
    if(!data.topik_pendampingan) throw new Error('Topik pendampingan wajib diisi');

    const tipe = data.tipe === 'kelompok' ? 'kelompok' : 'individu';
    const siswaList = Array.isArray(data.siswa) ? data.siswa.filter(function(s){ return s && s.nis; }) : [];
    if(!siswaList.length) throw new Error('Pilih minimal satu siswa binaan yang didampingi');

    const wMulai   = String(data.waktu_mulai).replace(':','.');
    const wSelesai = String(data.waktu_selesai).replace(':','.');
    const waktu    = wMulai + ' - ' + wSelesai;

    const resolvedFoto = _resolveDokumentasiWali_(owner, String(data.id), data.fotos || []);

    const newRow = rows[i].slice(0, numCols);
    while(newRow.length < numCols) newRow.push('');
    newRow[1]  = new Date(data.tanggal + 'T00:00:00');
    newRow[2]  = String(data.hari).toUpperCase();
    newRow[3]  = waktu;
    newRow[4]  = data.fokus_pendampingan;
    newRow[5]  = data.topik_pendampingan;
    newRow[6]  = data.catatan       || '-';
    newRow[7]  = data.tindak_lanjut || '-';
    newRow[8]  = resolvedFoto.dokumentasi;
    newRow[12] = tipe;
    newRow[13] = siswaList.map(function(s){ return s.nis; }).join(',');
    newRow[14] = siswaList.map(function(s){ return s.nama; }).join(', ');
    newRow[15] = String(data.pihak || '');

    sh.getRange(i + 1, 1, 1, numCols).setValues([newRow]);

    logAudit('UPDATE_JURNAL_WALI', auth.email, String(data.id));
    trySyncGuruSummaryAfterMutation_(auth.email, 'UPDATE_JURNAL_WALI');
    invalidateCache_('JURNAL_GURU_WALI');

    return { status: true, id: data.id, fotoGagal: resolvedFoto.fotoGagal };
  }

  throw new Error('Jurnal tidak ditemukan');
}

function getJurnalGuruWaliTerakhir(){
  const auth = getAuth();
  if (!auth.email) return null;

  const sh = ensureJurnalGuruWaliSheet_();
  const rows = sh.getDataRange().getValues();

  for (let i = rows.length - 1; i >= 1; i--) {
    const row = rows[i];
    if (String(row[9] || '').toLowerCase().trim() !== auth.email) continue;
    return {
      fokus_pendampingan: row[4] || '',
      topik_pendampingan: row[5] || '',
      catatan           : row[6] || '',
      tindak_lanjut     : row[7] || ''
    };
  }

  return null;
}

/**
 * _uploadFotoWaliViaRestApi_(email, id, f)
 * FALLBACK saat DriveApp (service bawaan) gagal dengan "Access denied" —
 * upload lewat Drive API v3 langsung via UrlFetchApp + OAuth token, jalur
 * kode yang BERBEDA dari DriveApp (kadang lolos pembatasan yang spesifik
 * memblokir service DriveApp tapi tidak panggilan REST API murni,
 * tergantung kebijakan domain Google Workspace — ini sudah terbukti jalan
 * untuk foto Jurnal Mengajar via _uploadFotoViaRestApi_ di Jurnal.js,
 * fungsi ini versi Guru Wali-nya, folder root WALI_DOKUMENTASI supaya
 * tetap terpisah dari JURNAL_DOKUMENTASI). Numpang _restFindOrCreateFolder_
 * yang sudah ada (generic, dipakai bareng dengan Jurnal.js).
 */
function _uploadFotoWaliViaRestApi_(email, id, f) {
  const token = ScriptApp.getOAuthToken();
  const setting = getSetting();
  const tahun = setting.tahun_pelajaran || 'Tanpa_Tahun';
  const safeEmail = email.replace(/[@.]/g, '_');

  let folderId = _restFindOrCreateFolder_(token, 'WALI_DOKUMENTASI', null);
  folderId = _restFindOrCreateFolder_(token, safeEmail, folderId);
  folderId = _restFindOrCreateFolder_(token, tahun, folderId);

  const base64 = f.data.split(',')[1];
  const mimeType = f.type || 'image/jpeg';
  const fileName = id + '_' + (f.name || 'foto');

  const boundary = 'gw_' + id + '_' + Math.random().toString(36).slice(2);
  const metadata = { name: fileName, parents: [folderId] };
  const body =
    '--' + boundary + '\r\n' +
    'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify(metadata) + '\r\n' +
    '--' + boundary + '\r\n' +
    'Content-Type: ' + mimeType + '\r\n' +
    'Content-Transfer-Encoding: base64\r\n\r\n' +
    base64 + '\r\n' +
    '--' + boundary + '--';

  const uploadRes = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id',
    {
      method: 'post',
      contentType: 'multipart/related; boundary=' + boundary,
      headers: { Authorization: 'Bearer ' + token },
      payload: body,
      muteHttpExceptions: true
    }
  );
  const uploadJson = JSON.parse(uploadRes.getContentText() || '{}');
  if (!uploadJson.id) throw new Error('Upload REST API gagal: ' + uploadRes.getContentText());

  try {
    UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/files/' + uploadJson.id + '/permissions',
      {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({ role: 'reader', type: 'anyone' }),
        muteHttpExceptions: true
      }
    );
  } catch (eShare) { /* file tetap terupload walau share publiknya gagal */ }

  return 'https://drive.google.com/uc?id=' + uploadJson.id;
}

/**
 * Upload 1–2 compressed photos to Drive, return public view URLs.
 * Coba DriveApp dulu (jalur normal) — kalau itu melempar error APA PUN
 * (mis. "Access denied" karena kebijakan domain Google Workspace),
 * langsung coba lagi SATU KALI lewat _uploadFotoWaliViaRestApi_ untuk
 * foto itu sebelum benar-benar menyerah, sama seperti
 * _uploadJurnalFotoList_ di Jurnal.js untuk foto Jurnal Mengajar (yang
 * sudah terbukti jalan). Kalau KEDUA jalur gagal untuk satu foto, error
 * dilempar ke atas — dipakai simpanJurnalGuruWali/updateJurnalGuruWali
 * yang membungkusnya sendiri dengan try/catch (fotoGagal=true) supaya
 * jurnal tetap tersimpan walau upload foto akhirnya tetap gagal.
 * @param {string} email
 * @param {string} id  – jurnal ID (used as filename prefix)
 * @param {Array}  fotos – [{data:'data:image/jpeg;base64,...', type, name}]
 */
function _uploadFotoWali_(email, id, fotos){
  const setting = getSetting();
  const tahun   = setting.tahun_pelajaran || 'Tanpa_Tahun';

  const safeEmail = email.replace(/[@.]/g,'_');
  let folder = null;
  try { folder = getUserNestedFolder_(email, 'wali_dokumentasi_folder', 'WALI_DOKUMENTASI', [safeEmail, tahun]); }
  catch (eFolder) { folder = null; }

  const urls = [];
  fotos.slice(0, 2).forEach(function(f, idx){
    const base64str = String(f.data || '').split(',').pop();
    if(!base64str) return;
    const fileName = id + '_foto' + (idx + 1) + '.jpg';

    if (folder) {
      try {
        const bytes = Utilities.base64Decode(base64str);
        const blob  = Utilities.newBlob(bytes, f.type || 'image/jpeg', fileName);
        const file  = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        urls.push('https://drive.google.com/uc?id=' + file.getId());
        return;
      } catch (eDriveApp) {
        try { logError_('uploadFotoWali/DriveApp_gagal', eDriveApp); } catch (e2) {}
        // lanjut ke fallback REST API di bawah, jangan return dulu
      }
    }

    // Fallback REST API — kalau ini JUGA gagal, error-nya dilempar ke
    // atas (dibiarkan, tidak ditangkap di sini) supaya pemanggil tahu
    // upload foto ini benar-benar gagal total.
    urls.push(_uploadFotoWaliViaRestApi_(email, id, f));
  });
  return urls;
}


function getRiwayatJurnalGuruWali(){

  const auth        = getAuth();
  const setting     = getSetting();
  const activeTahun = setting.tahun_pelajaran || '';
  const sh    = ensureJurnalGuruWaliSheet_();
  const data  = getSheetValuesCached_('JURNAL_GURU_WALI', sh);
  const email = auth.email;
  const tz    = Session.getScriptTimeZone();

  // Total siswa binaan AKTIF milik guru ini saat ini — dipakai client
  // (_gwFormatSiswa_) untuk mendeteksi "semua siswa binaan dicentang"
  // (tampil ringkas "N siswa (Semua)") vs kelompok sebagian saja (tampil
  // daftar nama). Numpang getSiswaBinaan() yang sudah ada, pageSize=1
  // karena cuma butuh .total, bukan datanya.
  let totalSiswaBinaan = 0;
  try { totalSiswaBinaan = (getSiswaBinaan(1, 1) || {}).total || 0; } catch (e) { /* fail-soft */ }

  let result = [];

  for(let i = 1; i < data.length; i++){

    const guruWali = String(data[i][9] || '').toLowerCase().trim();
    if(guruWali !== email) continue;

    const rowTahun = String(data[i][11]||'').trim();
    if(activeTahun && rowTahun && rowTahun !== activeTahun) continue;

    const tgl       = data[i][1] ? new Date(data[i][1]) : null;
    const isoTanggal= tgl ? Utilities.formatDate(tgl, tz, 'yyyy-MM-dd') : '';
    const hariStr   = String(data[i][2] || '');
    const tglFmt    = tgl ? _tanggalIndo_(tgl, tz) : '-';

    result.push({
      id                : String(data[i][0]),
      tanggal           : hariStr ? hariStr + ', ' + tglFmt : tglFmt,
      iso_tanggal       : isoTanggal,
      waktu             : String(data[i][3]  || '-'),
      fokus_pendampingan: String(data[i][4]  || '-'),
      topik_pendampingan: String(data[i][5]  || '-'),
      catatan           : String(data[i][6]  || '-'),
      tindak_lanjut     : String(data[i][7]  || '-'),
      dokumentasi       : String(data[i][8]  || '-'),
      tipe              : String(data[i][12] || 'individu'),
      nis_siswa         : String(data[i][13] || ''),
      nama_siswa        : String(data[i][14] || ''),
      pihak             : String(data[i][15] || ''),
      total_siswa_binaan: totalSiswaBinaan
    });
  }

  // Urutkan Tanggal terbaru dulu; kalau Tanggal sama, Waktu Mulai terbesar
  // dulu — sebelumnya cuma dibalik urutan barisnya di sheet (insertion
  // order), bukan urutan Tanggal/Waktu yang sebenarnya.
  result.sort((a, b) => {
    if (a.iso_tanggal !== b.iso_tanggal) return b.iso_tanggal.localeCompare(a.iso_tanggal);
    const waktuMulaiA = (a.waktu || '').split(' - ')[0];
    const waktuMulaiB = (b.waktu || '').split(' - ')[0];
    return waktuMulaiB.localeCompare(waktuMulaiA);
  });

  return result;
}

/**
 * getJurnalGuruWaliUntukCetak(tglMulai, tglSampai)
 * Sumber data untuk fitur Cetak Jurnal Guru Wali (preview + cetak/PDF) —
 * dipisah dari getRiwayatJurnalGuruWali() (yang dipakai tabel Riwayat di
 * layar) supaya rentang tanggal cetak bisa dipilih bebas, bukan cuma
 * mengikuti filter Bulan/Fokus yang sedang aktif di layar. Pola & bentuk
 * hasil (foto sebagai array ID Drive, bukan URL) sengaja disamakan dengan
 * getJurnalUntukCetak() di Jurnal.js supaya template cetaknya bisa dibuat
 * konsisten.
 */
function getJurnalGuruWaliUntukCetak(tglMulai, tglSampai){
  const auth    = getAuth();
  const fDari   = tglMulai  ? new Date(tglMulai  + 'T00:00:00') : null;
  const fSampai = tglSampai ? new Date(tglSampai + 'T23:59:59') : null;

  const setting     = getSetting();
  const activeTahun = setting.tahun_pelajaran || '';

  const sh   = ensureJurnalGuruWaliSheet_();
  const data = getSheetValuesCached_('JURNAL_GURU_WALI', sh);
  const tz   = Session.getScriptTimeZone();

  let totalSiswaBinaan = 0;
  try { totalSiswaBinaan = (getSiswaBinaan(1, 1) || {}).total || 0; } catch (e) { /* fail-soft */ }

  const matchIdx = [];
  for(let i = 1; i < data.length; i++){
    if(String(data[i][9] || '').toLowerCase().trim() !== auth.email) continue;
    const rowTahun = String(data[i][11] || '').trim();
    if(activeTahun && rowTahun && rowTahun !== activeTahun) continue;
    const tgl = data[i][1] ? new Date(data[i][1]) : null;
    if(!tgl) continue;
    if(fDari   && tgl < fDari)   continue;
    if(fSampai && tgl > fSampai) continue;
    matchIdx.push(i);
  }

  matchIdx.sort((a, b) => {
    const tglA = new Date(data[a][1]).getTime();
    const tglB = new Date(data[b][1]).getTime();
    if(tglA !== tglB) return tglA - tglB;
    return String(data[a][3] || '').localeCompare(String(data[b][3] || ''));
  });

  return matchIdx.map(function(i){
    const row     = data[i];
    const tgl     = row[1] ? new Date(row[1]) : null;
    const hariStr = String(row[2] || '');
    const tglFmt  = tgl ? _tanggalIndo_(tgl, tz) : '-';
    const dokumentasi = String(row[8] || '-');
    const fotoIds = (dokumentasi && dokumentasi !== '-')
      ? dokumentasi.split(',').map(function(u){
          const m = String(u).trim().match(/[?&]id=([\w-]+)/);
          return m ? m[1] : '';
        }).filter(Boolean)
      : [];
    return {
      tanggal           : hariStr ? hariStr + ', ' + tglFmt : tglFmt,
      waktu             : String(row[3]  || '-'),
      fokus_pendampingan: String(row[4]  || '-'),
      topik_pendampingan: String(row[5]  || '-'),
      catatan           : String(row[6]  || '-'),
      tindak_lanjut     : String(row[7]  || '-'),
      tipe              : String(row[12] || 'individu'),
      nama_siswa        : String(row[14] || ''),
      pihak             : String(row[15] || ''),
      total_siswa_binaan: totalSiswaBinaan,
      foto              : fotoIds
    };
  });
}

function hapusJurnalGuruWali(id){

  assertLicenseActive();

  const auth = getAuth();
  const sh   = ensureJurnalGuruWaliSheet_();
  const rows = sh.getDataRange().getValues();

  for(let i = 1; i < rows.length; i++){
    if(String(rows[i][0]) !== String(id)) continue;

    const owner = String(rows[i][9] || '').toLowerCase().trim();
    if(auth.role !== 'superadmin' && owner !== auth.email){
      throw new Error('AKSES_DITOLAK');
    }

    sh.deleteRow(i + 1);
    logAudit('HAPUS_JURNAL_WALI', auth.email, id);
    invalidateCache_('JURNAL_GURU_WALI');
    return true;
  }

  throw new Error('Jurnal tidak ditemukan');
}

function _arsipWaliCacheKey_(email, tahun) {
  return 'ARSIP_WALI_' + String(email || '').replace(/[^a-z0-9]/gi, '_') + '_' + String(tahun || '').replace(/[^a-z0-9]/gi, '_');
}

/**
 * getStatusArsipJurnalWali()
 * Pengecekan "sudah diarsip?" ini butuh 2-3 panggilan DriveApp berantai
 * (getFoldersByName -> getFoldersByName -> getFilesByName) — pencarian
 * berbasis nama di Drive jauh lebih lambat dibanding baca Sheets, dan
 * kalau ini nyangkut di kartu Arsip Jurnal Pendampingan setiap kali tab
 * Guru Wali dibuka (sering dipanggil bersamaan dengan beberapa google.
 * script.run lain), terasa seperti macet lama padahal cuma lambat.
 * Status ini jarang berubah (cuma berubah begitu guru benar-benar
 * mengarsip), jadi di-cache 5 menit — arsipJurnalGuruWali() membersihkan
 * cache-nya begitu berhasil supaya statusnya langsung update. Pembacaan
 * sheet JURNAL_GURU_WALI di bawah (untuk hitung tahunSet) juga lewat
 * getSheetValuesCached_() — sheet ini dipakai bersama semua guru wali di
 * sekolah jadi bisa besar, jangan baca ulang tiap kali tab dibuka.
 */
function getStatusArsipJurnalWali(){
  const auth        = getAuth();
  const setting     = getSetting();
  const activeTahun = setting.tahun_pelajaran || '';
  const email       = auth.email;
  const safeEmail   = email.replace(/[@.]/g,'_');

  const sh   = ensureJurnalGuruWaliSheet_();
  const data = getSheetValuesCached_('JURNAL_GURU_WALI', sh);

  const tahunSet = new Set();
  for(let i = 1; i < data.length; i++){
    if(String(data[i][9]||'').toLowerCase().trim() !== email) continue;
    const t = String(data[i][11]||'').trim();
    if(t) tahunSet.add(t);
  }

  let sudahArsip = false;
  const cache = CacheService.getScriptCache();
  const cacheKey = _arsipWaliCacheKey_(email, activeTahun);
  const cached = activeTahun ? cache.get(cacheKey) : null;

  if (cached !== null) {
    sudahArsip = cached === '1';
  } else {
    try{
      const rootIt = DriveApp.getFoldersByName('JURNAL_ARSIP');
      if(activeTahun && rootIt.hasNext()){
        const guruIt = rootIt.next().getFoldersByName(safeEmail);
        if(guruIt.hasNext()){
          const safeTahun = activeTahun.replace(/[\/\\:*?\[\]]/g,'-');
          const f = guruIt.next().getFilesByName('JURNAL_WALI_'+safeTahun+'.xlsx');
          if(f.hasNext()) sudahArsip = true;
        }
      }
    }catch(e){ console.error('[JGD] cek arsip wali:', e.message||e); }
    if (activeTahun) cache.put(cacheKey, sudahArsip ? '1' : '0', 300);
  }

  const tahunList = Array.from(tahunSet).sort();
  return {
    activeTahun,
    totalTahun: tahunSet.size,
    tahunList,
    sudahArsip,
    perluArsip: tahunSet.size >= 3
  };
}

function arsipJurnalGuruWali(){
  assertLicenseActive();
  const auth    = getAuth();
  const setting = getSetting();
  const tahun   = setting.tahun_pelajaran;
  const email   = auth.email;
  const tz      = Session.getScriptTimeZone();

  if(!tahun) throw new Error('Tahun pelajaran belum diset');

  const sh   = ensureJurnalGuruWaliSheet_();
  const data = sh.getDataRange().getValues();

  const toArchive = [];
  for(let i = 1; i < data.length; i++){
    if(String(data[i][9]||'').toLowerCase().trim() !== email) continue;
    const rowTahun = String(data[i][11]||'').trim() || tahun;
    if(rowTahun !== tahun) continue;
    toArchive.push({ rowIdx: i, row: data[i] });
  }

  if(toArchive.length === 0)
    throw new Error('Tidak ada jurnal guru wali untuk tahun ' + tahun);

  const safeTahun = tahun.replace(/[\/\\:*?\[\]]/g,'-');
  const tempSS    = SpreadsheetApp.create('TEMP_ARSIP_WALI_' + safeTahun);
  const tempId    = tempSS.getId();

  try{
    const sh2 = tempSS.getActiveSheet();
    sh2.setName('Jurnal_Guru_Wali');
    sh2.getRange('A1').setValue('REKAP JURNAL GURU WALI \u2013 ' + tahun)
      .setFontSize(13).setFontWeight('bold');
    sh2.getRange('A2').setValue(
      'Guru: '+(setting.nama_guru||email)+' | NIP: '+(setting.nip_guru||'-'));
    sh2.getRange('A4:L4').setValues([[
      'No','Tanggal','Hari','Waktu','Fokus Pendampingan',
      'Topik Pendampingan','Catatan','Tindak Lanjut','Dokumentasi','NIP','Siswa','Pihak Dilibatkan'
    ]]).setFontWeight('bold').setBackground('#7c3aed').setFontColor('#fff');
    toArchive.forEach((item, i) => {
      const r   = item.row;
      const tgl = r[1] ? Utilities.formatDate(new Date(r[1]), tz, 'dd/MM/yyyy') : '-';
      sh2.getRange(5+i, 1, 1, 12).setValues([[
        i+1, tgl, r[2]||'-', r[3]||'-', r[4]||'-',
        r[5]||'-', r[6]||'-', r[7]||'-', r[8]||'-', r[10]||'-', r[14]||'-', r[15]||'-'
      ]]);
    });
    if(toArchive.length > 0){
      sh2.getRange('A4:L'+(4+toArchive.length)).setBorder(true,true,true,true,true,true);
      sh2.getRange('A5:L'+(4+toArchive.length)).setWrap(true).setVerticalAlignment('top');
    }
    SpreadsheetApp.flush();

    const xlsBlob = _spreadsheetKeXlsx_(tempId, 'JURNAL_WALI_'+safeTahun+'.xlsx');

    const rootArsip = DriveApp.getFoldersByName('JURNAL_ARSIP').hasNext()
      ? DriveApp.getFoldersByName('JURNAL_ARSIP').next()
      : DriveApp.createFolder('JURNAL_ARSIP');
    const safeEmail  = email.replace(/[@.]/g,'_');
    const guruFolder = rootArsip.getFoldersByName(safeEmail).hasNext()
      ? rootArsip.getFoldersByName(safeEmail).next()
      : rootArsip.createFolder(safeEmail);
    const xlsFile = guruFolder.createFile(xlsBlob);
    xlsFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  }finally{
    try{ DriveApp.getFileById(tempId).setTrashed(true); }catch(e){}
  }

  for(let i = toArchive.length - 1; i >= 0; i--){
    sh.deleteRow(toArchive[i].rowIdx + 1);
  }

  try { CacheService.getScriptCache().remove(_arsipWaliCacheKey_(email, tahun)); } catch(e) {}
  invalidateCache_('JURNAL_GURU_WALI');

  logAudit('ARSIP_JURNAL_WALI', email, tahun + ' | ' + toArchive.length + ' entri');
  return { success: true, tahun, jumlah: toArchive.length };
}

/**
 * getKelasUntukImportBinaan()
 * Daftar kelas milik guru ini dari Data Siswa (sheet SISWA) di tahun ajaran
 * aktif — supaya wali kelas bisa AMBIL siswa binaan langsung dari roster
 * yang sudah diupload di tab Setting, tanpa download template & upload
 * ulang CSV yang sama.
 */
function getKelasUntukImportBinaan(){
  const auth = getAuth();
  if(auth.role !== 'admin' && auth.role !== 'superadmin'){
    throw new Error('AKSES_DITOLAK');
  }
  const sh = sheet('SISWA');
  if(!sh) return [];

  const email = String(auth.email || '').toLowerCase().trim();
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data = getSheetCached('SISWA', 120);

  const kelasPeriode = new Set();
  const kelasSemua = new Set();
  for(let i = 1; i < data.length; i++){
    const owner = String(data[i][5] || '').toLowerCase().trim();
    if(owner !== email) continue;
    const kelas = String(data[i][0] || '').trim();
    if(!kelas || kelas.toUpperCase() === 'ALUMNI') continue;
    kelasSemua.add(kelas);
    if(_siswaRowMatchesPeriode_(data[i], tahunAktif)) kelasPeriode.add(kelas);
  }

  // Kalau tidak ada kelas yang cocok persis tahun ajaran aktif (mis. data
  // sempat diimport saat tahun aktif berbeda dari sekarang), tetap
  // tampilkan semua kelas milik guru ini — lebih baik guru bisa memilih
  // daripada dropdown kosong tanpa penjelasan.
  const result = kelasPeriode.size ? kelasPeriode : kelasSemua;
  return Array.from(result).sort();
}

/**
 * getSiswaUntukImportBinaan(kelas)
 * Daftar siswa di satu kelas (dari sheet SISWA, tahun ajaran aktif) untuk
 * dipilih sebagai siswa binaan. TIDAK dibatasi 20 di sini — batas 20 siswa
 * binaan baru ditegakkan saat disimpan lewat importSiswaBinaan(), supaya
 * user yang bisa memilih sendiri siswa mana kalau kelasnya lebih dari 20.
 */
function getSiswaUntukImportBinaan(kelas){
  const auth = getAuth();
  if(auth.role !== 'admin' && auth.role !== 'superadmin'){
    throw new Error('AKSES_DITOLAK');
  }
  const sh = sheet('SISWA');
  if(!sh) return [];

  const email = String(auth.email || '').toLowerCase().trim();
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const data = sh.getDataRange().getValues();

  const scopedPeriode = [];
  const scopedSemua = [];
  for(let i = 1; i < data.length; i++){
    const owner = String(data[i][5] || '').toLowerCase().trim();
    if(owner !== email) continue;
    if(String(data[i][0] || '').trim() !== String(kelas || '').trim()) continue;
    const item = {
      nis     : String(data[i][2] || ''),
      nama    : String(data[i][3] || ''),
      kelas   : String(data[i][0] || ''),
      no_absen: String(data[i][1] || ''),
      jk      : String(data[i][4] || '')
    };
    if(_siswaNonaktif_(data[i])) continue;
    scopedSemua.push(item);
    if(_siswaRowMatchesPeriode_(data[i], tahunAktif)) scopedPeriode.push(item);
  }

  // Sama seperti getKelasUntukImportBinaan() — kalau tidak ada yang cocok
  // tahun aktif, tampilkan semua siswa di kelas ini milik guru daripada
  // daftar kosong.
  const result = scopedPeriode.length ? scopedPeriode : scopedSemua;
  return result.sort(function(a, b){ return String(a.nama).localeCompare(String(b.nama)); });
}

function importSiswaBinaan(rows){

  assertLicenseActive();

  const auth  = getAuth();
  if(auth.role !== 'admin' && auth.role !== 'superadmin'){
    throw new Error('AKSES_DITOLAK');
  }

  if(!Array.isArray(rows) || rows.length === 0){
    throw new Error('Data siswa kosong');
  }

  const valid = rows.filter(r => r.nama_siswa && String(r.nama_siswa).trim());

  if(valid.length === 0){
    throw new Error('Tidak ada data valid yang bisa diimport');
  }

  if(valid.length > 20){
    throw new Error(
      'Maksimal 20 siswa binaan. Anda mencoba import ' + valid.length + ' siswa.'
    );
  }

  const sh    = ensureSiswaBinaanSheet_();
  const colIdx= _siswaBinaanColIdx_(sh);
  const tIdx  = colIdx.tahun_pelajaran;
  const numCols = sh.getLastColumn();
  const data  = sh.getDataRange().getValues();
  const email = auth.email;
  const tahunAktif = getSetting().tahun_pelajaran || '';

  // Hanya hapus baris guru ini di TAHUN AJARAN AKTIF yang sama — riwayat
  // siswa binaan tahun-tahun sebelumnya (mis. saat siswa masih kelas 7/8)
  // tetap utuh, tidak ikut terhapus setiap kali import ulang/tahun baru.
  // Baris lama tanpa tahun_pelajaran (sebelum migrasi ini) dianggap milik
  // periode manapun sehingga tetap ikut ter-replace seperti perilaku lama.
  for(let i = data.length - 1; i >= 1; i--){
    const guruWali = String(data[i][4] || '').toLowerCase().trim();
    if(guruWali !== email) continue;
    const rowTahun = String(data[i][tIdx] || '').trim();
    if(rowTahun && tahunAktif && rowTahun !== tahunAktif) continue;
    sh.deleteRow(i + 1);
  }

  const now = new Date();
  const newRows = valid.map((r, idx) => {
    const id = now.getTime().toString() + idx;
    const row = new Array(numCols).fill('');
    row[colIdx.id]           = id;
    row[colIdx.nama_siswa]   = String(r.nama_siswa || '').trim();
    row[colIdx.nis]          = String(r.nis || '').trim();
    row[colIdx.kelas]        = String(r.kelas || '').trim();
    row[colIdx.guru_wali]    = email;
    row[colIdx.tahun_masuk]  = String(r.tahun_masuk || '').trim();
    row[colIdx.status]       = String(r.status || 'aktif').trim().toLowerCase();
    row[tIdx]                = tahunAktif;
    // Kolom opsional tambahan — sejajar dengan Data Siswa, boleh kosong.
    SISWA_BINAAN_OPTIONAL_COLS_.forEach(function(col){
      if (colIdx[col] !== undefined) row[colIdx[col]] = String(r[col] || '').trim();
    });
    return row;
  });

  if (newRows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, newRows.length, numCols).setNumberFormat('@').setValues(newRows);
  }

  logAudit('IMPORT_SISWA_BINAAN', email, valid.length + ' siswa | tahun=' + tahunAktif);
  invalidateCache_('SISWA_BINAAN');

  return { status: true, imported: valid.length };
}

/**
 * promoteSiswaBinaan(payload)
 * Naikkan kelas siswa binaan ke tahun ajaran baru TANPA upload ulang dan
 * TANPA menghapus riwayat tahun-tahun sebelumnya — setiap tahun ajaran
 * punya barisnya sendiri (dibedakan kolom tahun_pelajaran), jadi histori
 * "siswa ini kelas 7 di tahun X, kelas 8 di tahun Y, kelas 9 di tahun Z"
 * tetap tersimpan dan bisa dilihat lewat getRiwayatKelasSiswaBinaan().
 */
function promoteSiswaBinaan(payload){
  assertLicenseActive();
  const auth = getAuth();
  if(auth.role !== 'admin' && auth.role !== 'superadmin'){
    throw new Error('AKSES_DITOLAK');
  }

  payload = payload || {};
  const fromTahun = String(payload.from_tahun || '').trim();
  const toTahun   = String(payload.to_tahun || '').trim();
  const mapping   = Array.isArray(payload.mapping) ? payload.mapping : [];
  if(!fromTahun || !toTahun) throw new Error('Tahun lama dan tahun baru wajib diisi');
  if(fromTahun === toTahun) throw new Error('Tahun lama dan tahun baru tidak boleh sama');
  if(!mapping.length) return { success: true, processed: 0 };

  const mapObj = {};
  mapping.forEach(function(m){
    const from = String(m.from || '').trim();
    const to   = String(m.to || '').trim();
    if(from && to) mapObj[from] = to;
  });

  const email   = String(auth.email || '').toLowerCase().trim();
  const sh      = ensureSiswaBinaanSheet_();
  const colIdx  = _siswaBinaanColIdx_(sh);
  const tIdx    = colIdx.tahun_pelajaran;
  const numCols = sh.getLastColumn();

  // Hapus dulu baris guru ini di tahun TUJUAN — idempoten kalau promosi
  // ini sampai dijalankan dua kali untuk periode yang sama.
  let data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(String(data[i][4] || '').toLowerCase().trim() !== email) continue;
    if(String(data[i][tIdx] || '').trim() !== toTahun) continue;
    sh.deleteRow(i + 1);
  }

  data = sh.getDataRange().getValues();
  const now = new Date();
  let processed = 0;
  let lulus = 0;
  const newRows = [];
  for(let i = 1; i < data.length; i++){
    if(String(data[i][4] || '').toLowerCase().trim() !== email) continue;
    if(String(data[i][tIdx] || '').trim() !== fromTahun) continue;
    if(String(data[i][6] || '').toLowerCase().trim() === 'nonaktif') continue;

    const kelasLama = String(data[i][3] || '').trim();
    const kelasBaru = mapObj[kelasLama];
    if(!kelasBaru) continue;

    if(String(kelasBaru).toUpperCase() === 'ALUMNI'){
      lulus++;
      continue; // lulus — tidak dibawa ke tahun baru, riwayat lama tetap ada
    }

    // Salin baris lama apa adanya (termasuk kolom opsional: jk, ttl,
    // alamat, orang_tua, kontak — data ini tidak berubah antar tahun),
    // lalu timpa field yang memang berubah saat naik kelas.
    const row = data[i].slice(0, numCols);
    while (row.length < numCols) row.push('');
    row[colIdx.id]     = now.getTime().toString() + processed;
    row[colIdx.kelas]  = kelasBaru;
    row[colIdx.status] = 'aktif';
    row[tIdx]           = toTahun;
    newRows.push(row);
    processed++;
  }

  if (newRows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, newRows.length, numCols).setNumberFormat('@').setValues(newRows);
  }

  logAudit('PROMOSI_SISWA_BINAAN', email, fromTahun + ' -> ' + toTahun + ' | naik=' + processed + ' | lulus=' + lulus);
  invalidateCache_('SISWA_BINAAN');
  return { success: true, processed: processed, lulus: lulus };
}

/**
 * getRiwayatKelasSiswaBinaan(nis)
 * Riwayat kelas SATU siswa binaan di semua tahun ajaran yang tercatat
 * (guru wali yang login) — mis. "kelas 7 (2024/2025) → kelas 8
 * (2025/2026) → kelas 9 (2026/2027)". Berlaku untuk jenjang manapun
 * (SD/SMP/SMA/SMK) karena nilai kelas murni teks bebas.
 */
function getRiwayatKelasSiswaBinaan(nis){
  const auth  = getAuth();
  const email = String(auth.email || '').toLowerCase().trim();
  const nisNorm = String(nis || '').trim();
  if(!nisNorm) return [];

  const sh   = ensureSiswaBinaanSheet_();
  const tIdx = _siswaBinaanTahunColIdx_(sh);
  const data = getSheetValuesCached_('SISWA_BINAAN', sh);

  const result = [];
  for(let i = 1; i < data.length; i++){
    if(String(data[i][2] || '').trim() !== nisNorm) continue;
    if(String(data[i][4] || '').toLowerCase().trim() !== email) continue;
    result.push({
      tahun_pelajaran: String(data[i][tIdx] || '').trim() || '-',
      kelas: String(data[i][3] || ''),
      status: String(data[i][6] || 'aktif')
    });
  }
  result.sort(function(a, b){ return String(a.tahun_pelajaran).localeCompare(String(b.tahun_pelajaran)); });
  return result;
}

/**
 * getKelasSiswaBinaan() — Ambil daftar kelas unik dari siswa binaan guru ini
 * di tahun ajaran AKTIF. Dipakai di tab Catatan Siswa agar hanya menampilkan
 * kelas siswa binaan.
 */
function getKelasSiswaBinaan(){
  const auth  = getAuth();
  const email = String(auth.email || '').toLowerCase().trim();
  const sh    = ensureSiswaBinaanSheet_();
  const tIdx  = _siswaBinaanTahunColIdx_(sh);
  const data  = getSheetValuesCached_('SISWA_BINAAN', sh);
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const kelasSet = {};
  for(let i = 1; i < data.length; i++){
    if(String(data[i][4] || '').toLowerCase().trim() !== email) continue;
    if(String(data[i][6] || '').toLowerCase().trim() === 'nonaktif') continue;
    const rowTahun = String(data[i][tIdx] || '').trim();
    if(rowTahun && tahunAktif && rowTahun !== tahunAktif) continue;
    const k = String(data[i][3] || '').trim();
    if(k) kelasSet[k] = true;
  }
  return Object.keys(kelasSet).sort();
}

/**
 * getSiswaBinaanByKelas(kelas) — Ambil daftar siswa binaan untuk kelas
 * tertentu di tahun ajaran AKTIF. Dipakai di form Catatan Siswa (menggantikan
 * getSiswaByKelas untuk guru wali).
 */
function getSiswaBinaanByKelas(kelas){
  const auth  = getAuth();
  const email = String(auth.email || '').toLowerCase().trim();
  const sh    = ensureSiswaBinaanSheet_();
  const tIdx  = _siswaBinaanTahunColIdx_(sh);
  const data  = getSheetValuesCached_('SISWA_BINAAN', sh);
  const tahunAktif = getSetting().tahun_pelajaran || '';
  const result = [];
  for(let i = 1; i < data.length; i++){
    if(String(data[i][4] || '').toLowerCase().trim() !== email) continue;
    if(String(data[i][6] || '').toLowerCase().trim() === 'nonaktif') continue;
    if(kelas && String(data[i][3] || '').trim() !== String(kelas)) continue;
    const rowTahun = String(data[i][tIdx] || '').trim();
    if(rowTahun && tahunAktif && rowTahun !== tahunAktif) continue;
    result.push({
      nis  : String(data[i][2] || ''),
      nama : String(data[i][1] || ''),
      kelas: String(data[i][3] || '')
    });
  }
  return result;
}
