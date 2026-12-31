/**
 * SuperAdmin.js — Fitur Khusus SuperAdmin
 * Dipecah dari Code.js untuk kemudahan pemeliharaan.
 */

function getSuperAdminDashboard(){
  const users = sheet('USERS').getDataRange().getValues().slice(1);
  const jurnal = sheet('JURNAL').getDataRange().getValues().slice(1);

  return {
    totalUser: users.length,
    guruAktif: users.filter(u=>u[2]==='active').length,
    guruNonaktif: users.filter(u=>u[2]!=='active').length,
    totalJurnal: jurnal.length,
    totalKelas: [...new Set(jurnal.map(r=>r[2]))].length
  };
}

function getStatistikGlobal(){
  if(!isSuperAdmin()) throw new Error('Akses ditolak');

  const jurnalData = sheet('JURNAL').getDataRange().getValues().slice(1);
  const settingData = sheet('SETTING').getDataRange().getValues();
  const tz = Session.getScriptTimeZone();

  const nameMap = {};
  if(settingData.length > 1){
    const hdr = settingData[0].map(h => String(h).toLowerCase().trim());
    const emailIdx = hdr.indexOf('email');
    const namaIdx  = hdr.indexOf('guru');
    settingData.slice(1).forEach(r => {
      const e = String(r[emailIdx] || '').toLowerCase().trim();
      if(e) nameMap[e] = String(r[namaIdx] || '');
    });
  }

  const map = {};
  jurnalData.forEach(r => {
    const e = String(r[12] || '').toLowerCase().trim();
    if(!e) return;
    if(!map[e]) map[e] = { kelas: new Set(), count: 0, last: null };
    map[e].count++;
    if(r[2]) map[e].kelas.add(String(r[2]));
    const d = r[1] ? new Date(r[1]) : null;
    if(d && (!map[e].last || d > map[e].last)) map[e].last = d;
  });

  const perGuru = Object.keys(map).map((e, i) => ({
    no          : i + 1,
    email       : e,
    nama_guru   : nameMap[e] || '-',
    totalJurnal : map[e].count,
    totalKelas  : map[e].kelas.size,
    lastActivity: map[e].last
      ? Utilities.formatDate(map[e].last, tz, 'dd/MM/yyyy')
      : '-'
  }));

  perGuru.sort((a, b) => b.totalJurnal - a.totalJurnal);
  perGuru.forEach((g, i) => g.no = i + 1);

  return {
    perGuru,
    ringkasan: {
      totalGuru: perGuru.length,
      guruAktif: perGuru.filter(function(g) { return g.totalJurnal > 0; }).length,
      topGuru: perGuru.slice(0, 5)
    }
  };
}

function getDaftarArsip(){
  const auth = getAuth();
  const result = [];
  try{
    const root = _getArsipRootFolder_();
    const safeEmail = auth.email.replace(/[@.]/g, '_');
    const guruIt = root.getFoldersByName(safeEmail);
    if(!guruIt.hasNext()) return result;
    const guruFolder = guruIt.next();

    const subIt = guruFolder.getFolders();
    while(subIt.hasNext()){
      const tahunFolder = subIt.next();
      const tahunName   = tahunFolder.getName();
      const filesIt = tahunFolder.getFiles();
      while(filesIt.hasNext()){
        const f = filesIt.next();
        result.push({ tahun: tahunName, nama: f.getName(), url: f.getDownloadUrl() });
      }
    }

    const directIt = guruFolder.getFiles();
    while(directIt.hasNext()){
      const f = directIt.next();
      const name = f.getName();
      let tahun = name.replace(safeEmail+'_','').replace(/\.\w+$/,'');
      if(tahun.startsWith('JURNAL_WALI_')) tahun = tahun.replace('JURNAL_WALI_','');
      result.push({ tahun, nama: name, url: f.getDownloadUrl() });
    }
  }catch(e){ console.error('[JGD] getDaftarArsip:', e.message||e); }
  result.sort((a,b) => b.tahun.localeCompare(a.tahun));
  return result;
}

function getDaftarArsipSemuaUser(){
  if(!isSuperAdmin()) throw new Error('Akses ditolak');
  const result = [];
  try{
    const root = DriveApp.getFoldersByName('JURNAL_ARSIP');
    if(!root.hasNext()) return result;
    const subfolders = root.next().getFolders();
    while(subfolders.hasNext()){
      const folder = subfolders.next();
      const safeEmail = folder.getName();
      const email = safeEmail.replace(/_([^_]+)$/, (m, p) => '@' + p).replace(/_/g, '.');
      const files = folder.getFiles();
      while(files.hasNext()){
        const f = files.next();
        const name = f.getName();
        const tahun = name.replace(safeEmail + '_', '').replace('.zip', '');
        result.push({ email: safeEmail, tahun, url: f.getDownloadUrl() });
      }
    }
  }catch(e){ console.error('[JGD] getDaftarArsipSemuaUser:', e.message||e); }
  return result.reverse();
}

function backupSemesterToSheet(){
  assertLicenseActive();
  const auth    = getAuth();
  const setting = getSetting();
  const tahun   = setting.tahun_pelajaran || '-';
  const semester= setting.semester || '-';
  const email   = auth.email;
  const now     = new Date();
  const tz      = Session.getScriptTimeZone();

  const jurnalData = sheet('JURNAL').getDataRange().getValues().slice(1);
  const filtered = jurnalData.filter(r => r[12] === email && _jurnalCocokPeriode_(r, setting.tahun_pelajaran, setting.semester));

  if(filtered.length === 0){
    throw new Error('Tidak ada jurnal untuk dibackup semester ini');
  }

  const ss  = getSpreadsheet_();
  const sheetName = 'ARSIP';
  let archiveSh = ss.getSheetByName(sheetName);
  if(!archiveSh){
    archiveSh = ss.insertSheet(sheetName);
    archiveSh.appendRow([
      'backup_time','email_guru','tahun','semester',
      'tanggal','kelas','materi','jumlah_siswa'
    ]);
  }

  const backupTime = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  // Satu semester bisa 60-100+ jurnal — dulu appendRow() satu-satu per
  // baris, sekarang satu setValues() untuk semuanya sekaligus.
  const archiveRows = filtered.map(r => {
    const tgl = r[1] ? Utilities.formatDate(new Date(r[1]), tz, 'yyyy-MM-dd') : '-';
    return [backupTime, email, tahun, semester, tgl, r[2]||'-', r[5]||'-', r[11]||0];
  });
  archiveSh.getRange(archiveSh.getLastRow() + 1, 1, archiveRows.length, 8).setValues(archiveRows);

  logAudit('BACKUP_SEMESTER', email, semester + ' ' + tahun + ' (' + filtered.length + ' jurnal)');
  return { status: true, backed: filtered.length, semester, tahun };
}

function getAuditByEmail(email) {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  const sh = sheet('AUDIT_LOG');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  email = String(email).toLowerCase().trim();
  const rows = data.slice(1).filter(r =>
    String(r[1] || '').toLowerCase().trim() === email ||
    String(r[3] || '').toLowerCase().trim() === email
  );
  return rows.slice(-100).reverse().map(r => ({
    waktu : r[0] ? Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : '-',
    action: r[2] || '-',
    detail: r[4] || '-'
  }));
}

/**
 * _spreadsheetKeXlsx_(id, nama)
 * File Google Sheets → blob Excel asli. File.getBlob() untuk Google Sheets
 * menghasilkan PDF, jadi harus lewat endpoint export. Melempar error kalau
 * hasilnya bukan Excel, supaya pemanggil tidak lanjut menghapus data.
 */
function _spreadsheetKeXlsx_(id, nama){
  const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  const bytes = res.getResponseCode() === 200 ? res.getContent() : [];
  if(!(bytes.length > 4 && bytes[0] === 80 && bytes[1] === 75))
    throw new Error('File Excel arsip gagal dibuat (kode ' + res.getResponseCode() + '). Tidak ada data yang dihapus, coba lagi.');
  return Utilities.newBlob(bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', nama);
}

/**
 * arsipSemester(tahun, semester, dari, sampai)
 * dari/sampai (yyyy-MM-dd, boleh kosong) dipilih guru. Kalau ada jurnal semester itu di luar
 * rentangnya, nama berkas memuat tanggalnya supaya arsip satu semester penuh tidak tertimpa.
 * Simpan salinan Excel satu semester (jurnal, absensi, siswa tidak hadir, nilai
 * rapor) milik guru yang login ke Drive. TIDAK menghapus/mengubah data apa pun:
 * semester berikutnya mulai dari 0 karena semua hitungan memakai semester aktif.
 */
function arsipSemester(tahun, semester, dari, sampai){
  assertLicenseActive();
  const auth    = getAuth();
  const email   = auth.email;
  const setting = getSetting();
  const tz      = Session.getScriptTimeZone();
  tahun    = String(tahun || '').trim();
  semester = _semesterJurnal_(semester);
  if(!tahun || !semester) throw new Error('Pilih semester yang akan diarsipkan');

  dari   = String(dari || '').trim();
  sampai = String(sampai || '').trim();
  [dari, sampai].forEach(t => { if(t && !/^\d{4}-\d{2}-\d{2}$/.test(t)) throw new Error('Tanggal arsip tidak valid'); });
  if(dari && sampai && sampai < dari) throw new Error('Sampai Tanggal tidak boleh sebelum Dari Tanggal');

  const semua = sheet('JURNAL').getDataRange().getValues().slice(1)
    .filter(r => String(r[12] || '').toLowerCase().trim() === email && _jurnalCocokPeriode_(r, tahun, semester))
    .sort((a, b) => new Date(a[1]) - new Date(b[1]));
  if(!semua.length) throw new Error('Belum ada jurnal untuk semester ' + semester + ' ' + tahun);
  const jurnal = semua.filter(r => { const t = _tglJurnalISO_(r[1]); return (!dari || t >= dari) && (!sampai || t <= sampai); });
  if(!jurnal.length) throw new Error('Tidak ada jurnal semester ' + semester + ' ' + tahun + ' pada tanggal itu');
  const sebagian = jurnal.length < semua.length;
  const tglId = t => t.split('-').reverse().join('-');
  const rentang = sebagian ? ' ' + tglId(dari || _tglJurnalISO_(jurnal[0][1])) + ' sd ' + tglId(sampai || _tglJurnalISO_(jurnal[jurnal.length - 1][1])) : '';

  const perId = {};
  jurnal.forEach(r => { perId[String(r[0])] = r; });
  const absMap = {};
  const tidakHadir = [];
  const ket = { S: 'Sakit', I: 'Izin', A: 'Alpha' };
  const master = getMasterSiswaMapByNis_(); // sekali baca untuk semua nama
  const namaSiswa = nis => { const m = master[String(nis || '').trim()]; return m ? m.nama : String(nis || '-'); };
  sheet('ABSENSI').getDataRange().getValues().slice(1).forEach(a => {
    const j = perId[String(a[0])];
    if(!j) return;
    (absMap[String(a[0])] = absMap[String(a[0])] || []).push(a);
    if(ket[a[3]]) tidakHadir.push([Utilities.formatDate(new Date(j[1]), tz, 'dd/MM/yyyy'), j[2], String(a[2]), namaSiswa(a[2]), ket[a[3]]]);
  });

  const nData = sheetNilai_().getDataRange().getValues();
  const h = nData[0].map(x => String(x || '').toLowerCase().trim());
  const ix = n => h.indexOf(n);
  const nilai = nData.slice(1).filter(r =>
    String(r[ix('owner_email')] || '').toLowerCase().trim() === email &&
    _tahunKey_(r[ix('tahun')]) === _tahunKey_(tahun) &&
    normalizeSemesterServer_(r[ix('semester')]) === semester
  ).map(r => [r[ix('kelas')], r[ix('mapel')], String(r[ix('nis')]), r[ix('nama_siswa')], r[ix('nilai_asli')], r[ix('nilai_akhir')]])
   .sort((a, b) => String(a[0]).localeCompare(String(b[0])) || String(a[3]).localeCompare(String(b[3])));

  const label    = tahun.replace(/[\/\\:*?\[\]]/g, '-') + ' ' + semester;
  const namaFile = 'Arsip ' + label + rentang + '.xlsx';
  const tempSS   = sheetBaru_('TEMP_ARSIP_' + label);
  let ukuran = 0;
  try{
    const s1 = tempSS.getActiveSheet().setName('Jurnal');
    fillArsipJurnalSheet_(s1, jurnal, semester.toUpperCase() + rentang, setting, tahun, tz);
    fillArsipAbsensiSheet_(tempSS.insertSheet('Absensi'), jurnal, semester.toUpperCase() + rentang, setting, tahun, tz, absMap);
    const tabel = function(nama, judul, rows){
      const s = tempSS.insertSheet(nama);
      s.getRange(1, 1, 1, judul.length).setValues([judul]).setFontWeight('bold').setBackground('#0f5b4a').setFontColor('#ffffff');
      if(rows.length) s.getRange(2, 1, rows.length, judul.length).setValues(rows);
      s.setFrozenRows(1);
    };
    tabel('Siswa Tidak Hadir', ['Tanggal','Kelas','NIS','Nama Siswa','Keterangan'], tidakHadir);
    tabel('Nilai Rapor', ['Kelas','Mapel','NIS','Nama Siswa','Nilai Akhir Murni','Nilai Rapor'], nilai);
    SpreadsheetApp.flush();
    const blob = _spreadsheetKeXlsx_(tempSS.getId(), namaFile);
    ukuran = blob.getBytes().length;

    const ambil = (induk, nama) => { const it = induk.getFoldersByName(nama); return it.hasNext() ? it.next() : privatkan_(induk.createFolder(nama)); };
    const folder = ambil(ambil(_getArsipRootFolder_(), email.replace(/[@.]/g, '_')), label);
    const lama = [];
    const itLama = folder.getFilesByName(namaFile);
    while(itLama.hasNext()) lama.push(itLama.next());
    privatkan_(folder.createFile(blob));
    // Arsip ulang: file lama dipindah ke Sampah Drive setelah yang baru jadi
    lama.forEach(f => { try{ f.setTrashed(true); }catch(e){} });
  }finally{
    try{ DriveApp.getFileById(tempSS.getId()).setTrashed(true); }catch(e){}
  }

  logAudit('ARSIP_SEMESTER', email, semester + ' ' + tahun + rentang + ' | ' + jurnal.length + ' jurnal | ' + nilai.length + ' nilai');
  return { success: true, tahun, semester, jurnal: jurnal.length, nilai: nilai.length, nama: namaFile, ukuran };
}

function arsipTahunPelajaran(){

  assertLicenseActive();

  const auth    = getAuth();
  const setting = getSetting();
  const tahun   = setting.tahun_pelajaran;
  const email   = auth.email;
  const tz      = Session.getScriptTimeZone();

  if(!tahun) throw new Error('Tahun pelajaran belum diset di pengaturan');

  const jurnalSheet = sheet('JURNAL');
  const absSheet    = sheet('ABSENSI');
  const jurnalData  = jurnalSheet.getDataRange().getValues();
  const absRaw      = absSheet ? absSheet.getDataRange().getValues() : [];

  const jurnalGanjil = [];
  const jurnalGenap  = [];
  const jurnalIdSet  = new Set();

  for(let i = 1; i < jurnalData.length; i++){
    const r = jurnalData[i];
    if(r[12] !== email) continue;
    const rowTahun = r[18] || tahun;
    if(rowTahun !== tahun) continue;
    jurnalIdSet.add(String(r[0]));
    const sem = String(r[13]||'').toLowerCase().trim();
    if(sem === 'genap' || sem === 'ii' || sem === '2')
      jurnalGenap.push(r);
    else
      jurnalGanjil.push(r);
  }

  if(jurnalIdSet.size === 0)
    throw new Error('Tidak ada jurnal untuk tahun pelajaran ' + tahun);

  const absMap = {};
  absRaw.slice(1).forEach(a => {
    const jid = String(a[0]);
    if(!jurnalIdSet.has(jid)) return;
    if(!absMap[jid]) absMap[jid] = [];
    absMap[jid].push(a);
  });

  const safeTahun = tahun.replace(/[\/\\:*?\[\]]/g, '-');
  const tempSS    = sheetBaru_('TEMP_ARSIP_' + safeTahun);
  const tempId    = tempSS.getId();

  try{
    const shJG = tempSS.getActiveSheet();
    shJG.setName('Jurnal_Ganjil');
    fillArsipJurnalSheet_(shJG, jurnalGanjil, 'GANJIL', setting, tahun, tz);

    const shAG = tempSS.insertSheet('Absensi_Ganjil');
    fillArsipAbsensiSheet_(shAG, jurnalGanjil, 'GANJIL', setting, tahun, tz, absMap);

    if(jurnalGenap.length > 0){
      const shJGn = tempSS.insertSheet('Jurnal_Genap');
      fillArsipJurnalSheet_(shJGn, jurnalGenap, 'GENAP', setting, tahun, tz);

      const shAGn = tempSS.insertSheet('Absensi_Genap');
      fillArsipAbsensiSheet_(shAGn, jurnalGenap, 'GENAP', setting, tahun, tz, absMap);
    }

    SpreadsheetApp.flush();

    const xlsBlob = _spreadsheetKeXlsx_(tempId, 'Rekap_' + safeTahun + '.xlsx');

    const rootArsip = _getArsipRootFolder_();
    const safeEmail   = email.replace(/[@.]/g, '_');
    const guruFolder  = rootArsip.getFoldersByName(safeEmail).hasNext()
      ? rootArsip.getFoldersByName(safeEmail).next()
      : privatkan_(rootArsip.createFolder(safeEmail));
    const tahunFolder = guruFolder.getFoldersByName(safeTahun).hasNext()
      ? guruFolder.getFoldersByName(safeTahun).next()
      : privatkan_(guruFolder.createFolder(safeTahun));

    privatkan_(tahunFolder.createFile(xlsBlob));

  }finally{
    try{ DriveApp.getFileById(tempId).setTrashed(true); }catch(e){}
  }

  const absAll = absSheet ? absSheet.getDataRange().getValues() : [];
  for(let i = absAll.length - 1; i >= 1; i--){
    if(jurnalIdSet.has(String(absAll[i][0]))) absSheet.deleteRow(i + 1);
  }

  // Sebelum jurnalnya dihapus: tahun siswa ditentukan dari jurnal/nilai yang ada
  _tandaiTahunSiswaLamaAman_(email);

  const jAll = jurnalSheet.getDataRange().getValues();
  for(let i = jAll.length - 1; i >= 1; i--){
    const r = jAll[i];
    if(r[12] !== email) continue;
    if((r[18] || tahun) === tahun) jurnalSheet.deleteRow(i + 1);
  }

  const settingSheet = sheet('SETTING');
  const settingData  = settingSheet.getDataRange().getValues();
  const hdr    = settingData[0].map(h => String(h).toLowerCase().trim());
  const tIdx   = hdr.indexOf('tahun');
  const semIdx = hdr.indexOf('semester');
  const lkIdx  = hdr.indexOf('lock_status');
  for(let i = 1; i < settingData.length; i++){
    if(String(settingData[i][0]).toLowerCase().trim() !== email) continue;
    if(tIdx   > -1) settingSheet.getRange(i+1, tIdx+1).setValue('');
    if(semIdx > -1) settingSheet.getRange(i+1, semIdx+1).setValue('');
    if(lkIdx  > -1) settingSheet.getRange(i+1, lkIdx+1).setValue('UNLOCK');
    break;
  }

  invalidateCache_('SETTING');
  invalidateCache_('JURNAL');
  invalidateCache_('ABSENSI');

  logAudit('ARSIP_TAHUN', email, tahun + ' | ' + jurnalIdSet.size + ' jurnal');

  return {
    success     : true,
    tahun,
    jumlahJurnal: jurnalIdSet.size
  };
}

function getStatusArsipTahunan(){

  const auth        = getAuth();
  const setting     = getSetting();
  const tahun       = setting.tahun_pelajaran;
  const email       = auth.email;
  const activeTahun = tahun || '';

  const jurnal = sheet('JURNAL').getDataRange().getValues().slice(1);

  let adaGanjil = false;
  let adaGenap  = false;

  jurnal.forEach(r => {
    if(r[12] !== email) return;
    if(activeTahun && r[18] && String(r[18]) !== activeTahun) return;
    const sem = String(r[13]||'').toLowerCase().trim();
    if(sem === 'ganjil' || sem === 'i'  || sem === '1') adaGanjil = true;
    if(sem === 'genap'  || sem === 'ii' || sem === '2') adaGenap  = true;
  });

  const safeEmail = email.replace(/[@.]/g,'_');
  const safeTahun = tahun ? tahun.replace(/[\/\\:*?\[\]]/g,'-') : '';
  let sudahArsip = false;

  try{
    const rootIt = _getArsipRootFolder_();
    const guruIt = rootIt.getFoldersByName(safeEmail);
    if(guruIt.hasNext()){
      const gf = guruIt.next();
      if(safeTahun && gf.getFoldersByName(safeTahun).hasNext()) sudahArsip = true;
      if(!sudahArsip && gf.getFilesByName(safeEmail+'_'+tahun+'.zip').hasNext()) sudahArsip = true;
    }
  }catch(e){ console.error('[JGD] cek status arsip:', e.message||e); }

  return { tahun, adaGanjil, adaGenap, lengkap: adaGanjil && adaGenap, sudahArsip };
}

function simpanTahunAjaranBaru(tahun, semester){
  const auth = getAuth();
  if(!tahun || !semester) throw new Error('Tahun pelajaran dan semester wajib diisi');
  tahun    = String(tahun).trim();
  semester = String(semester).trim();
  const sh   = sheet('SETTING');
  const data = sh.getDataRange().getValues();
  const hdr  = data[0].map(h => String(h).toLowerCase().trim());
  const tIdx   = hdr.indexOf('tahun');
  const semIdx = hdr.indexOf('semester');
  const lkIdx  = hdr.indexOf('lock_status');
  const email  = auth.email;
  let found = false;
  for(let i = 1; i < data.length; i++){
    if(String(data[i][0]).toLowerCase().trim() !== email) continue;
    if(tIdx   > -1) sh.getRange(i+1, tIdx+1).setValue(tahun);
    if(semIdx > -1) sh.getRange(i+1, semIdx+1).setValue(semester);
    // Kolom periode aktif yang dibaca getSetting() — wajib ikut diganti
    const tAktif = hdr.indexOf('tahun_pelajaran_aktif');
    const sAktif = hdr.indexOf('semester_aktif');
    if(tAktif > -1) sh.getRange(i+1, tAktif+1).setValue(tahun);
    if(sAktif > -1) sh.getRange(i+1, sAktif+1).setValue(semester);
    if(lkIdx  > -1) sh.getRange(i+1, lkIdx+1).setValue('LOCKED');
    found = true;
    break;
  }
  if(!found) throw new Error('Setting tidak ditemukan untuk akun ini');
  invalidateCache_('SETTING');
  invalidateDashboardCache_();
  logAudit('SET_TAHUN_BARU', email, tahun + ' ' + semester);
  return { success: true, tahun, semester };
}

function fillArsipJurnalSheet_(sh, rows, semLabel, setting, tahun, tz){
  const nama  = setting.nama_guru        || '-';
  const nip   = setting.nip_guru         || '-';
  const mapel = setting.mata_pelajaran   || '-';
  sh.getRange('A1').setValue('REKAP JURNAL ' + semLabel + ' \u2013 ' + tahun)
    .setFontSize(13).setFontWeight('bold');
  sh.getRange('A2').setValue('Guru: '+nama+' | NIP: '+nip+' | Mapel: '+mapel);
  sh.getRange('A4:H4').setValues([[
    'No','Tanggal','Kelas','Jam ke-','Pertemuan ke-','Materi Pembelajaran','Asesmen','Refleksi'
  ]]).setFontWeight('bold').setBackground('#4338ca').setFontColor('#ffffff');
  if(rows.length > 0){
    // ✅ BATCH: collect all rows first, then single setValues call
    const allRows = rows.map((r, i) => {
      const tgl = r[1] ? Utilities.formatDate(new Date(r[1]), tz, 'dd/MM/yyyy') : '-';
      return [i+1, tgl, r[2]||'-', r[3]||'-', r[4]||'-', r[5]||'-', r[7]||'-', r[15]||'-'];
    });
    sh.getRange(5, 1, allRows.length, 8).setValues(allRows);
    sh.getRange('A4:H'+(4+rows.length)).setBorder(true,true,true,true,true,true);
    sh.setColumnWidths(1,1,35); sh.setColumnWidth(2,80);  sh.setColumnWidth(3,60);
    sh.setColumnWidth(4,55);    sh.setColumnWidth(5,80);  sh.setColumnWidth(6,220);
    sh.setColumnWidth(7,160);   sh.setColumnWidth(8,220);
    sh.getRange('A5:H'+(4+rows.length)).setWrap(true).setVerticalAlignment('top');
  }
}

function fillArsipAbsensiSheet_(sh, rows, semLabel, setting, tahun, tz, absMap){
  const nama = setting.nama_guru || '-';
  sh.getRange('A1').setValue('REKAP ABSENSI ' + semLabel + ' \u2013 ' + tahun)
    .setFontSize(13).setFontWeight('bold');
  sh.getRange('A2').setValue('Guru: '+nama+' | Jumlah Pertemuan: '+rows.length);
  sh.getRange('A4:H4').setValues([[
    'No','Tanggal','Kelas','Pertemuan ke-','Hadir (H)','Sakit (S)','Izin (I)','Alpha (A)'
  ]]).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
  if(rows.length > 0){
    // ✅ BATCH: collect all rows first, then single setValues call
    const allRows = rows.map((r, i) => {
      const tgl = r[1] ? Utilities.formatDate(new Date(r[1]), tz, 'dd/MM/yyyy') : '-';
      const jid = String(r[0]);
      const abs = absMap[jid] || [];
      const H   = abs.filter(a => a[3]==='H').length;
      const S   = abs.filter(a => a[3]==='S').length;
      const Izn = abs.filter(a => a[3]==='I').length;
      const Alp = abs.filter(a => a[3]==='A').length;
      return [i+1, tgl, r[2]||'-', r[4]||'-', H, S, Izn, Alp];
    });
    sh.getRange(5, 1, allRows.length, 8).setValues(allRows);
    sh.getRange('A4:H'+(4+rows.length)).setBorder(true,true,true,true,true,true);
    sh.setColumnWidths(1,1,35); sh.setColumnWidth(2,80); sh.setColumnWidth(3,60);
    sh.setColumnWidth(4,80);    sh.setColumnWidth(5,55); sh.setColumnWidth(6,55);
    sh.setColumnWidth(7,55);    sh.setColumnWidth(8,55);
  }
}

/**************** LAPORAN UKURAN DATA SHEET CENTRAL (READ-ONLY) ****************/
/**
 * _findOwnerColumnIndex_(headerRow)
 * Cari kolom "pemilik baris" (email guru) dari header sebuah sheet,
 * dicoba beberapa nama umum yang dipakai di berbagai sheet aplikasi ini.
 */
function _findOwnerColumnIndex_(headerRow) {
  var header = (headerRow || []).map(function(h) { return String(h || '').toLowerCase().trim(); });
  var candidates = ['owner_email', 'email_guru', 'email', 'guru'];
  for (var i = 0; i < candidates.length; i++) {
    var idx = header.indexOf(candidates[i]);
    if (idx > -1) return idx;
  }
  return -1;
}

/**
 * getCentralDataSizeReport()
 * SuperAdmin only, READ-ONLY (tidak mengubah/menghapus apa pun). Laporan
 * jumlah baris per sheet di spreadsheet central + top pemilik (email) baris
 * terbanyak per sheet (kalau kolom pemilik ketemu) — dipakai untuk melihat
 * sheet mana yang paling besar/menyumbang paling banyak baris sebelum
 * memutuskan data mana yang aman dibersihkan.
 */
function getCentralDataSizeReport() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');

  var ss = getCentralSpreadsheet_();
  var sheetNames = [
    'JURNAL', 'ABSENSI', 'SISWA', 'MasterSiswa', 'RiwayatKelas', 'GuruMengajar',
    'MasterTahunPelajaran', 'JADWAL_SEMESTER', 'jadwal_semester', 'Jadwal_Semester',
    'NILAI_SISWA', 'SETTING_NILAI', 'ModulAjar', 'Relasi_Modul_Jadwal',
    'SETTING', 'USERS', 'LICENSES', 'AUDIT_LOG', '_LOG_ERROR_',
    'RESOURCE_MAP', 'SUMMARY_SYNC', 'APP_RELEASES', 'UPDATE_LOG', 'DEPLOYMENTS'
  ];

  var seen = {};
  var result = [];

  sheetNames.forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var realName = sh.getName();
    if (seen[realName]) return; // hindari duplikat (mis. beda kapitalisasi nama yang sama)
    seen[realName] = true;

    var totalRows = Math.max(sh.getLastRow() - 1, 0);
    var entry = { sheet: realName, rows: totalRows, unique_owners: 0, top_owners: [] };

    if (totalRows > 0) {
      try {
        var lastCol = sh.getLastColumn();
        var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
        var ownerIdx = _findOwnerColumnIndex_(header);
        if (ownerIdx > -1) {
          var values = sh.getRange(2, ownerIdx + 1, totalRows, 1).getValues();
          var counts = {};
          values.forEach(function(r) {
            var v = String(r[0] || '').toLowerCase().trim();
            if (!v) return;
            counts[v] = (counts[v] || 0) + 1;
          });
          var sorted = Object.keys(counts)
            .map(function(k) { return { email: k, count: counts[k] }; })
            .sort(function(a, b) { return b.count - a.count; });
          entry.unique_owners = sorted.length;
          entry.top_owners = sorted.slice(0, 6);
        }
      } catch (e) { /* kolom pemilik tidak ketemu / gagal baca — tetap tampilkan total baris saja */ }
    }

    result.push(entry);
  });

  result.sort(function(a, b) { return b.rows - a.rows; });
  return result;
}

/**************** INFO STORAGE DRIVE (BARU) ****************/
function getDriveStorageInfo() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  try {
    const token = ScriptApp.getOAuthToken();
    const res   = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/about?fields=storageQuota',
      { headers: { Authorization: 'Bearer ' + token } }
    );
    const q       = JSON.parse(res.getContentText()).storageQuota;
    const usedMB  = Math.round(parseInt(q.usage  || 0) / 1048576);
    const limitGB = q.limit ? (parseInt(q.limit) / 1073741824).toFixed(1) : null;
    const pct     = limitGB
      ? Math.round((usedMB / 1024) / parseFloat(limitGB) * 100)
      : null;
    return { usedMB, limitGB, pct };
  } catch(e) {
    return { usedMB: null, limitGB: null, pct: null, error: e.message };
  }
}

/**************** NOTIFIKASI GURU dari SuperAdmin ****************/
/**
 * Mengembalikan notifikasi yang relevan untuk guru yang sedang login.
 * Diambil dari baris AUDIT_LOG yang menarget email guru tersebut,
 * lakukan oleh SuperAdmin (CREATE_LICENSE, GENERATE_LICENSE, UPDATE_ROLE,
 * UPDATE_STATUS, DELETE_USER).
 * Hanya notif dalam 30 hari terakhir, max 20 entri.
 */
function getNotifikasiGuru() {
  const auth  = getAuth();
  const email = auth.email;
  const log   = sheet('AUDIT_LOG');
  const rows  = log.getDataRange().getValues();
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 30);

  const relevantActions = ['CREATE_LICENSE','GENERATE_LICENSE','UPDATE_ROLE','UPDATE_STATUS','DELETE_USER'];
  const result = [];

  for(let i = rows.length - 1; i >= 1 && result.length < 20; i--){
    const ts       = rows[i][0];
    const actor    = String(rows[i][1] || '');
    const action   = String(rows[i][2] || '');
    const target   = String(rows[i][3] || '').toLowerCase().trim();
    const detail   = String(rows[i][4] || '');

    if(!ts || new Date(ts) < cutoff) continue;
    if(!relevantActions.includes(action)) continue;
    if(target !== email) continue;

    const label = {
      CREATE_LICENSE  : '🔑 Lisensi dibuat untuk akun Anda',
      GENERATE_LICENSE: '✅ Lisensi diaktifkan/diperpanjang: ' + detail,
      UPDATE_ROLE     : '👤 Role akun diubah menjadi: ' + detail,
      UPDATE_STATUS   : '🔄 Status akun diubah menjadi: ' + detail,
      DELETE_USER     : '⚠️ Akun Anda telah dihapus oleh SuperAdmin'
    }[action] || action + ': ' + detail;

    result.push({
      waktu : Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'),
      pesan : label,
      actor : actor,
      action: action
    });
  }

  return result;
}

/**
 * LEGACY_CLEANUP_ACTIVE_SHEETS_
 * Daftar sheet yang MASIH dipakai sistem — dicocokkan lewat
 * getSheetByName('NAMA') / sheet('NAMA') / insertSheet('NAMA') di seluruh
 * kode server (dicek ulang manual satu-satu, bukan tebakan) supaya
 * cleanupUnusedLegacySheets*() tidak pernah salah hapus sheet yang
 * sebenarnya masih aktif hanya karena sedang kosong (mis. baru dibuat,
 * atau isinya sudah lama tidak keisi lagi tapi fiturnya masih ada).
 * Dipakai untuk spreadsheet central MAUPUN spreadsheet pribadi guru
 * (mode per_guru) — sheet-sheet operasional (JURNAL, SISWA, dst.) bisa
 * ada di keduanya tergantung mode penyimpanan yang aktif.
 */
var LEGACY_CLEANUP_ACTIVE_SHEETS_ = {
  'JURNAL': true,
  'ABSENSI': true,
  'SISWA': true,
  'MasterSiswa': true,
  'RiwayatKelas': true,
  'GuruMengajar': true,
  'MasterTahunPelajaran': true,
  'JADWAL_SEMESTER': true,
  'JADWAL_MENGAJAR': true, // dicek runJadwalReminderCheck_() (Trigger.js) — lindungi walau belum pasti masih terisi
  'NILAI_SISWA': true,
  'SETTING_NILAI': true,
  'AUDIT_NILAI': true,
  'ModulAjar': true,
  'Relasi_Modul_Jadwal': true,
  'SETTING': true,
  'USERS': true,
  'LICENSES': true,
  'AUDIT_LOG': true,
  '_LOG_ERROR_': true,
  'RESOURCE_MAP': true,
  'SUMMARY_SYNC': true,
  'APP_RELEASES': true,
  'UPDATE_LOG': true,
  'DEPLOYMENTS': true,
  'JURNAL_GURU_WALI': true,
  'SISWA_BINAAN': true,
  'CATATAN_WALI_KELAS': true,
  'EXPORT_JURNAL': true,  // dibuat ulang tiap kali exportJurnalExcel() dipanggil
  '_PDF_REKAP': true,     // dibuat ulang tiap kali exportRekapPDF() dipanggil
  'HARI_LIBUR': true      // kalender libur nasional+sekolah, lihat Kalender.js
};

/**
 * _cleanupSheetsInSpreadsheet_(ss)
 * Logika inti (read-only kecuali menghapus sheet yang benar-benar kosong):
 * cuma menghapus sheet DI LUAR whitelist di atas yang TIDAK PUNYA baris
 * data sama sekali (kosong total atau cuma header tanpa isi). Sheet apa
 * pun yang masih ada isinya SELALU dilewati, tidak pernah dihapus.
 */
function _cleanupSheetsInSpreadsheet_(ss) {
  var deleted = [];
  var skipped = [];

  ss.getSheets().forEach(function(sh) {
    var name = sh.getName();
    if (LEGACY_CLEANUP_ACTIVE_SHEETS_[name]) return;

    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    var isHeaderOnly = false;
    if (lastRow <= 1) {
      if (lastRow === 0 || lastCol === 0) {
        isHeaderOnly = true;
      } else {
        var firstRow = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
        isHeaderOnly = firstRow.every(function(v) { return !String(v || '').trim(); });
      }
    }

    if (isHeaderOnly) {
      ss.deleteSheet(sh);
      deleted.push(name);
      return;
    }
    skipped.push(name + ' (tidak dikenali tapi masih berisi data)');
  });

  return { deleted: deleted, skipped: skipped };
}

function cleanupUnusedLegacySheets() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');

  var ss = getCentralSpreadsheet_();
  var duplicateCandidates = ['jadwal_semester', 'Jadwal_Semester'];
  var deleted = [];
  var skipped = [];

  duplicateCandidates.forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    if (!ss.getSheetByName('JADWAL_SEMESTER')) {
      skipped.push(name + ' (duplikat dibiarkan karena sheet utama belum ada)');
      return;
    }
    if (sh.getLastRow() > 1) {
      skipped.push(name + ' (berisi data)');
      return;
    }
    ss.deleteSheet(sh);
    deleted.push(name);
  });

  var mainResult = _cleanupSheetsInSpreadsheet_(ss);
  deleted = deleted.concat(mainResult.deleted);
  skipped = skipped.concat(mainResult.skipped);

  logAudit('CLEANUP_UNUSED_SHEETS', getLoginEmail(), 'deleted=' + (deleted.join(', ') || '-') + ' | skipped=' + (skipped.length || 0));
  return { deleted: deleted, skipped: skipped };
}

/**
 * cleanupUnusedLegacySheetsAllGuru()
 * Sama seperti cleanupUnusedLegacySheets(), tapi menyapu SETIAP spreadsheet
 * pribadi guru satu per satu (mode per_guru) — bukan cuma spreadsheet
 * central. Guru yang belum pernah ter-provisioning (belum punya spreadsheet
 * sendiri) dilewati, bukan error. Operasi ini bisa berat kalau guru
 * banyak (buka N spreadsheet), jadi dipanggil manual lewat tombol —
 * tidak otomatis/terjadwal.
 */
function cleanupUnusedLegacySheetsAllGuru() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');

  var shUsers = _getCentralSheetByName_('USERS');
  var emails = [];
  if (shUsers) {
    var userData = shUsers.getDataRange().getValues();
    for (var i = 1; i < userData.length; i++) {
      var email = String(userData[i][0] || '').toLowerCase().trim();
      var role  = String(userData[i][1] || '').toLowerCase().trim();
      if (email && role !== 'superadmin') emails.push(email);
    }
  }

  var perGuru = [];
  var totalDeleted = 0;
  var totalSkipped = 0;

  emails.forEach(function(email) {
    var sid = resolveSpreadsheetIdForUser_(email);
    if (!sid) return; // belum ter-provisioning, lewati

    var ss;
    try { ss = SpreadsheetApp.openById(sid); } catch (e) { return; }

    var result = _cleanupSheetsInSpreadsheet_(ss);
    if (result.deleted.length || result.skipped.length) {
      perGuru.push({ email: email, deleted: result.deleted, skipped: result.skipped });
      totalDeleted += result.deleted.length;
      totalSkipped += result.skipped.length;
    }
  });

  logAudit('CLEANUP_UNUSED_SHEETS_ALL_GURU', getLoginEmail(),
    'guru_diperiksa=' + emails.length + ' | total_deleted=' + totalDeleted + ' | total_skipped=' + totalSkipped);

  return { checked: emails.length, totalDeleted: totalDeleted, totalSkipped: totalSkipped, perGuru: perGuru };
}
// =====================================================================
// CENTRAL REGISTRY HUB
// DEPLOYMENTS   : identitas deployment per sekolah/tenant
// RESOURCE_MAP  : resource penyimpanan per guru/deployment
// APP_RELEASES  : versi rilis aplikasi yang boleh disebar
// UPDATE_LOG    : histori update, approval, dan migrasi
// =====================================================================

var DEPLOYMENTS_SHEET  = 'DEPLOYMENTS';
var RESOURCE_MAP_SHEET = 'RESOURCE_MAP';
var APP_RELEASES_SHEET = 'APP_RELEASES';
var UPDATE_LOG_SHEET   = 'UPDATE_LOG';
var SUMMARY_SYNC_SHEET = 'SUMMARY_SYNC';

var DEPLOYMENTS_HEADERS = [
  'id', 'nama_sekolah', 'email_sa', 'script_id', 'spreadsheet_id', 'owner_email',
  'folder_data_id', 'folder_export_id', 'webapp_url', 'app_version', 'schema_version',
  'maintenance_until', 'allow_update', 'release_channel', 'status', 'last_sync',
  'last_update', 'tanggal', 'catatan'
];

var RESOURCE_MAP_HEADERS = [
  'id', 'deployment_id', 'email_guru', 'resource_type', 'resource_id', 'resource_name',
  'owner_email', 'status', 'created_at', 'updated_at', 'catatan'
];

var APP_RELEASES_HEADERS = [
  'id', 'version', 'schema_version', 'channel', 'status', 'allow_migration',
  'manifest_json', 'created_at', 'created_by', 'catatan'
];

var UPDATE_LOG_HEADERS = [
  'id', 'deployment_id', 'target_email', 'from_version', 'to_version', 'from_schema',
  'to_schema', 'action', 'status', 'approved_by', 'executed_by', 'executed_at', 'catatan'
];

var SUMMARY_SYNC_HEADERS = [
  'id', 'deployment_id', 'email_guru', 'nama_guru', 'sekolah', 'tahun_pelajaran', 'semester',
  'total_jurnal', 'total_kelas', 'total_siswa', 'rata_hadir', 'kelas_favorit',
  'ketuntasan_terbaik', 'license_status', 'app_version', 'schema_version', 'last_sync', 'catatan'
];

function _ensureRegistrySheet_(sheetName, headers) {
  var ss = getCentralSpreadsheet_();
  var sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    return sh;
  }

  var lastCol = sh.getLastColumn();
  var current = lastCol > 0 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(v) {
    return String(v || '').trim();
  }) : [];

  if (!current.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    return sh;
  }

  headers.forEach(function(header) {
    if (current.indexOf(header) === -1) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(header);
      current.push(header);
    }
  });

  sh.setFrozenRows(1);
  return sh;
}

function _ensureCentralRegistrySchema_() {
  _ensureRegistrySheet_(DEPLOYMENTS_SHEET, DEPLOYMENTS_HEADERS);
  _ensureRegistrySheet_(RESOURCE_MAP_SHEET, RESOURCE_MAP_HEADERS);
  _ensureRegistrySheet_(APP_RELEASES_SHEET, APP_RELEASES_HEADERS);
  _ensureRegistrySheet_(UPDATE_LOG_SHEET, UPDATE_LOG_HEADERS);
  _ensureRegistrySheet_(SUMMARY_SYNC_SHEET, SUMMARY_SYNC_HEADERS);
}

function _getHeaderIndexMap_(sheetObj) {
  var lastCol = sheetObj.getLastColumn();
  var header = lastCol > 0 ? sheetObj.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var map = {};
  header.forEach(function(h, i) { map[String(h || '').trim()] = i; });
  return map;
}

function _ensureDeploymentsSheet_() {
  _ensureCentralRegistrySchema_();
  return getSpreadsheet_().getSheetByName(DEPLOYMENTS_SHEET);
}

function getDeployments() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var sh   = _ensureDeploymentsSheet_();
  var data = sh.getDataRange().getValues();
  var idx  = _getHeaderIndexMap_(sh);
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][idx.id]) continue;
    result.push({
      id                : String(data[i][idx.id] || ''),
      nama_sekolah      : String(data[i][idx.nama_sekolah] || ''),
      email_sa          : String(data[i][idx.email_sa] || ''),
      script_id         : String(data[i][idx.script_id] || ''),
      spreadsheet_id    : String(data[i][idx.spreadsheet_id] || ''),
      owner_email       : String(data[i][idx.owner_email] || ''),
      folder_data_id    : String(data[i][idx.folder_data_id] || ''),
      folder_export_id  : String(data[i][idx.folder_export_id] || ''),
      webapp_url        : String(data[i][idx.webapp_url] || ''),
      app_version       : String(data[i][idx.app_version] || ''),
      schema_version    : String(data[i][idx.schema_version] || ''),
      maintenance_until : String(data[i][idx.maintenance_until] || ''),
      allow_update      : String(data[i][idx.allow_update] || 'true'),
      release_channel   : String(data[i][idx.release_channel] || 'stable'),
      tanggal           : String(data[i][idx.tanggal] || ''),
      last_sync         : String(data[i][idx.last_sync] || ''),
      last_update       : String(data[i][idx.last_update] || ''),
      status            : String(data[i][idx.status] || 'aktif'),
      catatan           : String(data[i][idx.catatan] || '')
    });
  }
  return result;
}

function getCentralRegistryOverview() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  _ensureCentralRegistrySchema_();

  var deployments = getDeployments();
  var resourceSh  = getCentralSpreadsheet_().getSheetByName(RESOURCE_MAP_SHEET);
  var releaseSh   = getCentralSpreadsheet_().getSheetByName(APP_RELEASES_SHEET);
  var updateSh    = getCentralSpreadsheet_().getSheetByName(UPDATE_LOG_SHEET);

  var resources = resourceSh ? Math.max(resourceSh.getLastRow() - 1, 0) : 0;
  var releases  = releaseSh ? Math.max(releaseSh.getLastRow() - 1, 0) : 0;
  var updates   = updateSh ? Math.max(updateSh.getLastRow() - 1, 0) : 0;

  var latestRelease = null;
  if (releaseSh && releaseSh.getLastRow() > 1) {
    var releaseRows = releaseSh.getDataRange().getValues();
    var ridx = _getHeaderIndexMap_(releaseSh);
    var last = releaseRows[releaseRows.length - 1];
    latestRelease = {
      version: String(last[ridx.version] || ''),
      schema_version: String(last[ridx.schema_version] || ''),
      channel: String(last[ridx.channel] || 'stable'),
      status: String(last[ridx.status] || ''),
      created_at: String(last[ridx.created_at] || '')
    };
  }

  return {
    counts: {
      deployments: deployments.length,
      allow_update: deployments.filter(function(d) { return String(d.allow_update).toLowerCase() === 'true'; }).length,
      resources: resources,
      releases: releases,
      updates: updates,
      summary_sync: Math.max(((getCentralSpreadsheet_().getSheetByName(SUMMARY_SYNC_SHEET) || {}).getLastRow || function(){ return 1; })() - 1, 0)
    },
    latestRelease: latestRelease,
    storageMode: (typeof getStorageMode_ === 'function' ? getStorageMode_() : 'central'),
    sheets: {
      deployments: DEPLOYMENTS_HEADERS,
      resource_map: RESOURCE_MAP_HEADERS,
      app_releases: APP_RELEASES_HEADERS,
      update_log: UPDATE_LOG_HEADERS,
      summary_sync: SUMMARY_SYNC_HEADERS
    }
  };
}

function _ensureSummarySyncSheet_() {
  _ensureCentralRegistrySchema_();
  return getCentralSpreadsheet_().getSheetByName(SUMMARY_SYNC_SHEET);
}

function _buildLocalFavoriteAndMasterySummary_(email, tahunPelajaran, semesterAktif) {
  var result = { kelas_favorit: '-', ketuntasan_terbaik: '-' };
  try {
    var jurnalSh = sheet('JURNAL', { email: email });
    if (jurnalSh && jurnalSh.getLastRow() > 1) {
      var rows = jurnalSh.getDataRange().getValues();
      var kelasCount = {};
      for (var i = 1; i < rows.length; i++) {
        var owner = String(rows[i][12] || '').toLowerCase().trim();
        if (owner !== email) continue;
        if (tahunPelajaran && rows[i][18] && String(rows[i][18]) !== String(tahunPelajaran)) continue;
        if (semesterAktif && rows[i][13] && String(rows[i][13]).toLowerCase().trim() !== String(semesterAktif).toLowerCase().trim()) continue;
        var kelas = String(rows[i][2] || '').trim();
        if (!kelas) continue;
        kelasCount[kelas] = (kelasCount[kelas] || 0) + 1;
      }
      var rankedClasses = Object.keys(kelasCount).sort(function(a, b) { return kelasCount[b] - kelasCount[a]; });
      if (rankedClasses.length) result.kelas_favorit = rankedClasses[0];
    }
  } catch (e) {}

  try {
    var nilaiSh = sheet('NILAI_SISWA', { email: email });
    var setNilaiSh = sheet('SETTING_NILAI', { email: email });
    if (nilaiSh && nilaiSh.getLastRow() > 1) {
      var nilaiRows = nilaiSh.getDataRange().getValues();
      var nh = nilaiRows[0].map(function(h) { return String(h || '').toLowerCase().trim(); });
      var ni = {};
      nh.forEach(function(h, idx) { ni[h] = idx; });

      var kkmMap = {};
      if (setNilaiSh && setNilaiSh.getLastRow() > 1) {
        var sr = setNilaiSh.getDataRange().getValues();
        var sh = sr[0].map(function(h) { return String(h || '').toLowerCase().trim(); });
        var si = {};
        sh.forEach(function(h, idx) { si[h] = idx; });
        for (var s = 1; s < sr.length; s++) {
          if (String(sr[s][si.owner_email] || '').toLowerCase().trim() !== email) continue;
          if (tahunPelajaran && String(sr[s][si.tahun] || '').trim() !== String(tahunPelajaran)) continue;
          if (semesterAktif && String(sr[s][si.semester] || '').toLowerCase().trim() !== String(semesterAktif).toLowerCase().trim()) continue;
          var kelasKkm = String(sr[s][si.kelas] || '').trim();
          var kkmVal = Number(sr[s][si.kkm]);
          if (!kelasKkm || isNaN(kkmVal)) continue;
          if (!kkmMap[kelasKkm]) kkmMap[kelasKkm] = [];
          kkmMap[kelasKkm].push(kkmVal);
        }
      }

      var classStudents = {};
      for (var n = 1; n < nilaiRows.length; n++) {
        if (String(nilaiRows[n][ni.owner_email] || '').toLowerCase().trim() !== email) continue;
        if (tahunPelajaran && String(nilaiRows[n][ni.tahun] || '').trim() !== String(tahunPelajaran)) continue;
        if (semesterAktif && String(nilaiRows[n][ni.semester] || '').toLowerCase().trim() !== String(semesterAktif).toLowerCase().trim()) continue;
        var kelasNilai = String(nilaiRows[n][ni.kelas] || '').trim();
        var nis = String(nilaiRows[n][ni.nis] || '').trim();
        var akhirRaw = nilaiRows[n][ni.nilai_akhir];
        var akhir = akhirRaw === '' || akhirRaw === null || akhirRaw === undefined ? null : Number(akhirRaw);
        if (!kelasNilai || !nis || isNaN(akhir)) continue;
        if (!classStudents[kelasNilai]) classStudents[kelasNilai] = {};
        if (!classStudents[kelasNilai][nis]) classStudents[kelasNilai][nis] = [];
        classStudents[kelasNilai][nis].push(akhir);
      }

      var best = null;
      Object.keys(classStudents).forEach(function(kelas) {
        var nisList = Object.keys(classStudents[kelas]);
        if (!nisList.length) return;
        var kkmVals = kkmMap[kelas] || [70];
        var kkm = kkmVals.reduce(function(a, b) { return a + b; }, 0) / kkmVals.length;
        var tuntas = 0;
        nisList.forEach(function(nis) {
          var avg = classStudents[kelas][nis].reduce(function(a, b) { return a + b; }, 0) / classStudents[kelas][nis].length;
          if (avg >= kkm) tuntas++;
        });
        var persen = Math.round((tuntas / nisList.length) * 100);
        if (!best || persen > best.persen) best = { kelas: kelas, persen: persen };
      });
      if (best) result.ketuntasan_terbaik = best.kelas + ' (' + best.persen + '%)';
    }
  } catch (e) {}

  return result;
}

/**
 * buildGuruSummarySync_(email)
 * PENTING: sengaja TIDAK memanggil getDashboardAllData() lagi. Fungsi ini
 * dipanggil dari trySyncGuruSummaryAfterMutation_() setiap kali guru
 * menyimpan Setting/Kelas Diampu/Jurnal/Nilai/dll — kalau lewat
 * getDashboardAllData() (yang JUGA membangun grid jadwal, ranking, dan
 * notifikasi risiko), ini jadi jauh lebih berat dari yang dibutuhkan
 * (cuma 4 angka ringkasan) dan terbukti dari log timing memakan
 * 10-80+ detik SETIAP mutasi karena memicu cascade ensureAcademicSchema_
 * dari banyak sub-pemanggilan sekaligus. Di sini kita baca JURNAL/ABSENSI
 * sendiri lalu panggil langsung _computeDashboardMeta_/_computeV4FromRows_
 * (inti perhitungan, tanpa jadwal/ranking/chart) supaya jauh lebih ringan.
 */
function buildGuruSummarySync_(email) {
  if (!email) throw new Error('Email guru wajib diisi');
  email = String(email).toLowerCase().trim();

  var setting = getSetting();
  var period = { tahun_pelajaran: setting.tahun_pelajaran || '', semester: setting.semester || '' };

  var jurnalRows = [];
  var absenRows = [];
  try { var shJ = sheet('JURNAL'); jurnalRows = shJ ? shJ.getDataRange().getValues() : []; } catch (e) {}
  try { var shA = sheet('ABSENSI'); absenRows = shA ? shA.getDataRange().getValues() : []; } catch (e) {}

  var meta = { totalKelas: 0, totalSiswa: 0, firstDate: '', lastDate: '' };
  try { meta = _computeDashboardMeta_(email, period, jurnalRows); } catch (e) {}

  var v4 = { totalJurnal: 0, totalKelas: 0, rata2: 0 };
  try { v4 = _computeV4FromRows_(jurnalRows, absenRows, email, period, meta.firstDate || '', meta.lastDate || ''); } catch (e) {}

  var license = getSchoolLicenseInfo() || {};
  var deployment = _getDeploymentEntryForUser_(email) || {};
  var localSummary = _buildLocalFavoriteAndMasterySummary_(email, period.tahun_pelajaran, period.semester);

  return {
    deployment_id: deployment.id || '',
    email_guru: email,
    nama_guru: setting.nama_guru || '-',
    sekolah: setting.sekolah || '-',
    tahun_pelajaran: setting.tahun_pelajaran || '-',
    semester: setting.semester || '-',
    total_jurnal: Number(v4.totalJurnal || 0),
    total_kelas: Number(v4.totalKelas || 0),
    total_siswa: Number(meta.totalSiswa || 0),
    rata_hadir: Number(v4.rata2 || 0),
    kelas_favorit: localSummary.kelas_favorit || '-',
    ketuntasan_terbaik: localSummary.ketuntasan_terbaik || '-',
    license_status: license.isLifetime ? 'lifetime' : (license.isTrial ? 'trial' : (license.isActive ? 'active' : 'inactive')),
    app_version: deployment.app_version || '',
    schema_version: deployment.schema_version || '',
    catatan: ''
  };
}

function trySyncGuruSummaryAfterMutation_(email, sourceAction) {
  try {
    var targetEmail = String(email || '').toLowerCase().trim();
    if (!targetEmail) targetEmail = getLoginEmail();

    var cache = CacheService.getScriptCache();
    var syncKey = 'SUMMARY_SYNC_PENDING_' + targetEmail.replace(/[^a-z0-9]/gi, '_');
    if (cache.get(syncKey)) {
      return { synced: false, skipped: true, source: sourceAction || '', email: targetEmail };
    }
    cache.put(syncKey, '1', 12);

    syncGuruSummaryToCentral(targetEmail);
    return { synced: true, source: sourceAction || '', email: targetEmail };
  } catch (e) {
    try { logError_('SYNC_GURU_SUMMARY_AFTER:' + String(sourceAction || ''), e); } catch(inner) {}
    return { synced: false, source: sourceAction || '', email: email || '', error: String(e && e.message ? e.message : e) };
  }
}

function syncGuruSummaryToCentral(targetEmail) {
  const auth = getAuth();
  if (!auth.email || (auth.role !== 'admin' && auth.role !== 'superadmin' && auth.role !== 'kepsek')) {
    throw new Error('AKSES_DITOLAK');
  }

  const sh = _ensureSummarySyncSheet_();
  const rows = sh.getDataRange().getValues();
  const idx = _getHeaderIndexMap_(sh);
  const email = String(targetEmail || auth.email || '').toLowerCase().trim();
  const summary = buildGuruSummarySync_(email);
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  const rowPayload = [
    '',
    summary.deployment_id,
    summary.email_guru,
    summary.nama_guru,
    summary.sekolah,
    summary.tahun_pelajaran,
    summary.semester,
    summary.total_jurnal,
    summary.total_kelas,
    summary.total_siswa,
    summary.rata_hadir,
    summary.kelas_favorit,
    summary.ketuntasan_terbaik,
    summary.license_status,
    summary.app_version,
    summary.schema_version,
    now,
    summary.catatan || ''
  ];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idx.email_guru] || '').toLowerCase().trim() !== email) continue;
    rowPayload[0] = String(rows[i][idx.id] || '').trim() || ('SUM_' + new Date().getTime());
    sh.getRange(i + 1, 1, 1, rowPayload.length).setValues([rowPayload]);
    logAudit('SYNC_GURU_SUMMARY', auth.email, summary.sekolah + ' | ' + now);
    return { success: true, action: 'updated', last_sync: now };
  }

  rowPayload[0] = 'SUM_' + new Date().getTime();
  sh.appendRow([
    rowPayload[0],
    rowPayload[1],
    rowPayload[2],
    rowPayload[3],
    rowPayload[4],
    rowPayload[5],
    rowPayload[6],
    rowPayload[7],
    rowPayload[8],
    rowPayload[9],
    rowPayload[10],
    rowPayload[11],
    rowPayload[12],
    rowPayload[13],
    rowPayload[14],
    rowPayload[15],
    rowPayload[16],
    rowPayload[17]
  ]);
  logAudit('SYNC_GURU_SUMMARY', auth.email, summary.sekolah + ' | ' + now);
  return { success: true, action: 'created', last_sync: now };
}

function getCentralSummarySyncRows() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const sh = _ensureSummarySyncSheet_();
  const rows = sh.getDataRange().getValues();
  const idx = _getHeaderIndexMap_(sh);
  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][idx.id] || '').trim();
    if (!id) continue;
    result.push({
      id: id,
      deployment_id: String(rows[i][idx.deployment_id] || ''),
      email_guru: String(rows[i][idx.email_guru] || ''),
      nama_guru: String(rows[i][idx.nama_guru] || ''),
      sekolah: String(rows[i][idx.sekolah] || ''),
      tahun_pelajaran: String(rows[i][idx.tahun_pelajaran] || ''),
      semester: String(rows[i][idx.semester] || ''),
      total_jurnal: Number(rows[i][idx.total_jurnal] || 0),
      total_kelas: Number(rows[i][idx.total_kelas] || 0),
      total_siswa: Number(rows[i][idx.total_siswa] || 0),
      rata_hadir: Number(rows[i][idx.rata_hadir] || 0),
      kelas_favorit: String(rows[i][idx.kelas_favorit] || '-'),
      ketuntasan_terbaik: String(rows[i][idx.ketuntasan_terbaik] || '-'),
      license_status: String(rows[i][idx.license_status] || '-'),
      app_version: String(rows[i][idx.app_version] || ''),
      schema_version: String(rows[i][idx.schema_version] || ''),
      last_sync: String(rows[i][idx.last_sync] || ''),
      catatan: String(rows[i][idx.catatan] || '')
    });
  }
  result.sort(function(a, b) { return String(b.last_sync || '').localeCompare(String(a.last_sync || '')); });
  return result;
}

function _ensureAppReleasesSheet_() {
  _ensureCentralRegistrySchema_();
  return getCentralSpreadsheet_().getSheetByName(APP_RELEASES_SHEET);
}

function _ensureUpdateLogSheet_() {
  _ensureCentralRegistrySchema_();
  return getCentralSpreadsheet_().getSheetByName(UPDATE_LOG_SHEET);
}

function getAppReleases() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var sh = _ensureAppReleasesSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var id = String(rows[i][idx.id] || '').trim();
    if (!id) continue;
    result.push({
      id: id,
      version: String(rows[i][idx.version] || ''),
      schema_version: String(rows[i][idx.schema_version] || ''),
      channel: String(rows[i][idx.channel] || 'stable'),
      status: String(rows[i][idx.status] || 'draft'),
      allow_migration: String(rows[i][idx.allow_migration] || 'true'),
      manifest_json: String(rows[i][idx.manifest_json] || ''),
      created_at: String(rows[i][idx.created_at] || ''),
      created_by: String(rows[i][idx.created_by] || ''),
      catatan: String(rows[i][idx.catatan] || '')
    });
  }
  result.sort(function(a, b) { return String(b.created_at || '').localeCompare(String(a.created_at || '')); });
  return result;
}

function saveAppRelease(obj) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  obj = obj || {};
  if (!obj.version) throw new Error('Versi release wajib diisi');
  if (!obj.schema_version) throw new Error('Schema version wajib diisi');

  var sh = _ensureAppReleasesSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var actor = getLoginEmail();

  for (var i = 1; i < rows.length; i++) {
    var rowId = String(rows[i][idx.id] || '').trim();
    if (obj.id && rowId === String(obj.id).trim()) {
      sh.getRange(i + 1, idx.version + 1).setValue(obj.version);
      sh.getRange(i + 1, idx.schema_version + 1).setValue(obj.schema_version);
      sh.getRange(i + 1, idx.channel + 1).setValue(obj.channel || 'stable');
      sh.getRange(i + 1, idx.status + 1).setValue(obj.status || 'draft');
      sh.getRange(i + 1, idx.allow_migration + 1).setValue(String(obj.allow_migration !== false));
      sh.getRange(i + 1, idx.manifest_json + 1).setValue(obj.manifest_json || '');
      sh.getRange(i + 1, idx.catatan + 1).setValue(obj.catatan || '');
      logAudit('UPDATE_APP_RELEASE', actor, obj.version + ' | ' + obj.schema_version);
      return { success: true, action: 'updated', id: rowId };
    }
  }

  var id = 'REL_' + new Date().getTime();
  sh.appendRow([
    id,
    obj.version,
    obj.schema_version,
    obj.channel || 'stable',
    obj.status || 'draft',
    String(obj.allow_migration !== false),
    obj.manifest_json || '',
    now,
    actor,
    obj.catatan || ''
  ]);
  logAudit('ADD_APP_RELEASE', actor, obj.version + ' | ' + obj.schema_version);
  return { success: true, action: 'created', id: id };
}

function getUpdateLogRows(deploymentId) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var sh = _ensureUpdateLogSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var depId = String(deploymentId || '').trim();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var id = String(rows[i][idx.id] || '').trim();
    if (!id) continue;
    if (depId && String(rows[i][idx.deployment_id] || '').trim() !== depId) continue;
    result.push({
      id: id,
      deployment_id: String(rows[i][idx.deployment_id] || ''),
      target_email: String(rows[i][idx.target_email] || ''),
      from_version: String(rows[i][idx.from_version] || ''),
      to_version: String(rows[i][idx.to_version] || ''),
      from_schema: String(rows[i][idx.from_schema] || ''),
      to_schema: String(rows[i][idx.to_schema] || ''),
      action: String(rows[i][idx.action] || ''),
      status: String(rows[i][idx.status] || ''),
      approved_by: String(rows[i][idx.approved_by] || ''),
      executed_by: String(rows[i][idx.executed_by] || ''),
      executed_at: String(rows[i][idx.executed_at] || ''),
      catatan: String(rows[i][idx.catatan] || '')
    });
  }
  result.sort(function(a, b) { return String(b.executed_at || '').localeCompare(String(a.executed_at || '')); });
  return result;
}

function approveDeploymentUpdate(obj) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  obj = obj || {};
  if (!obj.deployment_id) throw new Error('Deployment wajib dipilih');
  if (!obj.release_id && !obj.to_version) throw new Error('Release target wajib dipilih');

  var deployments = getDeployments();
  var dep = deployments.find(function(d) { return String(d.id) === String(obj.deployment_id); });
  if (!dep) throw new Error('Deployment tidak ditemukan');
  if (String(dep.allow_update).toLowerCase() !== 'true') throw new Error('Deployment ini belum diizinkan menerima update');

  var releases = getAppReleases();
  var rel = obj.release_id
    ? releases.find(function(r) { return String(r.id) === String(obj.release_id); })
    : releases.find(function(r) { return String(r.version) === String(obj.to_version); });
  if (!rel) throw new Error('Release tidak ditemukan');

  var sh = _ensureUpdateLogSheet_();
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var actor = getLoginEmail();
  var id = 'UPD_' + new Date().getTime();
  sh.appendRow([
    id,
    dep.id,
    dep.owner_email || dep.email_sa || '',
    dep.app_version || '',
    rel.version || '',
    dep.schema_version || '',
    rel.schema_version || '',
    'APPROVE_UPDATE',
    'approved',
    actor,
    '',
    now,
    obj.catatan || ''
  ]);
  trimLogSheetIfNeeded_(sh, 300);
  logAudit('APPROVE_DEPLOYMENT_UPDATE', actor, dep.nama_sekolah + ' | ' + (rel.version || ''));
  return { success: true, id: id };
}

function setUpdateLogStatus(logId, status, note) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var targetStatus = String(status || '').toLowerCase().trim();
  if (['approved','notified','applied','failed','rejected'].indexOf(targetStatus) === -1) {
    throw new Error('Status update tidak valid');
  }
  var sh = _ensureUpdateLogSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var actor = getLoginEmail();
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][idx.id] || '').trim() !== String(logId || '').trim()) continue;
    sh.getRange(i + 1, idx.status + 1).setValue(targetStatus);
    sh.getRange(i + 1, idx.executed_by + 1).setValue(actor);
    sh.getRange(i + 1, idx.executed_at + 1).setValue(now);
    sh.getRange(i + 1, idx.catatan + 1).setValue(note || rows[i][idx.catatan] || '');
    logAudit('SET_UPDATE_LOG_STATUS', actor, logId + ' | ' + targetStatus);
    return { success: true, status: targetStatus };
  }
  throw new Error('Update log tidak ditemukan');
}

function getStorageModeConfig() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  return {
    mode: (typeof getStorageMode_ === 'function' ? getStorageMode_() : 'central')
  };
}

function setStorageModeConfig(mode) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var target = String(mode || '').toLowerCase().trim();
  if (target !== 'central' && target !== 'per_guru') throw new Error('Mode storage tidak valid');
  PropertiesService.getScriptProperties().setProperty('APP_STORAGE_MODE', target);
  logAudit('SET_STORAGE_MODE', getLoginEmail(), target);
  return { success: true, mode: target };
}

function _ensureResourceMapSheet_() {
  _ensureCentralRegistrySchema_();
  return getSpreadsheet_({ forceCentral: true }).getSheetByName(RESOURCE_MAP_SHEET);
}

function getResourceMapEntries(deploymentId) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var sh = _ensureResourceMapSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var targetDeployment = String(deploymentId || '').trim();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var id = String(rows[i][idx.id] || '').trim();
    if (!id) continue;
    var depId = String(rows[i][idx.deployment_id] || '').trim();
    if (targetDeployment && depId !== targetDeployment) continue;
    result.push({
      id: id,
      deployment_id: depId,
      email_guru: String(rows[i][idx.email_guru] || ''),
      resource_type: String(rows[i][idx.resource_type] || ''),
      resource_id: String(rows[i][idx.resource_id] || ''),
      resource_name: String(rows[i][idx.resource_name] || ''),
      owner_email: String(rows[i][idx.owner_email] || ''),
      status: String(rows[i][idx.status] || 'active'),
      created_at: String(rows[i][idx.created_at] || ''),
      updated_at: String(rows[i][idx.updated_at] || ''),
      catatan: String(rows[i][idx.catatan] || '')
    });
  }
  return result;
}

/**
 * _upsertResourceMapEntry_(obj)
 * Inti tulis-baris RESOURCE_MAP, tanpa gate otorisasi — dipakai baik oleh
 * saveResourceMapEntry() (SuperAdmin, manual) maupun oleh auto-provisioning
 * (_autoProvisionUserSpreadsheet_) yang dipicu dari sesi guru biasa.
 */
function _upsertResourceMapEntry_(obj) {
  obj = obj || {};
  // _getResourceMapEntryForUser_ (Code.js) memoize baris RESOURCE_MAP per
  // eksekusi — begitu ada tulis di sini, cache itu WAJIB dikosongkan supaya
  // pembacaan berikutnya DALAM eksekusi yang sama (mis. getSpreadsheet_()
  // baca ulang setelah auto-provisioning) melihat baris yang baru ditulis,
  // bukan data basi dari sebelum tulis ini.
  if (typeof _resourceMapRowsCache_ !== 'undefined') _resourceMapRowsCache_ = null;
  var sh = _ensureResourceMapSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var normalizedType = String(obj.resource_type || '').toLowerCase().trim();
  var emailGuru = String(obj.email_guru || '').toLowerCase().trim();
  var ownerEmail = String(obj.owner_email || emailGuru || '').toLowerCase().trim();

  for (var i = 1; i < rows.length; i++) {
    var rowId = String(rows[i][idx.id] || '').trim();
    if (obj.id && rowId === String(obj.id).trim()) {
      sh.getRange(i + 1, idx.deployment_id + 1).setValue(obj.deployment_id || '');
      sh.getRange(i + 1, idx.email_guru + 1).setValue(emailGuru);
      sh.getRange(i + 1, idx.resource_type + 1).setValue(normalizedType);
      sh.getRange(i + 1, idx.resource_id + 1).setValue(obj.resource_id || '');
      sh.getRange(i + 1, idx.resource_name + 1).setValue(obj.resource_name || '');
      sh.getRange(i + 1, idx.owner_email + 1).setValue(ownerEmail);
      sh.getRange(i + 1, idx.status + 1).setValue(obj.status || 'active');
      sh.getRange(i + 1, idx.updated_at + 1).setValue(now);
      sh.getRange(i + 1, idx.catatan + 1).setValue(obj.catatan || '');
      return { success: true, action: 'updated', id: rowId };
    }
  }

  var id = 'RES_' + new Date().getTime();
  sh.appendRow([
    id,
    obj.deployment_id || '',
    emailGuru,
    normalizedType,
    obj.resource_id || '',
    obj.resource_name || '',
    ownerEmail,
    obj.status || 'active',
    now,
    now,
    obj.catatan || ''
  ]);
  return { success: true, action: 'created', id: id };
}

function saveResourceMapEntry(obj) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  obj = obj || {};
  if (!obj.deployment_id) throw new Error('Deployment wajib dipilih');
  if (!obj.email_guru) throw new Error('Email guru wajib diisi');
  if (!obj.resource_type) throw new Error('Tipe resource wajib diisi');
  if (!obj.resource_id) throw new Error('Resource ID wajib diisi');

  var result = _upsertResourceMapEntry_(obj);
  var normalizedType = String(obj.resource_type).toLowerCase().trim();
  logAudit(
    result.action === 'updated' ? 'UPDATE_RESOURCE_MAP' : 'ADD_RESOURCE_MAP',
    getLoginEmail(),
    obj.deployment_id + ' | ' + normalizedType + ' | ' + obj.email_guru
  );
  return result;
}

/**
 * _hasExistingCentralTeacherData_(email)
 * True kalau email ini sudah punya baris di SETTING spreadsheet central —
 * dipakai _autoProvisionUserSpreadsheet_() (Code.js) untuk membedakan guru
 * lama (jangan diprovisioning ulang) dari guru baru yang benar-benar belum
 * pernah pakai aplikasi.
 */
function _hasExistingCentralTeacherData_(email) {
  var targetEmail = String(email || '').toLowerCase().trim();
  if (!targetEmail) return false;
  try {
    var central = getCentralSpreadsheet_();
    var sh = central.getSheetByName('SETTING');
    if (!sh || sh.getLastRow() < 2) return false;
    var values = sh.getDataRange().getValues();
    var header = values[0].map(function(h) { return String(h || '').toLowerCase().trim(); });
    var idxEmail = header.indexOf('email');
    if (idxEmail === -1) idxEmail = 0;
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][idxEmail] || '').toLowerCase().trim() === targetEmail) return true;
    }
  } catch (e) {}
  return false;
}

// NOTE: _autoProvisionUserSpreadsheet_() dulu terduplikasi di sini DAN di
// Code.js dengan guard yang berbeda-beda (di Apps Script semua file berbagi
// satu namespace global, jadi cuma salah satu yang benar-benar jalan — yang
// lain ke-shadow diam-diam). Sudah digabung jadi SATU definisi di Code.js
// yang memakai semua guard dari kedua versi. Jangan tambahkan lagi di sini.

function deleteResourceMapEntry(id) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  var sh = _ensureResourceMapSheet_();
  var rows = sh.getDataRange().getValues();
  var idx = _getHeaderIndexMap_(sh);
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][idx.id] || '').trim() !== String(id || '').trim()) continue;
    sh.deleteRow(i + 1);
    if (typeof _resourceMapRowsCache_ !== 'undefined') _resourceMapRowsCache_ = null;
    logAudit('DELETE_RESOURCE_MAP', getLoginEmail(), String(id || ''));
    return { success: true };
  }
  return { success: false };
}

/* =====================================================
   ARSIP DRIVE — Info ukuran + Delete + Forward Email
   ===================================================== */

/**
 * getArsipDriveUsage() — Ukuran folder JURNAL_ARSIP per guru (bytes & MB).
 * SuperAdmin only.
 */
function getArsipDriveUsage() {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  const result = [];
  try {
    if (typeof getStorageMode_ === 'function' && getStorageMode_() === 'per_guru') {
      const entries = getResourceMapEntries('').filter(function(r) {
        return String(r.resource_type || '').toLowerCase() === 'arsip_folder' &&
          String(r.status || '').toLowerCase() === 'active' &&
          String(r.resource_id || '').trim();
      });
      let totalBytesPerGuru = 0;
      entries.forEach(function(entry) {
        try {
          const folder = DriveApp.getFolderById(entry.resource_id);
          let guruBytes = 0;
          const files = [];

          const directFiles = folder.getFiles();
          while (directFiles.hasNext()) {
            const f = directFiles.next();
            const sz = f.getSize();
            guruBytes += sz;
            files.push({ id: f.getId(), nama: f.getName(), tahun: '-', size_mb: (sz / 1048576).toFixed(2), url: f.getDownloadUrl() });
          }

          const subIt = folder.getFolders();
          while (subIt.hasNext()) {
            const tahunFolder = subIt.next();
            const tahunName = tahunFolder.getName();
            const tahunFiles = tahunFolder.getFiles();
            while (tahunFiles.hasNext()) {
              const f = tahunFiles.next();
              const sz = f.getSize();
              guruBytes += sz;
              files.push({ id: f.getId(), nama: f.getName(), tahun: tahunName, size_mb: (sz / 1048576).toFixed(2), url: f.getDownloadUrl() });
            }
          }

          totalBytesPerGuru += guruBytes;
          result.push({ guru: entry.email_guru || entry.owner_email || folder.getName(), size_mb: (guruBytes / 1048576).toFixed(2), files });
        } catch (e) {}
      });
      return { total_mb: (totalBytesPerGuru / 1048576).toFixed(2), entries: result };
    }

    const root = _getArsipRootFolder_();
    let totalBytes = 0;

    const guruIt = root.getFolders();
    while (guruIt.hasNext()) {
      const guruFolder = guruIt.next();
      const guruName = guruFolder.getName();
      let guruBytes = 0;
      const files = [];

      // File langsung di folder guru
      const directFiles = guruFolder.getFiles();
      while (directFiles.hasNext()) {
        const f = directFiles.next();
        const sz = f.getSize();
        guruBytes += sz;
        files.push({ id: f.getId(), nama: f.getName(), tahun: '-', size_mb: (sz / 1048576).toFixed(2), url: f.getDownloadUrl() });
      }

      // File di subfolder tahun
      const subIt = guruFolder.getFolders();
      while (subIt.hasNext()) {
        const tahunFolder = subIt.next();
        const tahunName = tahunFolder.getName();
        const tahunFiles = tahunFolder.getFiles();
        while (tahunFiles.hasNext()) {
          const f = tahunFiles.next();
          const sz = f.getSize();
          guruBytes += sz;
          files.push({ id: f.getId(), nama: f.getName(), tahun: tahunName, size_mb: (sz / 1048576).toFixed(2), url: f.getDownloadUrl() });
        }
      }

      totalBytes += guruBytes;
      result.push({ guru: guruName, size_mb: (guruBytes / 1048576).toFixed(2), files });
    }
    return { total_mb: (totalBytes / 1048576).toFixed(2), entries: result };
  } catch (e) {
    return { total_mb: 0, entries: [], error: e.message };
  }
}

/**
 * deleteArsipFromDrive(fileId) — Pindahkan file arsip ke Trash Drive.
 * (File bisa dipulihkan dalam 30 hari dari Google Drive Trash)
 * SuperAdmin only.
 */
function deleteArsipFromDrive(fileId) {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  if (!fileId) throw new Error('fileId wajib diisi');
  try {
    const file = DriveApp.getFileById(fileId);
    const nama = file.getName();
    file.setTrashed(true);
    logAudit('TRASH_ARSIP_DRIVE', getLoginEmail(), nama);
    return { success: true, nama };
  } catch (e) {
    throw new Error('Gagal menghapus file: ' + e.message);
  }
}

/**
 * forwardArsipToEmail(fileId, targetEmail) — Kirim link download arsip ke email lain via Gmail.
 * SuperAdmin only.
 */
function forwardArsipToEmail(fileId, targetEmail) {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  if (!fileId) throw new Error('fileId wajib diisi');
  if (!targetEmail || !targetEmail.trim()) throw new Error('Email tujuan wajib diisi');
  targetEmail = targetEmail.trim().toLowerCase();
  // Validasi format email sederhana
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(targetEmail)) throw new Error('Format email tidak valid');

  try {
    const file = DriveApp.getFileById(fileId);
    const nama = file.getName();
    const url  = file.getDownloadUrl();

    const subject = '[Backup Jurnal] ' + nama;
    const body = 'Halo,\n\nBerikut link download arsip jurnal:\n\nNama File: ' + nama +
                 '\nLink: ' + url +
                 '\n\nLink berlaku selama akun yang membagikan masih aktif.\n\nSalam,\nSistem Akademik Guru';
    GmailApp.sendEmail(targetEmail, subject, body);
    logAudit('FORWARD_ARSIP', getLoginEmail(), nama + ' → ' + targetEmail);
    return { success: true, nama, targetEmail };
  } catch (e) {
    throw new Error('Gagal mengirim email: ' + e.message);
  }
}

/* =====================================================
   KONFIGURASI FOLDER ARSIP
   ===================================================== */

var PROP_ARSIP_FOLDER = 'ARSIP_FOLDER_ID';
var PROP_ARSIP_WARN_MB = 'ARSIP_WARN_MB';

/**
 * getArsipFolderConfig() — Info folder arsip yang dikonfigurasi + threshold warning.
 */
function getArsipFolderConfig() {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty(PROP_ARSIP_FOLDER) || '';
  const warnMb   = Number(props.getProperty(PROP_ARSIP_WARN_MB) || 500);
  let folderName = '';
  let folderUrl  = '';
  if (folderId) {
    try {
      const f = DriveApp.getFolderById(folderId);
      folderName = f.getName();
      folderUrl  = 'https://drive.google.com/drive/folders/' + folderId;
    } catch(e) { folderName = '⚠️ Folder tidak ditemukan'; }
  }
  return { folderId, folderName, folderUrl, warnMb };
}

/**
 * setArsipFolderConfig(input, warnMb) — Simpan folder ID arsip dan threshold warning.
 * input: URL folder Google Drive atau folder ID langsung
 */
function setArsipFolderConfig(input, warnMb) {
  if (!isSuperAdmin()) throw new Error('Akses ditolak');
  const props = PropertiesService.getScriptProperties();

  if (warnMb !== undefined && warnMb !== null) {
    const mb = Number(warnMb);
    if (!isNaN(mb) && mb > 0) props.setProperty(PROP_ARSIP_WARN_MB, String(mb));
  }

  if (!input || !String(input).trim()) {
    // Hapus config — kembali ke default JURNAL_ARSIP
    props.deleteProperty(PROP_ARSIP_FOLDER);
    logAudit('ARSIP_FOLDER_RESET', getLoginEmail(), 'Kembali ke JURNAL_ARSIP default');
    return { success: true, folderId: '', folderName: 'JURNAL_ARSIP (default)' };
  }

  // Ekstrak folder ID dari URL atau pakai langsung sebagai ID
  const raw = String(input).trim();
  let folderId = raw;
  const m = raw.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (m) folderId = m[1];

  try {
    const f = DriveApp.getFolderById(folderId);
    const folderName = f.getName();
    props.setProperty(PROP_ARSIP_FOLDER, folderId);
    logAudit('ARSIP_FOLDER_SET', getLoginEmail(), folderName + ' (' + folderId + ')');
    return { success: true, folderId, folderName };
  } catch(e) {
    throw new Error('Folder tidak ditemukan atau tidak bisa diakses: ' + folderId);
  }
}

/**
 * _getArsipRootFolder_() — Helper: ambil folder root arsip (dari config atau default).
 * Dipakai oleh arsipTahunPelajaran, getStatusArsipTahunan, getDaftarArsip.
 */
function _getArsipRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const configId = props.getProperty(PROP_ARSIP_FOLDER);
  if (configId) {
    try { return DriveApp.getFolderById(configId); } catch(e) { /* fallback */ }
  }
  // Default: folder bernama "JURNAL_ARSIP"
  const it = DriveApp.getFoldersByName('JURNAL_ARSIP');
  return it.hasNext() ? it.next() : privatkan_(DriveApp.createFolder('JURNAL_ARSIP'));
}

// =====================================================================
// KOP CETAK PER SEKOLAH (kode_sekolah)
// Satu gambar kop (letterhead) per kode_sekolah, diunggah SuperAdmin,
// dipakai otomatis saat guru dengan kode_sekolah yang sama Cetak Nilai
// (lihat getSetting() di Setting.js yang menyisipkan kop_url, dan
// buildAndPrint di scripts-nilai.html yang menampilkannya). Satu sekolah
// satu kop aktif (bukan multi-varian seperti SIPENA) — unggah ulang
// langsung mengganti gambar lama, baris lama tidak diduplikasi.
// =====================================================================
var KOP_SEKOLAH_SHEET  = 'KOP_SEKOLAH';
var KOP_SEKOLAH_HEADERS = ['kode_sekolah', 'image_url', 'updated_by', 'updated_at'];

function _ensureKopSekolahSheet_() {
  return _ensureRegistrySheet_(KOP_SEKOLAH_SHEET, KOP_SEKOLAH_HEADERS);
}

/**
 * _getKopUrlForKodeSekolah_(kodeSekolah)
 * Baca-saja, TANPA gerbang role — dipanggil getSetting() (Setting.js)
 * supaya SETIAP guru (bukan cuma SuperAdmin) otomatis dapat kop
 * sekolahnya sendiri saat Cetak Nilai, tanpa harus pilih manual.
 */
function _getKopUrlForKodeSekolah_(kodeSekolah) {
  const kode = String(kodeSekolah || '').trim();
  if (!kode) return '';
  const sh = _ensureKopSekolahSheet_();
  const idx = _getHeaderIndexMap_(sh);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idx.kode_sekolah] || '').trim() === kode) {
      return String(data[i][idx.image_url] || '').trim();
    }
  }
  return '';
}

function getKopSekolahList() {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const sh = _ensureKopSekolahSheet_();
  const idx = _getHeaderIndexMap_(sh);
  const data = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][idx.kode_sekolah]) continue;
    out.push({
      kode_sekolah: String(data[i][idx.kode_sekolah] || ''),
      image_url   : String(data[i][idx.image_url] || ''),
      updated_by  : String(data[i][idx.updated_by] || ''),
      updated_at  : data[i][idx.updated_at]
        ? Utilities.formatDate(new Date(data[i][idx.updated_at]), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : ''
    });
  }
  out.sort(function(a, b) { return a.kode_sekolah.localeCompare(b.kode_sekolah); });
  return out;
}

function uploadKopSekolah(kodeSekolah, payload) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  return _uploadKopSekolahCore_(kodeSekolah, payload, getAuth().email);
}

/**
 * _uploadKopSekolahCore_(kodeSekolah, payload, actorEmail)
 * Logika inti unggah kop — DIPISAH dari uploadKopSekolah() (gerbang
 * isSuperAdmin()) supaya bisa dipakai ulang oleh guru biasa lewat
 * guruUploadKopSekolahSaya() (Setting.js), yang gerbangnya beda (role
 * admin/guru sendiri, bukan cuma SuperAdmin) dan kode_sekolah-nya
 * di-resolve OTOMATIS dari akun yang login, bukan dipilih manual.
 */
function _uploadKopSekolahCore_(kodeSekolah, payload, actorEmail) {
  const auth = { email: String(actorEmail || '').toLowerCase().trim() };
  const kode = String(kodeSekolah || '').trim();
  if (!kode) throw new Error('Kode/Nama Sekolah wajib diisi.');
  if (!payload || !payload.data) throw new Error('File gambar tidak valid.');

  const kodeSafe = kode.replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 40) || 'SEKOLAH';
  const base64 = payload.data.split(',')[1];
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), payload.type, 'Kop_' + kodeSafe + '_' + payload.name);

  // Sengaja TIDAK bikin subfolder bertingkat (['Kop_Sekolah', kodeSafe]) —
  // folder.createFolder() pada folder hasil resolusi RESOURCE_MAP sempat
  // melempar "Access denied: DriveApp" tanpa ketahuan penyebabnya persis
  // (kemungkinan folder itu bukan milik/tidak writable penuh oleh akun
  // yang sedang login). uploadLogoSekolah() di Setting.js (pola yang
  // sudah TERBUKTI jalan) juga cuma simpan LANGSUNG di satu folder, tanpa
  // subfolder — disamakan di sini. Nama sekolah sudah ada di nama file
  // (Kop_<sekolah>_...) jadi tetap gampang dibedakan tanpa folder terpisah.
  // Fallback terakhir: kalau folder resource guru pun gagal diakses,
  // simpan langsung di root Drive akun yang login (operasi paling minim
  // izin — DriveApp.createFile() tanpa perlu cari/buat folder apa pun).
  let file;
  try {
    const folder = getUserResourceFolder_(auth.email, 'logo_folder', 'LOGO_JURNAL');
    file = folder.createFile(blob);
  } catch (folderErr) {
    file = DriveApp.createFile(blob);
  }

  // Domain sekolah (belajar.id, dsb) sering MEMBLOKIR berbagi "siapa saja
  // yang punya link" (ANYONE_WITH_LINK) lewat kebijakan admin Workspace —
  // operasi createFile() di atas biasanya tetap berhasil, tapi
  // setSharing(ANYONE_WITH_LINK) sendiri yang lempar "Access denied:
  // DriveApp". Coba yang lebih longgar dulu (ANYONE), turun ke yang
  // paling aman utk domain sekolah (siapa saja SATU domain dengan link),
  // dan kalau SEMUA cara berbagi gagal pun, jangan gagalkan upload-nya —
  // filenya tetap tersimpan, guru satu domain biasanya tetap bisa buka
  // lewat kebijakan default Workspace (anggota domain saling lihat).
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    try {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr2) { /* dibiarkan pakai permission default milik file */ }
  }
  const stableUrl = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';

  const sh = _ensureKopSekolahSheet_();
  const idx = _getHeaderIndexMap_(sh);
  const data = sh.getDataRange().getValues();
  let foundRow = -1;
  let oldUrl = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idx.kode_sekolah] || '').trim() === kode) {
      foundRow = i + 1;
      oldUrl = String(data[i][idx.image_url] || '');
      break;
    }
  }

  if (foundRow > -1) {
    sh.getRange(foundRow, idx.image_url + 1).setValue(stableUrl);
    sh.getRange(foundRow, idx.updated_by + 1).setValue(auth.email);
    sh.getRange(foundRow, idx.updated_at + 1).setValue(new Date());
  } else {
    sh.appendRow([kode, stableUrl, auth.email, new Date()]);
  }

  // Hapus file kop lama (kalau ada) supaya Drive SuperAdmin tidak numpuk.
  if (oldUrl) {
    try {
      const match = oldUrl.match(/[-\w]{25,}/);
      if (match) DriveApp.getFileById(match[0]).setTrashed(true);
    } catch (e) { /* file lama mungkin sudah dihapus manual, abaikan */ }
  }

  logAudit('UPLOAD_KOP_SEKOLAH', kode, stableUrl);
  return { kode_sekolah: kode, image_url: stableUrl };
}

function deleteKopSekolah(kodeSekolah) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const kode = String(kodeSekolah || '').trim();
  const sh = _ensureKopSekolahSheet_();
  const idx = _getHeaderIndexMap_(sh);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idx.kode_sekolah] || '').trim() === kode) {
      const url = String(data[i][idx.image_url] || '');
      sh.deleteRow(i + 1);
      try {
        const match = url.match(/[-\w]{25,}/);
        if (match) DriveApp.getFileById(match[0]).setTrashed(true);
      } catch (e) { /* non-critical */ }
      logAudit('DELETE_KOP_SEKOLAH', kode, '');
      return { ok: true };
    }
  }
  throw new Error('Kop untuk sekolah ini tidak ditemukan.');
}

// =====================================================================
// KELOLA SISWA LINTAS-GURU (SuperAdmin)
// SAG TIDAK punya roster siswa terpusat per sekolah (beda dari sistem
// lain yang mungkin dipakai) — tiap guru punya sheet SISWA sendiri di
// spreadsheet pribadinya. Jadi ini mengedit SISWA milik SATU guru yang
// dipilih SECARA LANGSUNG (lewat getSpreadsheet_({email}) yang sama
// dipakai Kepsek.js untuk Rekap Sekolah lintas-guru) — BUKAN roster
// gabungan yang otomatis tersinkron ke guru lain. Kalau beberapa guru
// mengajar kelas yang "sama" dengan mapel berbeda, masing-masing harus
// diperbarui terpisah.
// Kolom SISWA tetap (lihat Jurnal.js, SEMUA pembaca pakai indeks, bukan
// header): 0=Kelas, 1=no_absen, 2=NIS, 3=nama_lengkap, 4=jk,
// 5=owner_email, 6=tahun_pelajaran.
// =====================================================================

function superadminGetKelasListUntukGuru(guruEmail) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const email = String(guruEmail || '').toLowerCase().trim();
  if (!email) return [];
  const ss = getSpreadsheet_({ email: email });
  const sh = ss.getSheetByName('SISWA');
  if (!sh) return [];

  const period = getUserAcademicPeriod(email);
  const data = sh.getDataRange().getValues();
  const set = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!_siswaRowMatchesPeriode_(r, period.tahun_pelajaran)) continue;
    const k = String(r[0] || '').trim();
    if (k && k.toUpperCase() !== 'ALUMNI') set[k] = true;
  }
  return Object.keys(set).sort();
}

function superadminGetSiswaUntukKelola(guruEmail, kelas) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const email = String(guruEmail || '').toLowerCase().trim();
  const kls   = String(kelas || '').trim();
  if (!email || !kls) throw new Error('Pilih guru dan kelas.');

  const ss = getSpreadsheet_({ email: email });
  const sh = ss.getSheetByName('SISWA');
  if (!sh) return [];

  const period = getUserAcademicPeriod(email);
  const data = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0] || '').trim() !== kls) continue;
    if (!_siswaRowMatchesPeriode_(r, period.tahun_pelajaran)) continue;
    out.push({
      rowNumber: i + 1,
      no_absen : r[1] || '',
      nis      : r[2] || '',
      nama     : r[3] || '',
      aktif    : !_siswaNonaktif_(r),
      jk       : r[4] || ''
    });
  }
  out.sort(function(a, b) { return Number(a.no_absen) - Number(b.no_absen); });
  return out;
}

function superadminTambahSiswaKeKelas(guruEmail, kelas, data) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const email = String(guruEmail || '').toLowerCase().trim();
  const kls   = String(kelas || '').trim();
  if (!email || !kls) throw new Error('Pilih guru dan kelas.');
  const nama = String(data && data.nama || '').trim();
  if (!nama) throw new Error('Nama siswa wajib diisi.');

  const ss = getSpreadsheet_({ email: email });
  let sh = ss.getSheetByName('SISWA');
  if (!sh) {
    sh = ss.insertSheet('SISWA');
    sh.appendRow(['Kelas', 'no_absen', 'NIS', 'nama_lengkap', 'jk', 'owner_email', 'tahun_pelajaran']);
  }

  const period = getUserAcademicPeriod(email);
  sh.appendRow([
    kls,
    data.no_absen || '',
    data.nis || '',
    nama,
    data.jk || '',
    email,
    period.tahun_pelajaran || ''
  ]);

  _invalidateSiswaCacheForGuru_(email);
  _syncSiswaTambahKeRiwayat_({ nis: data.nis, nama, jk: data.jk }, period.tahun_pelajaran || '', period.semester || '', kls, email);
  logAudit('SUPERADMIN_TAMBAH_SISWA', email, kls + ' | ' + nama);
  return { ok: true };
}

function superadminHapusSiswaDariKelas(guruEmail, kelas, rowNumber, namaKonfirmasi) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const email = String(guruEmail || '').toLowerCase().trim();
  const kls   = String(kelas || '').trim();
  const row   = Number(rowNumber);
  if (!email || !kls || !row) throw new Error('Data tidak lengkap.');

  const ss = getSpreadsheet_({ email: email });
  const sh = ss.getSheetByName('SISWA');
  if (!sh) throw new Error('Guru ini belum punya data siswa.');

  const rowVals = sh.getRange(row, 1, 1, 7).getValues()[0];
  if (String(rowVals[0] || '').trim() !== kls) {
    throw new Error('Baris tidak cocok (data mungkin sudah berubah di tempat lain) — muat ulang daftar siswa.');
  }
  const namaBaris = String(rowVals[3] || '');
  if (namaKonfirmasi && namaBaris.trim() !== String(namaKonfirmasi).trim()) {
    throw new Error('Baris tidak cocok (data mungkin sudah berubah di tempat lain) — muat ulang daftar siswa.');
  }
  const nisBaris = String(rowVals[2] || '');

  sh.deleteRow(row);
  _invalidateSiswaCacheForGuru_(email);
  const period = getUserAcademicPeriod(email);
  _syncSiswaKeluarKeRiwayat_(nisBaris, namaBaris, period.tahun_pelajaran || '', period.semester || '', kls, email);
  logAudit('SUPERADMIN_HAPUS_SISWA', email, kls + ' | ' + namaBaris);
  return { ok: true };
}

/**
 * _invalidateSiswaCacheForGuru_(email)
 * invalidateCache_() bawaan (Code.js) selalu pakai email SESI SAAT INI —
 * tidak cocok dipakai di sini karena yang mengeksekusi SuperAdmin, bukan
 * guru targetnya. Hapus langsung cache SISWA milik guru target supaya dia
 * tidak melihat data basi (cache TTL 120s di getSheetCached) sampai TTL
 * itu habis sendiri.
 */
function _invalidateSiswaCacheForGuru_(email) {
  try {
    CacheService.getScriptCache().remove('SHEET_SISWA_' + String(email || '').toLowerCase().trim());
  } catch (e) { /* non-critical */ }
  // Best-effort: getUserCache() cuma bisa menghapus cache milik user yang
  // SEDANG EKSEKUSI (platform Apps Script tidak punya cara hapus cache
  // user LAIN dari jarak jauh) — jadi ini cuma ngefek kalau SuperAdmin
  // kebetulan menghapus siswa di akunnya sendiri (guruEmail == email yang
  // sedang login, kasus umum di app ini karena SuperAdmin biasanya juga
  // berperan sebagai guru). Tanpa ini, dashboard SuperAdmin sendiri bisa
  // nyangkut data lama sampai 5 menit (TTL DASH_ALL) walau SISWA sudah
  // ter-update, mirip bug Math.max yang pernah bikin Total Siswa nyangkut.
  try { CacheService.getUserCache().remove('DASH_ALL'); } catch (e) {}
}

/**
 * superadminCekDataNilaiMentah(guruEmail, kelas)
 * Diagnostik baca-saja — dump isi baris NILAI_SISWA milik satu guru untuk
 * satu kelas APA ADANYA (semua mapel/tahun/semester yang ada, tidak
 * difilter ke periode aktif seperti getKetuntasanPredikatKelas), plus
 * periode yang sedang AKTIF untuk guru itu sebagai pembanding. Dipakai
 * untuk mencari tahu kenapa Ketuntasan Kelas/Riwayat Nilai kosong padahal
 * guru merasa sudah menyimpan nilai — kemungkinan besar nilai_asli
 * memang masih kosong di sheet, ATAU tahun/semester baris tidak cocok
 * dengan periode aktif.
 */
function superadminCekDataNilaiMentah(guruEmail, kelas) {
  if (!isSuperAdmin()) throw new Error('AKSES_DITOLAK');
  const email = String(guruEmail || '').toLowerCase().trim();
  const kls   = String(kelas || '').trim();
  if (!email || !kls) throw new Error('Pilih guru dan kelas.');

  const period = getUserAcademicPeriod(email);
  const ss = getSpreadsheet_({ email: email });
  const sh = ss.getSheetByName('NILAI_SISWA');
  if (!sh) return { period_aktif: period, rows: [] };

  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { period_aktif: period, rows: [] };
  const h = data[0].map(function(x) { return String(x || '').toLowerCase().trim(); });
  const idx = {};
  h.forEach(function(name, i) { idx[name] = i; });

  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[idx.kelas] || '').trim() !== kls) continue;
    out.push({
      nama      : r[idx.nama_siswa] || '',
      mapel     : r[idx.mapel] || '',
      tahun     : r[idx.tahun] || '',
      semester  : r[idx.semester] || '',
      uh1       : r[idx.uh1], uh2: r[idx.uh2], uh3: r[idx.uh3],
      tgs1      : r[idx.tgs1], tgsk1: r[idx.tgsk1],
      pts       : r[idx.pts], pas: r[idx.pas], pat: r[idx.pat],
      rata_uh   : r[idx.rata_uh],
      nilai_fix : r[idx.nilai_fix],
      nilai_asli: r[idx.nilai_asli],
      nilai_akhir: r[idx.nilai_akhir]
    });
  }
  return { period_aktif: period, rows: out };
}