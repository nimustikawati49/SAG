/**
 * LiburResmi.js — tanggal merah, cuti bersama, dan hari raya di Bali yang sudah ditetapkan.
 * Berkas ini sama di SAG sekolah dan SAG Personal. Tambah tahun baru setelah SKB terbit
 * (biasanya September-Oktober); Idulfitri dan Iduladha bisa bergeser mengikuti Menteri Agama.
 *
 * Sumber 2026: SKB 1497/2/5 Tahun 2025 dan Kalender Pendidikan Provinsi Bali 2026/2027.
 * Sumber 2027: SKB 1205/3/2 Tahun 2026 dan SE Gubernur Bali B.30.800.1.6.2/74173/PK/BKPSDM.
 */
const LIBUR_RESMI_ = {
  nasional: {
    '2026-08-17': 'Proklamasi Kemerdekaan', '2026-08-25': 'Maulid Nabi Muhammad SAW', '2026-12-25': 'Natal',
    '2027-01-01': 'Tahun Baru 2027 Masehi', '2027-01-05': 'Isra Mikraj 1448 Hijriah', '2027-02-06': 'Tahun Baru Imlek 2578',
    '2027-03-08': 'Hari Suci Nyepi (Tahun Baru Saka 1949)', '2027-03-10': 'Idulfitri 1448 Hijriah', '2027-03-11': 'Idulfitri 1448 Hijriah',
    '2027-03-26': 'Wafat Yesus Kristus', '2027-03-28': 'Paskah', '2027-05-01': 'Hari Buruh Internasional',
    '2027-05-06': 'Kenaikan Yesus Kristus', '2027-05-17': 'Iduladha 1448 Hijriah', '2027-05-20': 'Hari Raya Waisak 2571 BE',
    '2027-06-01': 'Hari Lahir Pancasila', '2027-06-06': '1 Muharam 1449 Hijriah', '2027-08-15': 'Maulid Nabi Muhammad SAW',
    '2027-08-17': 'Proklamasi Kemerdekaan', '2027-12-25': 'Natal', '2027-12-26': 'Isra Mikraj 1449 Hijriah'
  },
  cuti: {
    '2026-12-24': 'Natal',
    '2027-02-05': 'Tahun Baru Imlek 2578', '2027-03-09': 'Idulfitri 1448 Hijriah', '2027-03-12': 'Idulfitri 1448 Hijriah',
    '2027-03-15': 'Idulfitri 1448 Hijriah', '2027-03-25': 'Wafat Yesus Kristus', '2027-05-18': 'Iduladha 1448 Hijriah',
    '2027-05-19': 'Hari Raya Waisak 2571 BE', '2027-12-24': 'Natal'
  },
  bali: {
    '2026-10-31': 'Hari Raya Suci Saraswati', '2026-11-04': 'Hari Raya Suci Pagerwesi',
    '2027-01-06': 'Hari Raya Suci Siwaratri', '2027-01-12': 'Penampahan Galungan', '2027-01-13': 'Hari Raya Suci Galungan',
    '2027-01-14': 'Umanis Galungan', '2027-01-22': 'Penampahan Kuningan', '2027-01-23': 'Hari Raya Suci Kuningan',
    '2027-03-07': 'Tawur Kesanga', '2027-03-09': 'Ngembak Geni', '2027-05-29': 'Hari Raya Suci Saraswati',
    '2027-06-02': 'Hari Raya Suci Pagerwesi', '2027-08-10': 'Penampahan Galungan', '2027-08-11': 'Hari Raya Suci Galungan',
    '2027-08-12': 'Umanis Galungan', '2027-08-20': 'Penampahan Kuningan', '2027-08-21': 'Hari Raya Suci Kuningan',
    '2027-12-25': 'Hari Raya Suci Saraswati', '2027-12-29': 'Hari Raya Suci Pagerwesi'
  }
};

/** { tanggal: { tanggal, keterangan, sumber } }; dua peristiwa pada satu tanggal digabung. */
function _petaLiburResmi_(denganBali) {
  const peta = {};
  ['nasional', 'cuti', 'bali'].forEach(function (jenis) {
    if (jenis === 'bali' && !denganBali) return;
    Object.keys(LIBUR_RESMI_[jenis]).forEach(function (t) {
      const ket = (jenis === 'cuti' ? 'Cuti bersama ' : '') + LIBUR_RESMI_[jenis][t];
      if (peta[t]) peta[t].keterangan += ', ' + ket;
      else peta[t] = { tanggal: t, keterangan: ket, sumber: jenis };
    });
  });
  return peta;
}

/**
 * Daftar resmi ditimpa isian guru: baris 'sekolah' mengganti keterangan, baris 'masuk'
 * berarti sekolah tetap masuk pada hari libur itu.
 */
function _gabungLibur_(isian, denganBali) {
  const peta = _petaLiburResmi_(denganBali);
  isian.forEach(function (b) {
    if (b.sumber !== 'masuk') peta[b.tanggal] = b;
    else if (peta[b.tanggal]) peta[b.tanggal] = { tanggal: b.tanggal, keterangan: peta[b.tanggal].keterangan, sumber: 'masuk' };
  });
  return Object.keys(peta).sort().map(function (t) { return peta[t]; });
}

/** Untuk kartu Jadwal Mengajar: libur minggu ini (peta) dan maksimal 5 libur berikutnya dalam 60 hari. */
function _liburJadwal_(daftar, sekarang, limaHari) {
  const hari = function (n) { return _formatTanggalISO_(new Date(sekarang.getFullYear(), sekarang.getMonth(), sekarang.getDate() + n)); };
  const h = sekarang.getDay(), senin = h === 0 ? -6 : 1 - h;
  const awal = hari(senin), akhir = hari(senin + 5), kini = hari(0), batas = hari(60);
  const libur = daftar.filter(function (b) { return b.sumber !== 'masuk'; }), minggu = {};
  libur.forEach(function (b) { if (b.tanggal >= awal && b.tanggal <= akhir) minggu[b.tanggal] = b.keterangan; });
  const depan = libur.filter(function (b) {
    const d = new Date(b.tanggal + 'T12:00:00').getDay();
    return b.tanggal >= kini && b.tanggal <= batas && d !== 0 && !(d === 6 && limaHari);
  }).slice(0, 5);
  return { minggu: minggu, depan: depan };
}
