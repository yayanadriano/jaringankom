// ===== BLOK: CONFIG =====
const APP_TITLE = 'Media Pembelajaran Interaktif Jaringan Komputer Kelas X TJKT';
const AUTH_SALT = 'TJKT_NETLEARN_2026_SALT';
const SESSION_DURATION_SEC = 21600; // 6 jam
const CACHE_DATA_TTL_SEC = 600; // 10 menit
const KKM_MINIMAL = 75;

const SHEETS = {
  Pengguna: ['ID', 'Dibuat', 'Username', 'Password', 'NamaLengkap', 'Role'],
  MateriJaringan: [
    'ID', 'Dibuat', 'KodeMateri', 'JudulMateri', 'KategoriTopik',
    'RingkasanMateri', 'KontenLengkap', 'TautanMedia', 'UrutanTampil',
    'Status', 'AdaTugas', 'InstruksiTugas'
  ],
  ProgresBelajar: [
    'ID', 'Dibuat', 'NIS', 'NamaSiswa', 'Kelas', 'MateriID',
    'StatusBaca', 'JawabanTugas', 'StatusTugas', 'StatusSelesai'
  ],
  SimulasiInteraktif: [
    'ID', 'Dibuat', 'MateriID', 'JudulSimulasi', 'JenisSimulasi',
    'InstruksiKasus', 'DaftarItem', 'KunciUrutanJawaban', 'Pembahasan', 'Status'
  ],
  BankSoal: [
    'ID', 'Dibuat', 'MateriID', 'Pertanyaan', 'OpsiA', 'OpsiB',
    'OpsiC', 'OpsiD', 'KunciJawaban', 'TingkatKesulitan', 'Pembahasan'
  ],
  HasilKuis: [
    'ID', 'Dibuat', 'NIS', 'NamaSiswa', 'Kelas', 'MateriID',
    'JumlahBenar', 'TotalSoal', 'SkorAkhir', 'StatusKKM'
  ]
};

const OPSI_VALID = {
  Role: ['Admin'],
  KategoriTopik: [
    'Konsep Jaringan',
    'Topologi',
    'Media Transmisi',
    'Perangkat Jaringan',
    'Pengalamatan IP'
  ],
  StatusMateri: ['Draft', 'Terbit'],
  AdaTugas: ['Ya', 'Tidak'],
  Kelas: ['X TJKT 1', 'X TJKT 2', 'X TJKT 3'],
  StatusBaca: ['Belum', 'Selesai'],
  StatusTugas: ['Tidak Ada', 'Belum', 'Selesai'],
  StatusSelesai: ['Belum', 'Selesai'],
  JenisSimulasi: [
    'Urutan Kabel UTP',
    'Pemilihan Topologi',
    'Identifikasi Perangkat',
    'Klasifikasi IP'
  ],
  StatusSimulasi: ['Aktif', 'Nonaktif'],
  KunciJawaban: ['A', 'B', 'C', 'D'],
  TingkatKesulitan: ['Mudah', 'Sedang', 'Sulit'],
  StatusKKM: ['Tuntas', 'Remedial']
};

const KOLOM_TEKS_FORMAT = {
  Pengguna: ['ID', 'Username', 'Password', 'NamaLengkap', 'Role'],
  MateriJaringan: ['ID', 'KodeMateri', 'JudulMateri', 'KategoriTopik', 'Status', 'AdaTugas'],
  ProgresBelajar: ['ID', 'NIS', 'NamaSiswa', 'Kelas', 'MateriID', 'StatusBaca', 'StatusTugas', 'StatusSelesai'],
  SimulasiInteraktif: ['ID', 'MateriID', 'JudulSimulasi', 'JenisSimulasi', 'Status'],
  BankSoal: ['ID', 'MateriID', 'KunciJawaban', 'TingkatKesulitan'],
  HasilKuis: ['ID', 'NIS', 'NamaSiswa', 'Kelas', 'MateriID', 'StatusKKM']
};
// ===== AKHIR BLOK: CONFIG =====

// ===== BLOK: HELPER =====
let _ssCache = null;

function getSs() {
  if (!_ssCache) {
    _ssCache = SpreadsheetApp.getActiveSpreadsheet();
  }
  return _ssCache;
}

function getSheetWajib(namaSheet) {
  const sheet = getSs().getSheetByName(namaSheet);
  if (!sheet) {
    throw new Error('Sheet "' + namaSheet + '" belum ditemukan. Jalankan fungsi setupDatabase terlebih dahulu.');
  }
  return sheet;
}

function sekarangText() {
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
}

function formatCellValue(val) {
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm');
  }
  return val === null || val === undefined ? '' : val;
}

function buatId(prefix, sheet) {
  const n = Math.max(sheet.getLastRow() - 1, 1);
  const pola = new RegExp('^' + prefix + '-(\\d+)$');
  let maks = 0;
  sheet.getRange(2, 1, n, 1).getValues().forEach(r => {
    const m = String(r[0]).match(pola);
    if (m) maks = Math.max(maks, Number(m[1]));
  });
  return prefix + '-' + String(maks + 1).padStart(3, '0');
}

function respon(fn) {
  try {
    return { ok: true, data: fn() };
  } catch (e) {
    return { ok: false, pesan: e.message, sesiHabis: !!e.sesiHabis };
  }
}

function cacheKeySheet(namaSheet) {
  return 'SHEET_DATA_' + namaSheet;
}

function bacaSemuaData(namaSheet) {
  const cache = CacheService.getScriptCache();
  const key = cacheKeySheet(namaSheet);
  const cached = cache.get(key);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      cache.remove(key);
    }
  }

  const sheet = getSheetWajib(namaSheet);
  const lastRow = sheet.getLastRow();
  const headers = SHEETS[namaSheet];
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const rowArr = values[i];
    if (!String(rowArr[0]).trim()) continue;
    const obj = { _rowIndex: i + 2 };
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = formatCellValue(rowArr[j]);
    }
    rows.push(obj);
  }

  try {
    const json = JSON.stringify(rows);
    if (json.length <= 90000) {
      cache.put(key, json, CACHE_DATA_TTL_SEC);
    }
  } catch (e) {
    // Abaikan jika gagal masuk cache
  }
  return rows;
}

function hapusCacheSheet(namaSheet) {
  const cache = CacheService.getScriptCache();
  cache.remove(cacheKeySheet(namaSheet));
}

function bersihkanCacheSemua() {
  const cache = CacheService.getScriptCache();
  const keys = Object.keys(SHEETS).map(nama => cacheKeySheet(nama));
  cache.removeAll(keys);
}

function tambahBaris(namaSheet, prefix, dataObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheetWajib(namaSheet);
    const headers = SHEETS[namaSheet];
    const idBaru = buatId(prefix, sheet);
    const waktu = sekarangText();

    const record = {};
    const rowValues = headers.map(h => {
      let val = '';
      if (h === 'ID') val = idBaru;
      else if (h === 'Dibuat') val = waktu;
      else val = dataObj[h] !== undefined && dataObj[h] !== null ? dataObj[h] : '';
      record[h] = val;
      return val;
    });

    const nextRow = Math.max(sheet.getLastRow() + 1, 2);
    sheet.getRange(nextRow, 1, 1, headers.length).setValues([rowValues]);
    hapusCacheSheet(namaSheet);
    return record;
  } finally {
    lock.releaseLock();
  }
}

function ubahBaris(namaSheet, id, dataObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheetWajib(namaSheet);
    const headers = SHEETS[namaSheet];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('Data tidak ditemukan.');

    const allValues = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    let targetIdx = -1;
    for (let i = 0; i < allValues.length; i++) {
      if (String(allValues[i][0]) === String(id)) {
        targetIdx = i;
        break;
      }
    }
    if (targetIdx === -1) {
      throw new Error('Data dengan ID "' + id + '" tidak ditemukan.');
    }

    const existingRow = allValues[targetIdx];
    const record = {};
    const updatedRow = headers.map((h, idx) => {
      let val = existingRow[idx];
      if (h !== 'ID' && h !== 'Dibuat' && dataObj[h] !== undefined) {
        val = dataObj[h];
      }
      record[h] = formatCellValue(val);
      return val;
    });

    sheet.getRange(targetIdx + 2, 1, 1, headers.length).setValues([updatedRow]);
    hapusCacheSheet(namaSheet);
    return record;
  } finally {
    lock.releaseLock();
  }
}

function hapusBaris(namaSheet, id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheetWajib(namaSheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('Data tidak ditemukan.');

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let targetRow = -1;
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        targetRow = i + 2;
        break;
      }
    }
    if (targetRow === -1) {
      throw new Error('Data dengan ID "' + id + '" tidak ditemukan.');
    }

    sheet.deleteRow(targetRow);
    hapusCacheSheet(namaSheet);
    return true;
  } finally {
    lock.releaseLock();
  }
}

function wajibIsi(nilai, label) {
  if (nilai === null || nilai === undefined || String(nilai).trim() === '') {
    throw new Error(label + ' wajib diisi.');
  }
  return String(nilai).trim();
}

function wajibPilihan(nilai, daftarValid, label) {
  const v = wajibIsi(nilai, label);
  if (daftarValid.indexOf(v) === -1) {
    throw new Error(label + ' tidak valid. Pilihan: ' + daftarValid.join(', ') + '.');
  }
  return v;
}

function wajibAngka(nilai, label, minVal) {
  if (nilai === null || nilai === undefined || String(nilai).trim() === '' || isNaN(Number(nilai))) {
    throw new Error(label + ' harus berupa angka.');
  }
  const num = Number(nilai);
  if (minVal !== undefined && num < minVal) {
    throw new Error(label + ' minimal bernilai ' + minVal + '.');
  }
  return num;
}
// ===== AKHIR BLOK: HELPER =====

// ===== BLOK: AUTH =====
function hashPassword(rawPassword) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    AUTH_SALT + String(rawPassword),
    Utilities.Charset.UTF_8
  );
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function cekSesi(token, roles) {
  const cache = CacheService.getScriptCache();
  const json = token ? cache.get('SESS_' + token) : null;
  if (!json) {
    const e = new Error('Sesi berakhir. Silakan masuk kembali.');
    e.sesiHabis = true;
    throw e;
  }
  cache.put('SESS_' + token, json, SESSION_DURATION_SEC);
  const user = JSON.parse(json);
  if (roles && roles.indexOf(user.role) === -1) {
    throw new Error('Anda tidak memiliki akses ke fitur ini.');
  }
  return user;
}

function loginAdmin(username, password) {
  return respon(function () {
    const u = wajibIsi(username, 'Username').toLowerCase();
    const p = wajibIsi(password, 'Password');

    const penggunaList = bacaSemuaData('Pengguna');
    const hashed = hashPassword(p);
    const ketemu = penggunaList.find(
      row => String(row.Username).trim().toLowerCase() === u && String(row.Password).trim() === hashed
    );

    if (!ketemu) {
      throw new Error('Username atau password tidak sesuai.');
    }

    const token = Utilities.getUuid();
    const sesiUser = {
      id: ketemu.ID,
      username: ketemu.Username,
      namaLengkap: ketemu.NamaLengkap,
      role: ketemu.Role
    };

    CacheService.getScriptCache().put('SESS_' + token, JSON.stringify(sesiUser), SESSION_DURATION_SEC);
    return { token: token, user: sesiUser };
  });
}

function logoutAdmin(token) {
  return respon(function () {
    if (token) {
      CacheService.getScriptCache().remove('SESS_' + token);
    }
    return true;
  });
}

function muatAwal(token) {
  return respon(function () {
    const user = cekSesi(token, ['Admin']);
    const materiList = bacaSemuaData('MateriJaringan')
      .sort((a, b) => Number(a.UrutanTampil) - Number(b.UrutanTampil))
      .map(m => ({
        ID: m.ID,
        KodeMateri: m.KodeMateri,
        JudulMateri: m.JudulMateri,
        KategoriTopik: m.KategoriTopik,
        UrutanTampil: Number(m.UrutanTampil),
        Status: m.Status
      }));

    const dashboard = hitungRingkasanDashboard();
    return {
      user: user,
      masterMateri: materiList,
      dashboard: dashboard
    };
  });
}
// ===== AKHIR BLOK: AUTH =====

// ===== BLOK: SETUP =====
function setupDatabase() {
  const ss = getSs();
  Object.keys(SHEETS).forEach(namaSheet => {
    const headers = SHEETS[namaSheet];
    let sheet = ss.getSheetByName(namaSheet);
    if (!sheet) {
      sheet = ss.insertSheet(namaSheet);
    }

    const currentHeader = sheet.getLastRow() >= 1
      ? sheet.getRange(1, 1, 1, headers.length).getValues()[0]
      : [];
    const headerCocok = headers.every((h, idx) => String(currentHeader[idx] || '') === h);
    if (!headerCocok) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }

    const teksCols = KOLOM_TEKS_FORMAT[namaSheet] || [];
    const maxRows = Math.max(sheet.getMaxRows() - 1, 1);
    teksCols.forEach(colName => {
      const colIdx = headers.indexOf(colName) + 1;
      if (colIdx > 0) {
        sheet.getRange(2, colIdx, maxRows, 1).setNumberFormat('@');
      }
    });
  });

  // Buat akun Admin awal jika belum ada
  const penggunaSheet = ss.getSheetByName('Pengguna');
  const lastRow = penggunaSheet.getLastRow();
  let adaAdmin = false;
  if (lastRow >= 2) {
    const users = penggunaSheet.getRange(2, 3, lastRow - 1, 1).getValues();
    adaAdmin = users.some(r => String(r[0]).trim().toLowerCase() === 'admin');
  }

  if (!adaAdmin) {
    const idAdmin = buatId('USR', penggunaSheet);
    const nextRow = Math.max(penggunaSheet.getLastRow() + 1, 2);
    penggunaSheet.getRange(nextRow, 1, 1, SHEETS.Pengguna.length).setValues([[
      idAdmin,
      sekarangText(),
      'admin',
      hashPassword('Admin@2026'),
      'Guru TJKT',
      'Admin'
    ]]);
  }

  bersihkanCacheSemua();
}
// ===== AKHIR BLOK: SETUP =====

// ===== BLOK: UJI =====
function isiDataContoh() {
  setupDatabase();
  const ss = getSs();

  // 1. MateriJaringan (5 baris)
  const sMateri = ss.getSheetByName('MateriJaringan');
  const materiIds = [];
  if (sMateri.getLastRow() < 2) {
    const contohMateri = [
      {
        KodeMateri: 'MAT-01 [CONTOH]',
        JudulMateri: 'Pengenalan Konsep Dasar Jaringan Komputer',
        KategoriTopik: 'Konsep Jaringan',
        RingkasanMateri: 'Memahami pengertian jaringan komputer, jenis LAN, MAN, WAN, serta manfaat berbagi sumber daya.',
        KontenLengkap: 'Jaringan komputer adalah sekumpulan dua atau lebih perangkat komputasi yang saling terhubung untuk bertukar data dan berbagi sumber daya. Berdasarkan jangkauan geografisnya, jaringan dibagi menjadi PAN, LAN (Local Area Network), MAN (Metropolitan Area Network), dan WAN (Wide Area Network).',
        TautanMedia: 'https://www.youtube.com/watch?v=3QhU9jd03a0',
        UrutanTampil: 1,
        Status: 'Terbit',
        AdaTugas: 'Ya',
        InstruksiTugas: 'Jelaskan perbedaan utama antara jaringan LAN dan WAN beserta contoh penerapannya di lingkungan sekolah.'
      },
      {
        KodeMateri: 'MAT-02 [CONTOH]',
        JudulMateri: 'Topologi Jaringan Fisik dan Logik',
        KategoriTopik: 'Topologi',
        RingkasanMateri: 'Mengenal karakteristik topologi Bus, Star, Ring, Mesh, dan Tree dalam perancangan LAN.',
        KontenLengkap: 'Topologi jaringan menggambarkan tata letak fisik maupun logika hubungan antar perangkat. Topologi Star paling umum digunakan pada laboratorium sekolah karena kemudahan pemeliharaan menggunakan Switch terpusat.',
        TautanMedia: 'https://www.youtube.com/watch?v=zbqrNg4C98U',
        UrutanTampil: 2,
        Status: 'Terbit',
        AdaTugas: 'Tidak',
        InstruksiTugas: ''
      },
      {
        KodeMateri: 'MAT-03 [CONTOH]',
        JudulMateri: 'Media Transmisi Kabel UTP dan Fiber Optik',
        KategoriTopik: 'Media Transmisi',
        RingkasanMateri: 'Membedakan standar pengkabelan TIA/EIA-568A dan 568B untuk kabel Straight-Through dan Cross-Over.',
        KontenLengkap: 'Media transmisi terpandu meliputi kabel Twisted Pair (UTP/STP), Coaxial, dan Fiber Optik. Pada kabel UTP Cat5e/Cat6, standar T568B digunakan pada kedua ujung untuk koneksi Straight-Through (PC ke Switch).',
        TautanMedia: 'https://www.youtube.com/watch?v=lullzS740wI',
        UrutanTampil: 3,
        Status: 'Terbit',
        AdaTugas: 'Ya',
        InstruksiTugas: 'Tuliskan urutan warna kabel UTP standar T568B dari pin 1 hingga pin 8 secara berurutan.'
      },
      {
        KodeMateri: 'MAT-04 [CONTOH]',
        JudulMateri: 'Perangkat Keras Jaringan Komputer',
        KategoriTopik: 'Perangkat Jaringan',
        RingkasanMateri: 'Memahami fungsi NIC, Hub, Switch, Router, dan Access Point pada lapisan jaringan.',
        KontenLengkap: 'Switch bekerja pada lapisan Data Link (Layer 2 OSI) untuk meneruskan frame berdasarkan MAC Address, sedangkan Router bekerja pada lapisan Network (Layer 3 OSI) untuk menghubungkan segmen jaringan yang berbeda berdasarkan IP Address.',
        TautanMedia: 'https://www.youtube.com/watch?v=1z0ULvg_pW8',
        UrutanTampil: 4,
        Status: 'Terbit',
        AdaTugas: 'Tidak',
        InstruksiTugas: ''
      },
      {
        KodeMateri: 'MAT-05 [CONTOH]',
        JudulMateri: 'Dasar Pengalamatan IPv4 dan Subnetting',
        KategoriTopik: 'Pengalamatan IP',
        RingkasanMateri: 'Mengklasifikasikan kelas IPv4 (Kelas A, B, C), Network ID, Host ID, dan Subnet Mask.',
        KontenLengkap: 'Alamat IPv4 terdiri dari 32 bit yang dibagi menjadi 4 oktet. Kelas C memiliki rentang oktet pertama 192-223 dengan subnet mask default 255.255.255.0 (/24) yang menyediakan 254 host aktif.',
        TautanMedia: 'https://www.youtube.com/watch?v=s_Ntt6eTn94',
        UrutanTampil: 5,
        Status: 'Terbit',
        AdaTugas: 'Ya',
        InstruksiTugas: 'Tentukan Network ID, Broadcast ID, dan jumlah host valid untuk alamat IP 192.168.10.25/24.'
      }
    ];
    contohMateri.forEach(item => {
      const rec = tambahBaris('MateriJaringan', 'MAT', item);
      materiIds.push(rec.ID);
    });
  } else {
    bacaSemuaData('MateriJaringan').forEach(m => materiIds.push(m.ID));
  }

  const m1 = materiIds[0] || 'MAT-001';
  const m2 = materiIds[1] || m1;
  const m3 = materiIds[2] || m1;
  const m4 = materiIds[3] || m1;
  const m5 = materiIds[4] || m1;

  // 2. SimulasiInteraktif (5 baris)
  const sSim = ss.getSheetByName('SimulasiInteraktif');
  if (sSim.getLastRow() < 2) {
    const contohSimulasi = [
      {
        MateriID: m3,
        JudulSimulasi: 'Susun Urutan Warna Kabel UTP T568B [CONTOH]',
        JenisSimulasi: 'Urutan Kabel UTP',
        InstruksiKasus: 'Urutkan susunan 8 pin warna kabel UTP standar TIA/EIA-568B dari pin 1 sampai pin 8.',
        DaftarItem: 'Putih Oranye;Oranye;Putih Hijau;Biru;Putih Biru;Hijau;Putih Coklat;Coklat',
        KunciUrutanJawaban: 'Putih Oranye;Oranye;Putih Hijau;Biru;Putih Biru;Hijau;Putih Coklat;Coklat',
        Pembahasan: 'Standar T568B berurutan: Putih Oranye, Oranye, Putih Hijau, Biru, Putih Biru, Hijau, Putih Coklat, Coklat.',
        Status: 'Aktif'
      },
      {
        MateriID: m2,
        JudulSimulasi: 'Langkah Instalasi Topologi Star Lab Komputer [CONTOH]',
        JenisSimulasi: 'Pemilihan Topologi',
        InstruksiKasus: 'Urutkan langkah pemasangan jaringan topologi Star untuk 20 unit PC laboratorium.',
        DaftarItem: 'Siapkan Switch pusat;Pasang kabel UTP ke tiap NIC PC;Hubungkan ujung kabel ke port Switch;Uji koneksi dengan perintah ping',
        KunciUrutanJawaban: 'Siapkan Switch pusat;Pasang kabel UTP ke tiap NIC PC;Hubungkan ujung kabel ke port Switch;Uji koneksi dengan perintah ping',
        Pembahasan: 'Topologi Star berpusat pada Switch sebagai konsentrator lalu dihubungkan ke masing-masing node PC.',
        Status: 'Aktif'
      },
      {
        MateriID: m4,
        JudulSimulasi: 'Alur Paket Data Antar Jaringan Berbeda [CONTOH]',
        JenisSimulasi: 'Identifikasi Perangkat',
        InstruksiKasus: 'Urutkan perangkat yang dilalui paket data dari PC klien menuju server internet.',
        DaftarItem: 'NIC pada PC Klien;Switch Lantai;Router Gateway;Modem ISP',
        KunciUrutanJawaban: 'NIC pada PC Klien;Switch Lantai;Router Gateway;Modem ISP',
        Pembahasan: 'Data keluar dari NIC menuju Switch lokal, diteruskan ke Router gateway, lalu keluar melalui Modem ISP.',
        Status: 'Aktif'
      },
      {
        MateriID: m5,
        JudulSimulasi: 'Urutan Kelas Alamat IPv4 dari Oktet Awal Terkecil [CONTOH]',
        JenisSimulasi: 'Klasifikasi IP',
        InstruksiKasus: 'Urutkan kelas alamat IPv4 berdasarkan nilai oktet pertama dari yang terkecil hingga terbesar.',
        DaftarItem: 'Kelas A (1-126);Kelas B (128-191);Kelas C (192-223);Kelas D Multicast (224-239)',
        KunciUrutanJawaban: 'Kelas A (1-126);Kelas B (128-191);Kelas C (192-223);Kelas D Multicast (224-239)',
        Pembahasan: 'Oktet pertama membagi kelas IPv4 secara berurutan dari Kelas A, B, C, hingga D.',
        Status: 'Aktif'
      },
      {
        MateriID: m1,
        JudulSimulasi: 'Urutan Skala Jaringan dari Terkecil ke Terbesar [CONTOH]',
        JenisSimulasi: 'Pemilihan Topologi',
        InstruksiKasus: 'Urutkan cakupan geografis jaringan komputer mulai dari jarak terdekat hingga global.',
        DaftarItem: 'PAN (Personal Area Network);LAN (Local Area Network);MAN (Metropolitan Area Network);WAN (Wide Area Network)',
        KunciUrutanJawaban: 'PAN (Personal Area Network);LAN (Local Area Network);MAN (Metropolitan Area Network);WAN (Wide Area Network)',
        Pembahasan: 'Urutan cakupan area jaringan dimulai dari PAN, LAN, MAN, hingga WAN.',
        Status: 'Aktif'
      }
    ];
    contohSimulasi.forEach(item => tambahBaris('SimulasiInteraktif', 'SIM', item));
  }

  // 3. BankSoal (5 baris)
  const sSoal = ss.getSheetByName('BankSoal');
  if (sSoal.getLastRow() < 2) {
    const contohSoal = [
      {
        MateriID: m1,
        Pertanyaan: 'Jaringan komputer yang mencakup area terbatas seperti satu ruang laboratorium atau satu gedung sekolah disebut... [CONTOH]',
        OpsiA: 'LAN (Local Area Network)',
        OpsiB: 'MAN (Metropolitan Area Network)',
        OpsiC: 'WAN (Wide Area Network)',
        OpsiD: 'PAN (Personal Area Network)',
        KunciJawaban: 'A',
        TingkatKesulitan: 'Mudah',
        Pembahasan: 'LAN mencakup area lokal terbatas seperti ruang kelas, kantor, atau gedung sekolah.'
      },
      {
        MateriID: m2,
        Pertanyaan: 'Topologi jaringan yang menggunakan satu perangkat terpusat berupa Switch sehingga kerusakan satu kabel klien tidak mematikan seluruh jaringan adalah... [CONTOH]',
        OpsiA: 'Topologi Bus',
        OpsiB: 'Topologi Ring',
        OpsiC: 'Topologi Star',
        OpsiD: 'Topologi Daisy Chain',
        KunciJawaban: 'C',
        TingkatKesulitan: 'Mudah',
        Pembahasan: 'Topologi Star memusatkan koneksi pada Switch sehingga gangguan pada satu jalur tidak memengaruhi node lain.'
      },
      {
        MateriID: m3,
        Pertanyaan: 'Warna kabel pada pin nomor 1 dan pin nomor 2 pada standar pengkabelan TIA/EIA-568B adalah... [CONTOH]',
        OpsiA: 'Putih Hijau dan Hijau',
        OpsiB: 'Putih Oranye dan Oranye',
        OpsiC: 'Putih Biru dan Biru',
        OpsiD: 'Putih Coklat dan Coklat',
        KunciJawaban: 'B',
        TingkatKesulitan: 'Sedang',
        Pembahasan: 'Pada standar T568B, pin 1 adalah Putih Oranye dan pin 2 adalah Oranye.'
      },
      {
        MateriID: m4,
        Pertanyaan: 'Perangkat jaringan yang bertugas menghubungkan dua jaringan dengan segmen IP berbeda dan menentukan rute terbaik pengiriman paket adalah... [CONTOH]',
        OpsiA: 'Repeater',
        OpsiB: 'Hub',
        OpsiC: 'Router',
        OpsiD: 'Patch Panel',
        KunciJawaban: 'C',
        TingkatKesulitan: 'Sedang',
        Pembahasan: 'Router bekerja pada Layer 3 OSI untuk melakukan routing antar segmen jaringan IP yang berbeda.'
      },
      {
        MateriID: m5,
        Pertanyaan: 'Alamat IP 192.168.1.10 dengan subnet mask 255.255.255.0 termasuk dalam pengalamatan IPv4... [CONTOH]',
        OpsiA: 'Kelas A',
        OpsiB: 'Kelas B',
        OpsiC: 'Kelas C',
        OpsiD: 'Kelas D',
        KunciJawaban: 'C',
        TingkatKesulitan: 'Mudah',
        Pembahasan: 'Oktet pertama bernilai 192 berada pada rentang 192-223 yang merupakan IPv4 Kelas C.'
      }
    ];
    contohSoal.forEach(item => tambahBaris('BankSoal', 'SOAL', item));
  }

  // 4. ProgresBelajar (5 baris)
  const sProgres = ss.getSheetByName('ProgresBelajar');
  if (sProgres.getLastRow() < 2) {
    const contohProgres = [
      {
        NIS: '20261001',
        NamaSiswa: 'Rizky Pratama [CONTOH]',
        Kelas: 'X TJKT 1',
        MateriID: m1,
        StatusBaca: 'Selesai',
        JawabanTugas: 'LAN mencakup area gedung sekolah, sedangkan WAN menghubungkan jaringan antar kota atau negara.',
        StatusTugas: 'Selesai',
        StatusSelesai: 'Selesai'
      },
      {
        NIS: '20261001',
        NamaSiswa: 'Rizky Pratama [CONTOH]',
        Kelas: 'X TJKT 1',
        MateriID: m2,
        StatusBaca: 'Selesai',
        JawabanTugas: '',
        StatusTugas: 'Tidak Ada',
        StatusSelesai: 'Selesai'
      },
      {
        NIS: '20261002',
        NamaSiswa: 'Siti Nurhaliza [CONTOH]',
        Kelas: 'X TJKT 1',
        MateriID: m1,
        StatusBaca: 'Selesai',
        JawabanTugas: 'LAN digunakan untuk jaringan lokal laboratorium, WAN memakai infrastruktur ISP untuk jarak jauh.',
        StatusTugas: 'Selesai',
        StatusSelesai: 'Selesai'
      },
      {
        NIS: '20261003',
        NamaSiswa: 'Ahmad Fauzi [CONTOH]',
        Kelas: 'X TJKT 2',
        MateriID: m1,
        StatusBaca: 'Selesai',
        JawabanTugas: 'LAN memiliki kecepatan tinggi di area lokal, sedangkan WAN jangkauannya luas.',
        StatusTugas: 'Selesai',
        StatusSelesai: 'Selesai'
      },
      {
        NIS: '20261004',
        NamaSiswa: 'Nabila Putri [CONTOH]',
        Kelas: 'X TJKT 3',
        MateriID: m1,
        StatusBaca: 'Selesai',
        JawabanTugas: '',
        StatusTugas: 'Belum',
        StatusSelesai: 'Belum'
      }
    ];
    contohProgres.forEach(item => tambahBaris('ProgresBelajar', 'PRG', item));
  }

  // 5. HasilKuis (5 baris)
  const sHasil = ss.getSheetByName('HasilKuis');
  if (sHasil.getLastRow() < 2) {
    const contohHasil = [
      {
        NIS: '20261001',
        NamaSiswa: 'Rizky Pratama [CONTOH]',
        Kelas: 'X TJKT 1',
        MateriID: m1,
        JumlahBenar: 1,
        TotalSoal: 1,
        SkorAkhir: 100,
        StatusKKM: 'Tuntas'
      },
      {
        NIS: '20261002',
        NamaSiswa: 'Siti Nurhaliza [CONTOH]',
        Kelas: 'X TJKT 1',
        MateriID: m2,
        JumlahBenar: 1,
        TotalSoal: 1,
        SkorAkhir: 100,
        StatusKKM: 'Tuntas'
      },
      {
        NIS: '20261003',
        NamaSiswa: 'Ahmad Fauzi [CONTOH]',
        Kelas: 'X TJKT 2',
        MateriID: m3,
        JumlahBenar: 0,
        TotalSoal: 1,
        SkorAkhir: 0,
        StatusKKM: 'Remedial'
      },
      {
        NIS: '20261004',
        NamaSiswa: 'Nabila Putri [CONTOH]',
        Kelas: 'X TJKT 3',
        MateriID: m4,
        JumlahBenar: 1,
        TotalSoal: 1,
        SkorAkhir: 100,
        StatusKKM: 'Tuntas'
      },
      {
        NIS: '20261005',
        NamaSiswa: 'Dimas Saputra [CONTOH]',
        Kelas: 'X TJKT 2',
        MateriID: m5,
        JumlahBenar: 1,
        TotalSoal: 1,
        SkorAkhir: 100,
        StatusKKM: 'Tuntas'
      }
    ];
    contohHasil.forEach(item => tambahBaris('HasilKuis', 'KUI', item));
  }

  bersihkanCacheSemua();
}

function hapusDataContoh() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSs();
    Object.keys(SHEETS).forEach(namaSheet => {
      if (namaSheet === 'Pengguna') return;
      const sheet = ss.getSheetByName(namaSheet);
      if (!sheet || sheet.getLastRow() < 2) return;

      const lastRow = sheet.getLastRow();
      const numCols = SHEETS[namaSheet].length;
      const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();

      for (let i = values.length - 1; i >= 0; i--) {
        const adaTagContoh = values[i].some(cell => String(cell).indexOf('[CONTOH]') !== -1);
        if (adaTagContoh) {
          sheet.deleteRow(i + 2);
        }
      }
    });
    bersihkanCacheSemua();
  } finally {
    lock.releaseLock();
  }
}

function ujiSistem() {
  const hasil = [];
  function catat(namaUji, lulus, ket) {
    hasil.push((lulus ? 'LULUS' : 'GAGAL') + ' | ' + namaUji + (ket ? ' -> ' + ket : ''));
  }

  try {
    setupDatabase();
    const ss = getSs();

    // 1. Cek sheet & header sesuai CONFIG
    Object.keys(SHEETS).forEach(namaSheet => {
      const sheet = ss.getSheetByName(namaSheet);
      if (!sheet) {
        catat('Sheet ' + namaSheet, false, 'Sheet tidak ditemukan');
        return;
      }
      const expected = SHEETS[namaSheet];
      const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0];
      const cocok = expected.every((h, idx) => String(actual[idx]) === h);
      catat('Header ' + namaSheet, cocok, cocok ? '' : 'Header tidak sesuai CONFIG');
    });

    // 2. Cek login Admin awal
    const resLogin = loginAdmin('admin', 'Admin@2026');
    const loginOk = resLogin && resLogin.ok && resLogin.data && resLogin.data.token;
    catat('Login Admin Awal', !!loginOk, loginOk ? '' : (resLogin && resLogin.pesan));
    if (!loginOk) {
      Logger.log(hasil.join('\n'));
      return;
    }
    const token = resLogin.data.token;

    // 3. Siklus CRUD MateriJaringan
    const resMatTambah = simpanMateri(token, {
      KodeMateri: 'UJI-999',
      JudulMateri: 'Materi Uji Sistem',
      KategoriTopik: 'Konsep Jaringan',
      RingkasanMateri: 'Ringkasan uji',
      KontenLengkap: 'Konten uji sistem',
      TautanMedia: '',
      UrutanTampil: 999,
      Status: 'Draft',
      AdaTugas: 'Tidak',
      InstruksiTugas: ''
    });
    catat('Tambah MateriJaringan', resMatTambah.ok, resMatTambah.pesan || '');
    const idMatUji = resMatTambah.ok ? resMatTambah.data.ID : null;

    if (idMatUji) {
      const resMatUbah = simpanMateri(token, {
        ID: idMatUji,
        KodeMateri: 'UJI-999',
        JudulMateri: 'Materi Uji Sistem Revisi',
        KategoriTopik: 'Topologi',
        RingkasanMateri: 'Ringkasan uji',
        KontenLengkap: 'Konten uji sistem',
        TautanMedia: '',
        UrutanTampil: 999,
        Status: 'Draft',
        AdaTugas: 'Tidak',
        InstruksiTugas: ''
      });
      catat('Ubah MateriJaringan', resMatUbah.ok, resMatUbah.pesan || '');

      // Siklus CRUD SimulasiInteraktif
      const resSimTambah = simpanSimulasi(token, {
        MateriID: idMatUji,
        JudulSimulasi: 'Simulasi Uji',
        JenisSimulasi: 'Urutan Kabel UTP',
        InstruksiKasus: 'Urutkan langkah uji',
        DaftarItem: 'Langkah 1;Langkah 2',
        KunciUrutanJawaban: 'Langkah 1;Langkah 2',
        Pembahasan: 'Pembahasan uji',
        Status: 'Aktif'
      });
      catat('Tambah SimulasiInteraktif', resSimTambah.ok, resSimTambah.pesan || '');
      if (resSimTambah.ok) {
        const resSimHapus = hapusSimulasi(token, resSimTambah.data.ID);
        catat('Hapus SimulasiInteraktif', resSimHapus.ok, resSimHapus.pesan || '');
      }

      // Siklus CRUD BankSoal
      const resSoalTambah = simpanBankSoal(token, {
        MateriID: idMatUji,
        Pertanyaan: 'Pertanyaan uji?',
        OpsiA: 'A',
        OpsiB: 'B',
        OpsiC: 'C',
        OpsiD: 'D',
        KunciJawaban: 'A',
        TingkatKesulitan: 'Mudah',
        Pembahasan: 'Pembahasan uji'
      });
      catat('Tambah BankSoal', resSoalTambah.ok, resSoalTambah.pesan || '');
      if (resSoalTambah.ok) {
        const resSoalHapus = hapusBankSoal(token, resSoalTambah.data.ID);
        catat('Hapus BankSoal', resSoalHapus.ok, resSoalHapus.pesan || '');
      }

      const resMatHapus = hapusMateri(token, idMatUji);
      catat('Hapus MateriJaringan', resMatHapus.ok, resMatHapus.pesan || '');
    }

    // 4. Cek fungsi baca setiap menu & portal siswa
    catat('Baca Portal Siswa', muatPortalSiswa('', '', '').ok, '');
    catat('Baca M1 Dashboard', muatDashboard(token).ok, '');
    catat('Baca M2 Materi', muatMateri(token).ok, '');
    catat('Baca M3 Simulasi', muatSimulasi(token).ok, '');
    catat('Baca M4 Bank Soal', muatBankSoal(token).ok, '');
    catat('Baca M5 Rekap Siswa', muatRekapSiswa(token).ok, '');

    logoutAdmin(token);
  } catch (err) {
    catat('Eksekusi ujiSistem', false, err.message);
  }

  Logger.log(hasil.join('\n'));
}
// ===== AKHIR BLOK: UJI =====

// ===== BLOK: PORTAL_SISWA =====
function susunStatusMateriSiswa(materiTerbit, progresSiswaList) {
  const mapProgres = {};
  progresSiswaList.forEach(p => {
    mapProgres[String(p.MateriID)] = p;
  });

  const hasil = [];
  for (let i = 0; i < materiTerbit.length; i++) {
    const m = materiTerbit[i];
    const prog = mapProgres[String(m.ID)] || null;
    const terbuka = i === 0 ? true : hasil[i - 1].statusSelesai === 'Selesai';

    const statusBaca = prog ? String(prog.StatusBaca || 'Belum') : 'Belum';
    const statusTugas = m.AdaTugas === 'Ya'
      ? (prog ? String(prog.StatusTugas || 'Belum') : 'Belum')
      : 'Tidak Ada';
    const statusSelesai = prog ? String(prog.StatusSelesai || 'Belum') : 'Belum';

    hasil.push({
      ID: m.ID,
      KodeMateri: m.KodeMateri,
      JudulMateri: m.JudulMateri,
      KategoriTopik: m.KategoriTopik,
      RingkasanMateri: m.RingkasanMateri,
      KontenLengkap: terbuka ? m.KontenLengkap : '',
      TautanMedia: terbuka ? m.TautanMedia : '',
      UrutanTampil: Number(m.UrutanTampil),
      AdaTugas: m.AdaTugas,
      InstruksiTugas: terbuka ? m.InstruksiTugas : '',
      terbuka: terbuka,
      statusBaca: statusBaca,
      jawabanTugas: prog ? String(prog.JawabanTugas || '') : '',
      statusTugas: statusTugas,
      statusSelesai: statusSelesai
    });
  }
  return hasil;
}

function muatPortalSiswa(nis, namaSiswa, kelas) {
  return respon(function () {
    const nisClean = String(nis || '').trim();
    const allMateri = bacaSemuaData('MateriJaringan');
    const materiTerbit = allMateri
      .filter(m => String(m.Status) === 'Terbit')
      .sort((a, b) => Number(a.UrutanTampil) - Number(b.UrutanTampil));

    const mapMateri = {};
    allMateri.forEach(m => {
      mapMateri[String(m.ID)] = m;
    });

    const progresSiswa = nisClean
      ? bacaSemuaData('ProgresBelajar').filter(p => String(p.NIS).trim() === nisClean)
      : [];

    const materiSiswa = susunStatusMateriSiswa(materiTerbit, progresSiswa);

    const simulasiAktif = bacaSemuaData('SimulasiInteraktif')
      .filter(s => String(s.Status) === 'Aktif')
      .map(s => {
        const mat = mapMateri[String(s.MateriID)] || {};
        return {
          ID: s.ID,
          MateriID: s.MateriID,
          JudulMateri: mat.JudulMateri || '-',
          JudulSimulasi: s.JudulSimulasi,
          JenisSimulasi: s.JenisSimulasi,
          InstruksiKasus: s.InstruksiKasus,
          DaftarItem: s.DaftarItem
        };
      });

    const allSoal = bacaSemuaData('BankSoal');
    const jumlahSoalPerMateri = {};
    allSoal.forEach(so => {
      const mid = String(so.MateriID);
      jumlahSoalPerMateri[mid] = (jumlahSoalPerMateri[mid] || 0) + 1;
    });

    const daftarModulKuis = materiTerbit
      .filter(m => (jumlahSoalPerMateri[String(m.ID)] || 0) > 0)
      .map(m => ({
        ID: m.ID,
        KodeMateri: m.KodeMateri,
        JudulMateri: m.JudulMateri,
        KategoriTopik: m.KategoriTopik,
        jumlahSoal: jumlahSoalPerMateri[String(m.ID)] || 0
      }));

    return {
      identitas: {
        NIS: nisClean,
        NamaSiswa: String(namaSiswa || '').trim(),
        Kelas: String(kelas || '').trim()
      },
      materiList: materiSiswa,
      simulasiList: simulasiAktif,
      modulKuisList: daftarModulKuis
    };
  });
}

function selesaiBacaMateri(payload) {
  return respon(function () {
    const p = payload || {};
    const nis = wajibIsi(p.NIS, 'NIS');
    const namaSiswa = wajibIsi(p.NamaSiswa, 'Nama Siswa');
    const kelas = wajibPilihan(p.Kelas, OPSI_VALID.Kelas, 'Kelas');
    const materiId = wajibIsi(p.MateriID, 'MateriID');

    const materiTerbit = bacaSemuaData('MateriJaringan')
      .filter(m => String(m.Status) === 'Terbit')
      .sort((a, b) => Number(a.UrutanTampil) - Number(b.UrutanTampil));

    const targetIdx = materiTerbit.findIndex(m => String(m.ID) === materiId);
    if (targetIdx === -1) {
      throw new Error('Materi tidak ditemukan atau belum diterbitkan.');
    }

    const progresSiswa = bacaSemuaData('ProgresBelajar').filter(
      row => String(row.NIS).trim() === nis
    );
    const statusList = susunStatusMateriSiswa(materiTerbit, progresSiswa);
    if (!statusList[targetIdx].terbuka) {
      throw new Error('Materi ini masih terkunci. Selesaikan materi sebelumnya terlebih dahulu.');
    }

    const targetMateri = materiTerbit[targetIdx];
    const existing = progresSiswa.find(row => String(row.MateriID) === materiId);

    const statusTugasBaru = targetMateri.AdaTugas === 'Ya'
      ? (existing && existing.StatusTugas === 'Selesai' ? 'Selesai' : 'Belum')
      : 'Tidak Ada';
    const statusSelesaiBaru = statusTugasBaru === 'Selesai' || statusTugasBaru === 'Tidak Ada'
      ? 'Selesai'
      : 'Belum';

    if (existing) {
      ubahBaris('ProgresBelajar', existing.ID, {
        NamaSiswa: namaSiswa,
        Kelas: kelas,
        StatusBaca: 'Selesai',
        StatusTugas: statusTugasBaru,
        StatusSelesai: statusSelesaiBaru
      });
    } else {
      tambahBaris('ProgresBelajar', 'PRG', {
        NIS: nis,
        NamaSiswa: namaSiswa,
        Kelas: kelas,
        MateriID: materiId,
        StatusBaca: 'Selesai',
        JawabanTugas: '',
        StatusTugas: statusTugasBaru,
        StatusSelesai: statusSelesaiBaru
      });
    }

    return muatPortalSiswa(nis, namaSiswa, kelas).data;
  });
}

function kirimTugasMateri(payload) {
  return respon(function () {
    const p = payload || {};
    const nis = wajibIsi(p.NIS, 'NIS');
    const namaSiswa = wajibIsi(p.NamaSiswa, 'Nama Siswa');
    const kelas = wajibPilihan(p.Kelas, OPSI_VALID.Kelas, 'Kelas');
    const materiId = wajibIsi(p.MateriID, 'MateriID');
    const jawabanTugas = wajibIsi(p.JawabanTugas, 'Jawaban Tugas');

    const materiTerbit = bacaSemuaData('MateriJaringan')
      .filter(m => String(m.Status) === 'Terbit')
      .sort((a, b) => Number(a.UrutanTampil) - Number(b.UrutanTampil));

    const targetIdx = materiTerbit.findIndex(m => String(m.ID) === materiId);
    if (targetIdx === -1) {
      throw new Error('Materi tidak ditemukan atau belum diterbitkan.');
    }

    const targetMateri = materiTerbit[targetIdx];
    if (targetMateri.AdaTugas !== 'Ya') {
      throw new Error('Materi ini tidak memiliki tugas.');
    }

    const progresSiswa = bacaSemuaData('ProgresBelajar').filter(
      row => String(row.NIS).trim() === nis
    );
    const statusList = susunStatusMateriSiswa(materiTerbit, progresSiswa);
    if (!statusList[targetIdx].terbuka) {
      throw new Error('Materi ini masih terkunci. Selesaikan materi sebelumnya terlebih dahulu.');
    }

    const existing = progresSiswa.find(row => String(row.MateriID) === materiId);
    const statusBacaSaatIni = existing && existing.StatusBaca === 'Selesai' ? 'Selesai' : 'Belum';
    const statusSelesaiBaru = statusBacaSaatIni === 'Selesai' ? 'Selesai' : 'Belum';

    if (existing) {
      ubahBaris('ProgresBelajar', existing.ID, {
        NamaSiswa: namaSiswa,
        Kelas: kelas,
        JawabanTugas: jawabanTugas,
        StatusTugas: 'Selesai',
        StatusSelesai: statusSelesaiBaru
      });
    } else {
      tambahBaris('ProgresBelajar', 'PRG', {
        NIS: nis,
        NamaSiswa: namaSiswa,
        Kelas: kelas,
        MateriID: materiId,
        StatusBaca: 'Belum',
        JawabanTugas: jawabanTugas,
        StatusTugas: 'Selesai',
        StatusSelesai: 'Belum'
      });
    }

    return muatPortalSiswa(nis, namaSiswa, kelas).data;
  });
}

function periksaSimulasiSiswa(simulasiId, jawabanUrutan) {
  return respon(function () {
    const sid = wajibIsi(simulasiId, 'ID Simulasi');
    const jawaban = wajibIsi(jawabanUrutan, 'Urutan Jawaban');

    const sim = bacaSemuaData('SimulasiInteraktif').find(
      s => String(s.ID) === sid && String(s.Status) === 'Aktif'
    );
    if (!sim) {
      throw new Error('Skenario simulasi tidak ditemukan atau tidak aktif.');
    }

    const kunciArr = String(sim.KunciUrutanJawaban)
      .split(';')
      .map(x => x.trim())
      .filter(Boolean);
    const jawabArr = String(jawaban)
      .split(';')
      .map(x => x.trim())
      .filter(Boolean);

    let cocok = 0;
    for (let i = 0; i < kunciArr.length; i++) {
      if (jawabArr[i] && jawabArr[i].toLowerCase() === kunciArr[i].toLowerCase()) {
        cocok++;
      }
    }

    const benarSemua = kunciArr.length > 0 && cocok === kunciArr.length && jawabArr.length === kunciArr.length;
    const skor = kunciArr.length > 0 ? Math.round((cocok / kunciArr.length) * 100) : 0;

    return {
      benar: benarSemua,
      cocok: cocok,
      total: kunciArr.length,
      skor: skor,
      kunciUrutan: kunciArr.join(' -> '),
      pembahasan: sim.Pembahasan
    };
  });
}

function muatSoalKuisSiswa(materiId) {
  return respon(function () {
    const mid = wajibIsi(materiId, 'MateriID');
    const soalList = bacaSemuaData('BankSoal')
      .filter(s => String(s.MateriID) === mid)
      .map(s => ({
        ID: s.ID,
        Pertanyaan: s.Pertanyaan,
        OpsiA: s.OpsiA,
        OpsiB: s.OpsiB,
        OpsiC: s.OpsiC,
        OpsiD: s.OpsiD,
        TingkatKesulitan: s.TingkatKesulitan
      }));

    if (soalList.length === 0) {
      throw new Error('Belum tersedia soal kuis untuk materi ini.');
    }
    return soalList;
  });
}

function kirimJawabanKuis(payload) {
  return respon(function () {
    const p = payload || {};
    const nis = wajibIsi(p.NIS, 'NIS');
    const namaSiswa = wajibIsi(p.NamaSiswa, 'Nama Siswa');
    const kelas = wajibPilihan(p.Kelas, OPSI_VALID.Kelas, 'Kelas');
    const materiId = wajibIsi(p.MateriID, 'MateriID');
    const jawabanMap = p.jawaban || {};

    const soalList = bacaSemuaData('BankSoal').filter(s => String(s.MateriID) === materiId);
    if (soalList.length === 0) {
      throw new Error('Soal kuis untuk materi ini tidak ditemukan.');
    }

    let jumlahBenar = 0;
    const detailEvaluasi = soalList.map(soal => {
      const jawabSiswa = String(jawabanMap[soal.ID] || '').trim().toUpperCase();
      const kunci = String(soal.KunciJawaban).trim().toUpperCase();
      const benar = jawabSiswa === kunci;
      if (benar) jumlahBenar++;
      return {
        ID: soal.ID,
        Pertanyaan: soal.Pertanyaan,
        jawabanSiswa: jawabSiswa || '-',
        kunciJawaban: kunci,
        benar: benar,
        pembahasan: soal.Pembahasan
      };
    });

    const totalSoal = soalList.length;
    const skorAkhir = Math.round((jumlahBenar / totalSoal) * 100);
    const statusKKM = skorAkhir >= KKM_MINIMAL ? 'Tuntas' : 'Remedial';

    const rec = tambahBaris('HasilKuis', 'KUI', {
      NIS: nis,
      NamaSiswa: namaSiswa,
      Kelas: kelas,
      MateriID: materiId,
      JumlahBenar: jumlahBenar,
      TotalSoal: totalSoal,
      SkorAkhir: skorAkhir,
      StatusKKM: statusKKM
    });

    return {
      hasil: rec,
      detail: detailEvaluasi
    };
  });
}
// ===== AKHIR BLOK: PORTAL_SISWA =====

// ===== BLOK: M1_DASHBOARD =====
function hitungRingkasanDashboard() {
  const materiList = bacaSemuaData('MateriJaringan');
  const simulasiList = bacaSemuaData('SimulasiInteraktif');
  const soalList = bacaSemuaData('BankSoal');
  const hasilList = bacaSemuaData('HasilKuis');

  const modulTerbit = materiList.filter(m => String(m.Status) === 'Terbit').length;
  const simulasiAktif = simulasiList.filter(s => String(s.Status) === 'Aktif').length;
  const totalSoal = soalList.length;
  const totalPengerjaan = hasilList.length;

  let totalSkor = 0;
  let jumlahTuntas = 0;
  let jumlahRemedial = 0;

  const kelasStats = {};
  OPSI_VALID.Kelas.forEach(k => {
    kelasStats[k] = { totalSkor: 0, count: 0 };
  });

  const modulStats = {};
  const mapMateri = {};
  materiList.forEach(m => {
    mapMateri[String(m.ID)] = m;
  });

  hasilList.forEach(h => {
    const skor = Number(h.SkorAkhir) || 0;
    totalSkor += skor;
    if (String(h.StatusKKM) === 'Tuntas') jumlahTuntas++;
    else jumlahRemedial++;

    const kls = String(h.Kelas);
    if (kelasStats[kls]) {
      kelasStats[kls].totalSkor += skor;
      kelasStats[kls].count++;
    }

    const mid = String(h.MateriID);
    if (!modulStats[mid]) {
      modulStats[mid] = { totalSkor: 0, count: 0, tuntas: 0 };
    }
    modulStats[mid].totalSkor += skor;
    modulStats[mid].count++;
    if (String(h.StatusKKM) === 'Tuntas') modulStats[mid].tuntas++;
  });

  const rataRataSkor = totalPengerjaan > 0
    ? Math.round((totalSkor / totalPengerjaan) * 10) / 10
    : 0;

  const grafikKelas = OPSI_VALID.Kelas.map(k => {
    const st = kelasStats[k];
    return {
      kelas: k,
      rataRata: st.count > 0 ? Math.round((st.totalSkor / st.count) * 10) / 10 : 0,
      jumlahPengerjaan: st.count
    };
  });

  const grafikKKM = {
    Tuntas: jumlahTuntas,
    Remedial: jumlahRemedial
  };

  const analitikModulTerendah = Object.keys(modulStats)
    .map(mid => {
      const st = modulStats[mid];
      const mat = mapMateri[mid] || { KodeMateri: '-', JudulMateri: 'Materi Terhapus' };
      return {
        MateriID: mid,
        KodeMateri: mat.KodeMateri,
        JudulMateri: mat.JudulMateri,
        jumlahPengerjaan: st.count,
        rataRataSkor: Math.round((st.totalSkor / st.count) * 10) / 10,
        persenTuntas: Math.round((st.tuntas / st.count) * 100)
      };
    })
    .sort((a, b) => a.rataRataSkor - b.rataRataSkor);

  return {
    kartu: {
      modulTerbit: modulTerbit,
      simulasiAktif: simulasiAktif,
      totalSoal: totalSoal,
      totalPengerjaan: totalPengerjaan,
      rataRataSkor: rataRataSkor
    },
    grafikKelas: grafikKelas,
    grafikKKM: grafikKKM,
    analitikModulTerendah: analitikModulTerendah
  };
}

function muatDashboard(token) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    return hitungRingkasanDashboard();
  });
}
// ===== AKHIR BLOK: M1_DASHBOARD =====

// ===== BLOK: M2_MATERI =====
function muatMateri(token) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    return bacaSemuaData('MateriJaringan').sort(
      (a, b) => Number(a.UrutanTampil) - Number(b.UrutanTampil)
    );
  });
}

function simpanMateri(token, data) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const d = data || {};
    const id = String(d.ID || '').trim();

    const kodeMateri = wajibIsi(d.KodeMateri, 'Kode Materi');
    const judulMateri = wajibIsi(d.JudulMateri, 'Judul Materi');
    const kategoriTopik = wajibPilihan(d.KategoriTopik, OPSI_VALID.KategoriTopik, 'Kategori Topik');
    const ringkasanMateri = wajibIsi(d.RingkasanMateri, 'Ringkasan Materi');
    const kontenLengkap = wajibIsi(d.KontenLengkap, 'Konten Lengkap');
    const tautanMedia = String(d.TautanMedia || '').trim();
    const urutanTampil = wajibAngka(d.UrutanTampil, 'Urutan Tampil', 1);
    const status = wajibPilihan(d.Status, OPSI_VALID.StatusMateri, 'Status');
    const adaTugas = wajibPilihan(d.AdaTugas, OPSI_VALID.AdaTugas, 'Ada Tugas');
    const instruksiTugas = adaTugas === 'Ya'
      ? wajibIsi(d.InstruksiTugas, 'Instruksi Tugas')
      : String(d.InstruksiTugas || '').trim();

    const semuaMateri = bacaSemuaData('MateriJaringan');
    const duplikat = semuaMateri.find(
      m => String(m.KodeMateri).trim().toLowerCase() === kodeMateri.toLowerCase() && String(m.ID) !== id
    );
    if (duplikat) {
      throw new Error('Kode Materi "' + kodeMateri + '" sudah digunakan.');
    }

    const payload = {
      KodeMateri: kodeMateri,
      JudulMateri: judulMateri,
      KategoriTopik: kategoriTopik,
      RingkasanMateri: ringkasanMateri,
      KontenLengkap: kontenLengkap,
      TautanMedia: tautanMedia,
      UrutanTampil: urutanTampil,
      Status: status,
      AdaTugas: adaTugas,
      InstruksiTugas: instruksiTugas
    };

    return id ? ubahBaris('MateriJaringan', id, payload) : tambahBaris('MateriJaringan', 'MAT', payload);
  });
}

function hapusMateri(token, id) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const targetId = wajibIsi(id, 'ID Materi');

    const jmlSim = bacaSemuaData('SimulasiInteraktif').filter(s => String(s.MateriID) === targetId).length;
    const jmlSoal = bacaSemuaData('BankSoal').filter(s => String(s.MateriID) === targetId).length;
    const jmlProgres = bacaSemuaData('ProgresBelajar').filter(p => String(p.MateriID) === targetId).length;
    const jmlHasil = bacaSemuaData('HasilKuis').filter(h => String(h.MateriID) === targetId).length;

    const totalRelasi = jmlSim + jmlSoal + jmlProgres + jmlHasil;
    if (totalRelasi > 0) {
      throw new Error(
        'Materi masih dipakai pada ' + totalRelasi + ' data terkait (simulasi/soal/progres/nilai). Ubah statusnya menjadi Draft.'
      );
    }

    return hapusBaris('MateriJaringan', targetId);
  });
}
// ===== AKHIR BLOK: M2_MATERI =====

// ===== BLOK: M3_SIMULASI =====
function muatSimulasi(token) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const mapMateri = {};
    bacaSemuaData('MateriJaringan').forEach(m => {
      mapMateri[String(m.ID)] = m;
    });

    return bacaSemuaData('SimulasiInteraktif').map(s => {
      const mat = mapMateri[String(s.MateriID)] || {};
      return Object.assign({}, s, {
        KodeMateri: mat.KodeMateri || '-',
        JudulMateri: mat.JudulMateri || '-'
      });
    });
  });
}

function simpanSimulasi(token, data) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const d = data || {};
    const id = String(d.ID || '').trim();

    const materiId = wajibIsi(d.MateriID, 'Materi Terkait');
    const judulSimulasi = wajibIsi(d.JudulSimulasi, 'Judul Simulasi');
    const jenisSimulasi = wajibPilihan(d.JenisSimulasi, OPSI_VALID.JenisSimulasi, 'Jenis Simulasi');
    const instruksiKasus = wajibIsi(d.InstruksiKasus, 'Instruksi Kasus');
    const daftarItem = wajibIsi(d.DaftarItem, 'Daftar Item');
    const kunciUrutanJawaban = wajibIsi(d.KunciUrutanJawaban, 'Kunci Urutan Jawaban');
    const pembahasan = wajibIsi(d.Pembahasan, 'Pembahasan');
    const status = wajibPilihan(d.Status, OPSI_VALID.StatusSimulasi, 'Status');

    const materiAda = bacaSemuaData('MateriJaringan').some(m => String(m.ID) === materiId);
    if (!materiAda) {
      throw new Error('Materi terkait tidak ditemukan.');
    }

    const items = daftarItem.split(';').map(x => x.trim()).filter(Boolean);
    const kuncis = kunciUrutanJawaban.split(';').map(x => x.trim()).filter(Boolean);
    if (items.length < 2 || kuncis.length < 2) {
      throw new Error('Daftar Item dan Kunci Urutan Jawaban minimal berisi 2 item dipisahkan tanda titik koma (;).');
    }

    const payload = {
      MateriID: materiId,
      JudulSimulasi: judulSimulasi,
      JenisSimulasi: jenisSimulasi,
      InstruksiKasus: instruksiKasus,
      DaftarItem: items.join(';'),
      KunciUrutanJawaban: kuncis.join(';'),
      Pembahasan: pembahasan,
      Status: status
    };

    const saved = id
      ? ubahBaris('SimulasiInteraktif', id, payload)
      : tambahBaris('SimulasiInteraktif', 'SIM', payload);

    const mat = bacaSemuaData('MateriJaringan').find(m => String(m.ID) === materiId) || {};
    return Object.assign({}, saved, {
      KodeMateri: mat.KodeMateri || '-',
      JudulMateri: mat.JudulMateri || '-'
    });
  });
}

function hapusSimulasi(token, id) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const targetId = wajibIsi(id, 'ID Simulasi');
    return hapusBaris('SimulasiInteraktif', targetId);
  });
}
// ===== AKHIR BLOK: M3_SIMULASI =====

// ===== BLOK: M4_BANK_SOAL =====
function muatBankSoal(token) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const mapMateri = {};
    bacaSemuaData('MateriJaringan').forEach(m => {
      mapMateri[String(m.ID)] = m;
    });

    return bacaSemuaData('BankSoal').map(s => {
      const mat = mapMateri[String(s.MateriID)] || {};
      return Object.assign({}, s, {
        KodeMateri: mat.KodeMateri || '-',
        JudulMateri: mat.JudulMateri || '-'
      });
    });
  });
}

function simpanBankSoal(token, data) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const d = data || {};
    const id = String(d.ID || '').trim();

    const materiId = wajibIsi(d.MateriID, 'Materi Terkait');
    const pertanyaan = wajibIsi(d.Pertanyaan, 'Pertanyaan');
    const opsiA = wajibIsi(d.OpsiA, 'Opsi A');
    const opsiB = wajibIsi(d.OpsiB, 'Opsi B');
    const opsiC = wajibIsi(d.OpsiC, 'Opsi C');
    const opsiD = wajibIsi(d.OpsiD, 'Opsi D');
    const kunciJawaban = wajibPilihan(
      String(d.KunciJawaban || '').toUpperCase(),
      OPSI_VALID.KunciJawaban,
      'Kunci Jawaban'
    );
    const tingkatKesulitan = wajibPilihan(
      d.TingkatKesulitan,
      OPSI_VALID.TingkatKesulitan,
      'Tingkat Kesulitan'
    );
    const pembahasan = wajibIsi(d.Pembahasan, 'Pembahasan');

    const materiAda = bacaSemuaData('MateriJaringan').some(m => String(m.ID) === materiId);
    if (!materiAda) {
      throw new Error('Materi terkait tidak ditemukan.');
    }

    const payload = {
      MateriID: materiId,
      Pertanyaan: pertanyaan,
      OpsiA: opsiA,
      OpsiB: opsiB,
      OpsiC: opsiC,
      OpsiD: opsiD,
      KunciJawaban: kunciJawaban,
      TingkatKesulitan: tingkatKesulitan,
      Pembahasan: pembahasan
    };

    const saved = id
      ? ubahBaris('BankSoal', id, payload)
      : tambahBaris('BankSoal', 'SOAL', payload);

    const mat = bacaSemuaData('MateriJaringan').find(m => String(m.ID) === materiId) || {};
    return Object.assign({}, saved, {
      KodeMateri: mat.KodeMateri || '-',
      JudulMateri: mat.JudulMateri || '-'
    });
  });
}

function hapusBankSoal(token, id) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const targetId = wajibIsi(id, 'ID Soal');
    return hapusBaris('BankSoal', targetId);
  });
}
// ===== AKHIR BLOK: M4_BANK_SOAL =====

// ===== BLOK: M5_REKAP_SISWA =====
function muatRekapSiswa(token) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const mapMateri = {};
    bacaSemuaData('MateriJaringan').forEach(m => {
      mapMateri[String(m.ID)] = m;
    });

    const hasilKuis = bacaSemuaData('HasilKuis')
      .map(h => {
        const mat = mapMateri[String(h.MateriID)] || {};
        return Object.assign({}, h, {
          KodeMateri: mat.KodeMateri || '-',
          JudulMateri: mat.JudulMateri || '-'
        });
      })
      .reverse();

    const progresBelajar = bacaSemuaData('ProgresBelajar')
      .map(p => {
        const mat = mapMateri[String(p.MateriID)] || {};
        return Object.assign({}, p, {
          KodeMateri: mat.KodeMateri || '-',
          JudulMateri: mat.JudulMateri || '-'
        });
      })
      .reverse();

    return {
      hasilKuis: hasilKuis,
      progresBelajar: progresBelajar
    };
  });
}

function hapusHasilKuis(token, id) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const targetId = wajibIsi(id, 'ID Hasil Kuis');
    return hapusBaris('HasilKuis', targetId);
  });
}

function hapusProgresBelajar(token, id) {
  return respon(function () {
    cekSesi(token, ['Admin']);
    const targetId = wajibIsi(id, 'ID Progres Belajar');
    return hapusBaris('ProgresBelajar', targetId);
  });
}
// ===== AKHIR BLOK: M5_REKAP_SISWA =====

// ===== BLOK: ENTRY_POINT =====
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
// ===== AKHIR BLOK: ENTRY_POINT =====
