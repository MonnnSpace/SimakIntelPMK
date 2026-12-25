
/************************************************************
 * SIMAK INTELDAKIM PAMEKASAN
 * Sistem Manajemen Administrasi Kegiatan
 * Seksi Intelijen dan Penindakan Keimigrasian
 *
 * Database:
 * 1. DATA_SPRINT
 * 2. PENGELUARAN
 * 3. Nama_Petugas
 ************************************************************/


// ==========================================================
// KONFIGURASI DATABASE
// ==========================================================

const NAMA_SHEET_SPRINT = 'DATA_SPRINT';
const NAMA_SHEET_PENGELUARAN = 'PENGELUARAN';
const NAMA_SHEET_PETUGAS = 'Nama_Petugas';

const HEADER_SPRINT = [
  'No',
  'ID Kegiatan',
  'Nama Sprint',
  'No Sprint',
  'Tanggal Sprint',
  'Tanggal Kegiatan',
  'Lokasi Kegiatan',
  'Nama Petugas',
  'Kategori Kegiatan',
  'Tanggal Kegiatan Sampai'
];

const HEADER_PENGELUARAN = [
  'ID Pengeluaran',
  'ID Kegiatan',
  'No Sprint',
  'Tanggal Pengeluaran',
  'Keterangan',
  'Kategori Pengeluaran',
  'Nominal',
  'Nama Petugas'
];

const HEADER_PETUGAS = [
  'Nama Petugas',
  'NIP Petugas',
  'Jabatan',
  'Pangkat/Golongan',
  'Seksi'
];


// ==========================================================
// WEB APP
// ==========================================================

function doGet() {
  setupDatabase();

  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('SIMAK INTELDAKIM PAMEKASAN')
    .setXFrameOptionsMode(
      HtmlService.XFrameOptionsMode.ALLOWALL
    );
}


// ==========================================================
// DATABASE SETUP
// ==========================================================

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error(
      'Spreadsheet tidak ditemukan. Pastikan Apps Script terhubung dengan Google Spreadsheet.'
    );
  }

  buatSheetJikaBelumAda(
    ss,
    NAMA_SHEET_SPRINT,
    HEADER_SPRINT
  );

  buatSheetJikaBelumAda(
    ss,
    NAMA_SHEET_PENGELUARAN,
    HEADER_PENGELUARAN
  );

  buatSheetJikaBelumAda(
    ss,
    NAMA_SHEET_PETUGAS,
    HEADER_PETUGAS
  );

  return 'Database SIMAK INTELDAKIM berhasil disiapkan.';
}


function buatSheetJikaBelumAda(ss, namaSheet, headers) {
  let sheet = ss.getSheetByName(namaSheet);

  if (!sheet) {
    sheet = ss.insertSheet(namaSheet);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    ).setValues([headers]);

    formatHeader(sheet, headers.length);

    return sheet;
  }

  const jumlahKolom = Math.max(
    sheet.getLastColumn(),
    headers.length
  );

  const headerLama = sheet.getRange(
    1,
    1,
    1,
    jumlahKolom
  ).getValues()[0];

  const kosong = headerLama.every(function(v) {
    return v === '';
  });

  if (kosong) {
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    ).setValues([headers]);

    formatHeader(sheet, headers.length);

    return sheet;
  }

  // Memastikan header wajib tersedia.
  // Header lama tidak ditimpa agar data sebelumnya aman.
  headers.forEach(function(header) {
    if (headerLama.indexOf(header) === -1) {
      const kolomBaru = sheet.getLastColumn() + 1;

      sheet.getRange(1, kolomBaru).setValue(header);
    }
  });

  formatHeader(sheet, sheet.getLastColumn());

  return sheet;
}


function formatHeader(sheet, jumlahKolom) {
  sheet.getRange(1, 1, 1, jumlahKolom)
    .setBackground('#102D50')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 35);
}


function getSheet(namaSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(namaSheet);

  if (!sheet) {
    throw new Error(
      'Sheet "' + namaSheet + '" tidak ditemukan. Jalankan setupDatabase() terlebih dahulu.'
    );
  }

  return sheet;
}


// ==========================================================
// HELPER HEADER DAN DATA
// ==========================================================

function getHeaderMap(sheet) {
  const jumlahKolom = sheet.getLastColumn();

  if (jumlahKolom < 1) {
    throw new Error('Header sheet tidak ditemukan.');
  }

  const headers = sheet.getRange(
    1,
    1,
    1,
    jumlahKolom
  ).getValues()[0];

  const map = {};

  headers.forEach(function(header, index) {
    if (header) {
      map[String(header).trim()] = index;
    }
  });

  return map;
}


function getValue(row, map, namaHeader) {
  const index = map[namaHeader];

  if (index === undefined) {
    return '';
  }

  return row[index];
}


function setValue(row, map, namaHeader, value) {
  const index = map[namaHeader];

  if (index === undefined) {
    throw new Error(
      'Kolom "' + namaHeader + '" tidak ditemukan.'
    );
  }

  row[index] = value;
}


function getSemuaData(sheet) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const lastColumn = sheet.getLastColumn();

  return sheet.getRange(
    2,
    1,
    lastRow - 1,
    lastColumn
  ).getValues();
}


function tanggalUntukDatabase(value) {
  if (!value) {
    return '';
  }

  if (value instanceof Date) {
    return value;
  }

  const teks = String(value).trim();

  const match = teks.match(
    /^(\d{4})-(\d{2})-(\d{2})$/
  );

  if (match) {
    return new Date(
      Number(match[1]),
      Number(match[2]) - 1,
      Number(match[3])
    );
  }

  const hasil = new Date(teks);

  if (isNaN(hasil.getTime())) {
    throw new Error('Format tanggal tidak valid: ' + teks);
  }

  return hasil;
}


function tanggalUntukTampilan(value) {
  if (!value) {
    return '';
  }

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd'
    );
  }

  const teks = String(value);

  const match = teks.match(
    /^(\d{4}-\d{2}-\d{2})/
  );

  if (match) {
    return match[1];
  }

  const hasil = new Date(teks);

  if (isNaN(hasil.getTime())) {
    return teks;
  }

  return Utilities.formatDate(
    hasil,
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );
}


function normalisasiNamaPetugas(data) {
  if (!Array.isArray(data)) {
    return [];
  }

  const hasil = [];
  const sudahAda = {};

  data.forEach(function(nama) {
    const teks = String(nama || '').trim();

    if (!teks) {
      return;
    }

    const kunci = teks.toLowerCase();

    if (!sudahAda[kunci]) {
      sudahAda[kunci] = true;
      hasil.push(teks);
    }
  });

  return hasil;
}


function buatId(prefix) {
  return prefix + '-' + Utilities.getUuid();
}


function angkaNominal(value) {
  const nominal = Number(value);

  if (!isFinite(nominal) || nominal < 0) {
    throw new Error('Nominal pengeluaran tidak valid.');
  }

  return nominal;
}


// ==========================================================
// DATA PETUGAS
// ==========================================================

function getDaftarPetugas() {
  setupDatabase();

  const sheet = getSheet(NAMA_SHEET_PETUGAS);
  const map = getHeaderMap(sheet);
  const rows = getSemuaData(sheet);

  return rows
    .filter(function(row) {
      return String(
        getValue(row, map, 'Nama Petugas') || ''
      ).trim() !== '';
    })
    .map(function(row) {
      return {
        nama: String(
          getValue(row, map, 'Nama Petugas') || ''
        ),

        nip: String(
          getValue(row, map, 'NIP Petugas') || ''
        ),

        jabatan: String(
          getValue(row, map, 'Jabatan') || ''
        ),

        pangkat: String(
          getValue(row, map, 'Pangkat/Golongan') || ''
        ),

        seksi: String(
          getValue(row, map, 'Seksi') || ''
        )
      };
    });
}


function simpanPetugas(data) {
  if (!data) {
    throw new Error('Data petugas tidak ditemukan.');
  }

  const nama = String(data.nama || '').trim();
  const nip = String(data.nip || '').trim();
  const jabatan = String(data.jabatan || '').trim();
  const pangkat = String(data.pangkat || '').trim();
  const seksi = String(data.seksi || '').trim();

  if (!nama || !nip) {
    throw new Error(
      'Nama dan NIP petugas wajib diisi.'
    );
  }

  setupDatabase();

  const sheet = getSheet(NAMA_SHEET_PETUGAS);
  const map = getHeaderMap(sheet);
  const rows = getSemuaData(sheet);

  // Cek NIP agar tidak terjadi duplikasi.
  const nipSudahAda = rows.some(function(row) {
    return String(
      getValue(row, map, 'NIP Petugas') || ''
    ).trim() === nip;
  });

  if (nipSudahAda) {
    throw new Error(
      'NIP petugas sudah terdaftar dalam database.'
    );
  }

  const rowBaru = new Array(
    sheet.getLastColumn()
  ).fill('');

  setValue(rowBaru, map, 'Nama Petugas', nama);
  setValue(rowBaru, map, 'NIP Petugas', nip);
  setValue(rowBaru, map, 'Jabatan', jabatan);
  setValue(rowBaru, map, 'Pangkat/Golongan', pangkat);
  setValue(rowBaru, map, 'Seksi', seksi);

  sheet.appendRow(rowBaru);

  return {
    success: true,
    message: 'Data petugas berhasil disimpan.'
  };
}


// ==========================================================
// SIMPAN KEGIATAN SPRINT
// ==========================================================

function simpanKegiatan(data) {
  if (!data) {
    throw new Error('Data kegiatan tidak ditemukan.');
  }

  setupDatabase();

  const namaSprint = String(
    data.namaSprint || ''
  ).trim();

  const noSprint = String(
    data.noSprint || ''
  ).trim();

  const tanggalSprint = data.tanggalSprint;
  const kategoriKegiatan = String(
    data.kategoriKegiatan || ''
  ).trim();

  const tanggalMulai = data.tanggalMulai;
  const tanggalSelesai = data.tanggalSelesai;

  const lokasi = String(
    data.lokasi || ''
  ).trim();

  const petugas = normalisasiNamaPetugas(
    data.petugas
  );

  const pengeluaran = Array.isArray(data.pengeluaran)
    ? data.pengeluaran
    : [];

  // Validasi data utama.
  if (
    !namaSprint ||
    !noSprint ||
    !tanggalSprint ||
    !kategoriKegiatan ||
    !tanggalMulai ||
    !tanggalSelesai ||
    !lokasi
  ) {
    throw new Error(
      'Mohon lengkapi seluruh identitas kegiatan Sprint.'
    );
  }

  if (petugas.length === 0) {
    throw new Error(
      'Pilih minimal satu petugas pelaksana.'
    );
  }

  if (pengeluaran.length === 0) {
    throw new Error(
      'Tambahkan minimal satu rincian pengeluaran.'
    );
  }

  const tanggalSprintDB = tanggalUntukDatabase(
    tanggalSprint
  );

  const tanggalMulaiDB = tanggalUntukDatabase(
    tanggalMulai
  );

  const tanggalSelesaiDB = tanggalUntukDatabase(
    tanggalSelesai
  );

  if (tanggalSelesaiDB < tanggalMulaiDB) {
    throw new Error(
      'Tanggal selesai tidak boleh lebih awal dari tanggal mulai.'
    );
  }

  // Validasi petugas harus terdaftar.
  const daftarTerdaftar = getDaftarPetugas().map(
    function(p) {
      return p.nama.toLowerCase();
    }
  );

  petugas.forEach(function(nama) {
    if (daftarTerdaftar.indexOf(nama.toLowerCase()) === -1) {
      throw new Error(
        'Petugas "' + nama + '" tidak ditemukan dalam daftar petugas.'
      );
    }
  });

  // Validasi rincian pengeluaran.
  const pengeluaranBersih = pengeluaran.map(
    function(item, index) {
      const namaPetugas = String(
        item.petugas || ''
      ).trim();

      const tanggal = item.tanggal;
      const keterangan = String(
        item.keterangan || ''
      ).trim();

      const kategori = String(
        item.kategori || ''
      ).trim();

      const nominal = angkaNominal(item.nominal);

      if (
        !namaPetugas ||
        !tanggal ||
        !keterangan ||
        !kategori ||
        nominal <= 0
      ) {
        throw new Error(
          'Data pengeluaran nomor ' +
          (index + 1) +
          ' belum lengkap.'
        );
      }

      if (
        petugas.map(function(n) {
          return n.toLowerCase();
        }).indexOf(namaPetugas.toLowerCase()) === -1
      ) {
        throw new Error(
          'Petugas pengeluaran "' +
          namaPetugas +
          '" bukan petugas yang dipilih pada kegiatan.'
        );
      }

      return {
        petugas: namaPetugas,
        tanggal: tanggalUntukDatabase(tanggal),
        keterangan: keterangan,
        kategori: kategori,
        nominal: nominal
      };
    }
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheetSprint = getSheet(NAMA_SHEET_SPRINT);
    const sheetPengeluaran = getSheet(
      NAMA_SHEET_PENGELUARAN
    );

    const mapSprint = getHeaderMap(sheetSprint);
    const mapPengeluaran = getHeaderMap(sheetPengeluaran);

    const idKegiatan = buatId('KEG');
    const nomorUrut = Math.max(
      sheetSprint.getLastRow(),
      1
    );

    // Siapkan satu baris data kegiatan.
    const rowSprint = new Array(
      sheetSprint.getLastColumn()
    ).fill('');

    setValue(
      rowSprint,
      mapSprint,
      'No',
      nomorUrut
    );

    setValue(
      rowSprint,
      mapSprint,
      'ID Kegiatan',
      idKegiatan
    );

    setValue(
      rowSprint,
      mapSprint,
      'Nama Sprint',
      namaSprint
    );

    setValue(
      rowSprint,
      mapSprint,
      'No Sprint',
      noSprint
    );

    setValue(
      rowSprint,
      mapSprint,
      'Tanggal Sprint',
      tanggalSprintDB
    );

    setValue(
      rowSprint,
      mapSprint,
      'Tanggal Kegiatan',
      tanggalMulaiDB
    );

    setValue(
      rowSprint,
      mapSprint,
      'Lokasi Kegiatan',
      lokasi
    );

    // Semua petugas disimpan dalam satu sel,
    // dipisahkan dengan koma.
    setValue(
      rowSprint,
      mapSprint,
      'Nama Petugas',
      petugas.join(', ')
    );

    setValue(
      rowSprint,
      mapSprint,
      'Kategori Kegiatan',
      kategoriKegiatan
    );

    setValue(
      rowSprint,
      mapSprint,
      'Tanggal Kegiatan Sampai',
      tanggalSelesaiDB
    );

    // Simpan kegiatan.
    sheetSprint.appendRow(rowSprint);

    // Siapkan seluruh rincian pengeluaran.
    const barisPengeluaran = pengeluaranBersih.map(
      function(item) {
        const row = new Array(
          sheetPengeluaran.getLastColumn()
        ).fill('');

        setValue(
          row,
          mapPengeluaran,
          'ID Pengeluaran',
          buatId('EXP')
        );

        setValue(
          row,
          mapPengeluaran,
          'ID Kegiatan',
          idKegiatan
        );

        setValue(
          row,
          mapPengeluaran,
          'No Sprint',
          noSprint
        );

        setValue(
          row,
          mapPengeluaran,
          'Tanggal Pengeluaran',
          item.tanggal
        );

        setValue(
          row,
          mapPengeluaran,
          'Keterangan',
          item.keterangan
        );

        setValue(
          row,
          mapPengeluaran,
          'Kategori Pengeluaran',
          item.kategori
        );

        setValue(
          row,
          mapPengeluaran,
          'Nominal',
          item.nominal
        );

        setValue(
          row,
          mapPengeluaran,
          'Nama Petugas',
          item.petugas
        );

        return row;
      }
    );

    // Simpan semua pengeluaran sekaligus.
    if (barisPengeluaran.length > 0) {
      const barisAwal = sheetPengeluaran.getLastRow() + 1;

      sheetPengeluaran.getRange(
        barisAwal,
        1,
        barisPengeluaran.length,
        sheetPengeluaran.getLastColumn()
      ).setValues(barisPengeluaran);
    }

    return {
      success: true,
      idKegiatan: idKegiatan,
      message: 'Kegiatan Sprint dan seluruh pengeluaran berhasil disimpan.'
    };

  } finally {
    lock.releaseLock();
  }
}


// ==========================================================
// AMBIL DATA SPRINT
// ==========================================================

function getDataSprint() {
  setupDatabase();

  const sheet = getSheet(NAMA_SHEET_SPRINT);
  const map = getHeaderMap(sheet);
  const rows = getSemuaData(sheet);

  return rows.map(function(row) {
    const namaPetugas = String(
      getValue(row, map, 'Nama Petugas') || ''
    );

    return {
      id: String(
        getValue(row, map, 'ID Kegiatan') || ''
      ),

      namaSprint: String(
        getValue(row, map, 'Nama Sprint') || ''
      ),

      noSprint: String(
        getValue(row, map, 'No Sprint') || ''
      ),

      tanggalSprint: tanggalUntukTampilan(
        getValue(row, map, 'Tanggal Sprint')
      ),

      tanggalKegiatan: tanggalUntukTampilan(
        getValue(row, map, 'Tanggal Kegiatan')
      ),

      tanggalKegiatanSampai: tanggalUntukTampilan(
        getValue(row, map, 'Tanggal Kegiatan Sampai')
      ),

      lokasi: String(
        getValue(row, map, 'Lokasi Kegiatan') || ''
      ),

      petugas: namaPetugas,

      daftarPetugas: namaPetugas
        ? namaPetugas.split(',').map(function(n) {
            return n.trim();
          }).filter(Boolean)
        : [],

      kategoriKegiatan: String(
        getValue(row, map, 'Kategori Kegiatan') || ''
      )
    };
  });
}


// ==========================================================
// DATA PENGELUARAN BERDASARKAN KEGIATAN
// ==========================================================

function getPengeluaranByKegiatan(idKegiatan) {
  const sheet = getSheet(NAMA_SHEET_PENGELUARAN);
  const map = getHeaderMap(sheet);
  const rows = getSemuaData(sheet);

  return rows
    .filter(function(row) {
      return String(
        getValue(row, map, 'ID Kegiatan') || ''
      ) === String(idKegiatan);
    })
    .map(function(row) {
      return {
        id: String(
          getValue(row, map, 'ID Pengeluaran') || ''
        ),

        tanggal: tanggalUntukTampilan(
          getValue(row, map, 'Tanggal Pengeluaran')
        ),

        keterangan: String(
          getValue(row, map, 'Keterangan') || ''
        ),

        kategori: String(
          getValue(row, map, 'Kategori Pengeluaran') || ''
        ),

        nominal: Number(
          getValue(row, map, 'Nominal') || 0
        ),

        petugas: String(
          getValue(row, map, 'Nama Petugas') || ''
        )
      };
    });
}


// ==========================================================
// DASHBOARD
// ==========================================================

function getDashboardData(tanggalMulai, tanggalSelesai) {
  setupDatabase();

  const kegiatan = getDataSprint();

  const sheetSprint = getSheet(NAMA_SHEET_SPRINT);
  const mapSprint = getHeaderMap(sheetSprint);
  const rowsSprint = getSemuaData(sheetSprint);

  const sheetPengeluaran = getSheet(NAMA_SHEET_PENGELUARAN);
  const mapPengeluaran = getHeaderMap(sheetPengeluaran);
  const rowsPengeluaran = getSemuaData(sheetPengeluaran);

  const awal = tanggalMulai
    ? tanggalUntukTampilan(tanggalMulai)
    : '';

  const akhir = tanggalSelesai
    ? tanggalUntukTampilan(tanggalSelesai)
    : '';

  // Filter kegiatan berdasarkan tanggal Sprint.
  const kegiatanTerfilter = kegiatan.filter(function(item) {
    const tanggal = item.tanggalSprint;

    if (awal && tanggal < awal) {
      return false;
    }

    if (akhir && tanggal > akhir) {
      return false;
    }

    return true;
  });

  const idTerpilih = {};

  kegiatanTerfilter.forEach(function(item) {
    idTerpilih[item.id] = true;
  });

  // Ambil pengeluaran dari kegiatan yang terpilih.
  const pengeluaranTerfilter = rowsPengeluaran.filter(
    function(row) {
      const id = String(
        getValue(row, mapPengeluaran, 'ID Kegiatan') || ''
      );

      return Boolean(idTerpilih[id]);
    }
  );

  // Rekap pengeluaran per kegiatan.
  const totalPerKegiatan = {};
  const rincianPerKegiatan = {};

  pengeluaranTerfilter.forEach(function(row) {
    const id = String(
      getValue(row, mapPengeluaran, 'ID Kegiatan') || ''
    );

    const nominal = Number(
      getValue(row, mapPengeluaran, 'Nominal') || 0
    );

    if (!totalPerKegiatan[id]) {
      totalPerKegiatan[id] = 0;
      rincianPerKegiatan[id] = [];
    }

    totalPerKegiatan[id] += nominal;

    rincianPerKegiatan[id].push({
      tanggal: tanggalUntukTampilan(
        getValue(row, mapPengeluaran, 'Tanggal Pengeluaran')
      ),

      keterangan: String(
        getValue(row, mapPengeluaran, 'Keterangan') || ''
      ),

      kategori: String(
        getValue(row, mapPengeluaran, 'Kategori Pengeluaran') || ''
      ),

      nominal: nominal,

      petugas: String(
        getValue(row, mapPengeluaran, 'Nama Petugas') || ''
      )
    });
  });

  // Gabungkan data kegiatan dengan rincian pengeluaran.
  const kegiatanLengkap = kegiatanTerfilter.map(
    function(item) {
      return {
        id: item.id,
        namaSprint: item.namaSprint,
        noSprint: item.noSprint,
        tanggalSprint: item.tanggalSprint,

        tanggalKegiatan:
          item.tanggalKegiatan +
          ' s.d. ' +
          item.tanggalKegiatanSampai,

        lokasi: item.lokasi,
        petugas: item.petugas,
        daftarPetugas: item.daftarPetugas,
        kategoriKegiatan: item.kategoriKegiatan,

        total: totalPerKegiatan[item.id] || 0,

        pengeluaran:
          rincianPerKegiatan[item.id] || []
      };
    }
  );

  // Hitung total seluruh pengeluaran.
  const totalPengeluaran = pengeluaranTerfilter.reduce(
    function(total, row) {
      return total + Number(
        getValue(row, mapPengeluaran, 'Nominal') || 0
      );
    },
    0
  );

  // Hitung jumlah petugas unik yang terlibat.
  const petugasUnik = {};

  kegiatanTerfilter.forEach(function(item) {
    item.daftarPetugas.forEach(function(nama) {
      const kunci = nama.toLowerCase();

      petugasUnik[kunci] = true;
    });
  });

  // Rekap kategori kegiatan.
  const rekapKategori = {};

  kegiatanTerfilter.forEach(function(item) {
    const kategori = item.kategoriKegiatan || 'Lainnya';

    if (!rekapKategori[kategori]) {
      rekapKategori[kategori] = 0;
    }

    rekapKategori[kategori]++;
  });

  const kategori = Object.keys(rekapKategori).map(
    function(nama) {
      return {
        kategori: nama,
        jumlah: rekapKategori[nama]
      };
    }
  );

  return {
    kegiatan: kegiatanLengkap,

    jumlahKegiatan: kegiatanTerfilter.length,

    totalPengeluaran: totalPengeluaran,

    jumlahPetugas: Object.keys(petugasUnik).length,

    kategori: kategori
  };
}


// ==========================================================
// HAPUS KEGIATAN DAN PENGELUARAN
// ==========================================================

function hapusKegiatan(idKegiatan) {
  if (!idKegiatan) {
    throw new Error('ID kegiatan tidak valid.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheetSprint = getSheet(NAMA_SHEET_SPRINT);
    const sheetPengeluaran = getSheet(
      NAMA_SHEET_PENGELUARAN
    );

    const mapSprint = getHeaderMap(sheetSprint);
    const mapPengeluaran = getHeaderMap(sheetPengeluaran);

    const rowsSprint = getSemuaData(sheetSprint);

    let nomorBarisSprint = -1;

    for (let i = 0; i < rowsSprint.length; i++) {
      const id = String(
        getValue(rowsSprint[i], mapSprint, 'ID Kegiatan') || ''
      );

      if (id === String(idKegiatan)) {
        nomorBarisSprint = i + 2;
        break;
      }
    }

    if (nomorBarisSprint === -1) {
      throw new Error('Kegiatan tidak ditemukan.');
    }

    // Hapus seluruh pengeluaran milik kegiatan.
    const rowsPengeluaran = getSemuaData(sheetPengeluaran);

    for (let i = rowsPengeluaran.length - 1; i >= 0; i--) {
      const id = String(
        getValue(
          rowsPengeluaran[i],
          mapPengeluaran,
          'ID Kegiatan'
        ) || ''
      );

      if (id === String(idKegiatan)) {
        sheetPengeluaran.deleteRow(i + 2);
      }
    }

    // Hapus data kegiatan.
    sheetSprint.deleteRow(nomorBarisSprint);

    // Perbarui nomor urut.
    perbaruiNomorKegiatan();

    return {
      success: true,
      message: 'Kegiatan dan seluruh rincian pengeluaran berhasil dihapus.'
    };

  } finally {
    lock.releaseLock();
  }
}


function perbaruiNomorKegiatan() {
  const sheet = getSheet(NAMA_SHEET_SPRINT);
  const map = getHeaderMap(sheet);

  const indexNo = map['No'];

  if (indexNo === undefined) {
    return;
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return;
  }

  const jumlahData = lastRow - 1;

  const nomor = [];

  for (let i = 0; i < jumlahData; i++) {
    nomor.push([i + 1]);
  }

  sheet.getRange(
    2,
    indexNo + 1,
    jumlahData,
    1
  ).setValues(nomor);
}


// ==========================================================
// FUNGSI PEMERIKSAAN DATABASE
// ==========================================================

function cekDatabase() {
  setupDatabase();

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const hasil = {
    spreadsheet: ss.getName(),

    sheet: {
      DATA_SPRINT:
        ss.getSheetByName(NAMA_SHEET_SPRINT).getLastRow() - 1,

      PENGELUARAN:
        ss.getSheetByName(NAMA_SHEET_PENGELUARAN).getLastRow() - 1,

      Nama_Petugas:
        ss.getSheetByName(NAMA_SHEET_PETUGAS).getLastRow() - 1
    },

    status: 'Database siap digunakan.'
  };

  Logger.log(JSON.stringify(hasil, null, 2));
function doGet() {
  return HtmlService
  createTemplateFromFile
  evaluate()
  setxframeoptionmode(
    Htmlservice.XFrameOptionsMode.ALLOWALL);
}
  return hasil;
}
