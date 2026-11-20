// ================== KONFIGURASI ==================
// Ganti dengan ID Spreadsheet Anda
var SPREADSHEET_ID = 'silahkan ganti id nya'; 
var FOLDER_ID = 'silahkan ganti id nya';

// ================== MAIN FUNCTION ==================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Sistem Informasi Sekolah (SISKO DB)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setFaviconUrl('https://cdn-icons-png.flaticon.com/512/201/201614.png');
}


function login(username, password) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return { success: false, message: 'Sheet Users tidak ditemukan! Jalankan fungsi initializeSheets dulu.' };
    }
    
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == username && data[i][1] == password) {

        var namaLengkap = data[i][4] || username; 
        var userRole = data[i][2];
        var userNisn = data[i][3] || '';

        // --- TAMBAHAN BARU DI SINI ---
        // Kita langsung ambil data siswa saat login berhasil
        var initialDataSiswa = getData(userRole, userNisn).data || [];
        // -----------------------------
        
        return {
          success: true,
          role: userRole,
          nisn: userNisn,
          nama: namaLengkap,
          username: username,
          // Kirim data ini ke frontend
          initialData: initialDataSiswa 
        };
      }
    }
    
    return { success: false, message: 'Username atau password salah!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}


function getData(role, nisn) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var dataSheet = ss.getSheetByName('DataSiswa');
    if (!dataSheet) return { success: false, message: 'Sheet DataSiswa tidak ditemukan!' };

    // --- Logika Izin Guru ---
    var guruPermissions = [];
    if (role === 'Guru') {
      var guruSheet = ss.getSheetByName('DataGuru');
      if (guruSheet) {
        var gData = guruSheet.getDataRange().getValues();
        for (var g = 1; g < gData.length; g++) {
          if (gData[g][0] == nisn) {
            // Hapus permission jurusan, hanya ambil kelas
            guruPermissions.push({ kelas: gData[g][3] });
          }
        }
      }
    }
    // ------------------------

    var data = dataSheet.getDataRange().getValues();
    var result = [];

    for (var i = 1; i < data.length; i++) {
      var formattedDate = (data[i][0] instanceof Date) ?
        Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss') : data[i][0].toString();

      var tglLahirRaw = data[i][4];
      var tglLahirFmt = '';
      if (tglLahirRaw instanceof Date) {
        tglLahirFmt = Utilities.formatDate(tglLahirRaw, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        tglLahirFmt = tglLahirRaw;
      }

      // STRUKTUR BARU (Tanpa Jurusan)
      var row = {
        timestamp: formattedDate,
        nama: data[i][1],       // Kolom B
        nisn: data[i][2],       // Kolom C
        jk: data[i][3],         // Kolom D
        tglLahir: tglLahirFmt,  // Kolom E
        namaAyah: data[i][5],   // Kolom F
        namaIbu: data[i][6],    // Kolom G
        noHp: data[i][7],       // Kolom H
        kelas: data[i][8],      // Kolom I
        // Kolom J (Jurusan) DIHAPUS, maka Alamat maju ke indeks 9
        alamat: data[i][9],     // Kolom J (Baru)
        kodePos: data[i][10],   // Kolom K (Baru)
        fotoUrl: processImageUrl(data[i][11]) // Kolom L (Baru)
      };

      // Filter Role
      if (role === 'Admin') {
        result.push(row);
      } else if (role === 'Siswa') {
        if (data[i][2] == nisn) result.push(row);
      } else if (role === 'Guru') {
        var isStudentAllowed = false;
        for (var p = 0; p < guruPermissions.length; p++) {
          var perm = guruPermissions[p];
          // Cek hanya berdasarkan Kelas
          if (row.kelas == perm.kelas) {
            isStudentAllowed = true;
            break;
          }
        }
        if (isStudentAllowed) result.push(row);
      }
    }
    return { success: true, data: result };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

function addData(obj) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var dataSheet = ss.getSheetByName('DataSiswa');
    
    var data = dataSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == obj.nisn) return { success: false, message: 'NISN sudah terdaftar!' };
    }

    var timestamp = new Date();
    var newRow = [
      timestamp,          // A
      obj.nama,           // B
      "'" + obj.nisn,     // C (Ditambahkan tanda ')
      obj.jk,             // D
      obj.tglLahir,       // E
      obj.namaAyah,       // F
      obj.namaIbu,        // G
      "'" + obj.noHp,     // H (Ditambahkan tanda ')
      obj.kelas,          // I
      obj.alamat,         // J
      "'" + obj.kodePos,  // K (Ditambahkan tanda ')
      obj.fotoUrl || ''   // L
    ];

    dataSheet.appendRow(newRow);
    return { success: true, message: 'Data Siswa berhasil ditambahkan!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

function updateData(obj) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var dataSheet = ss.getSheetByName('DataSiswa');
    var data = dataSheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == obj.nisn) { 
        var rowIdx = i + 1;
        dataSheet.getRange(rowIdx, 1).setValue(new Date());
        dataSheet.getRange(rowIdx, 2).setValue(obj.nama);
        // Kolom C (NISN) biasanya tidak diubah, namun jika perlu:
        dataSheet.getRange(rowIdx, 3).setValue("'" + obj.nisn); 
        dataSheet.getRange(rowIdx, 4).setValue(obj.jk);
        dataSheet.getRange(rowIdx, 5).setValue(obj.tglLahir);
        dataSheet.getRange(rowIdx, 6).setValue(obj.namaAyah);
        dataSheet.getRange(rowIdx, 7).setValue(obj.namaIbu);
        dataSheet.getRange(rowIdx, 8).setValue("'" + obj.noHp);   // Kolom H
        dataSheet.getRange(rowIdx, 9).setValue(obj.kelas);
        dataSheet.getRange(rowIdx, 10).setValue(obj.alamat);
        dataSheet.getRange(rowIdx, 11).setValue("'" + obj.kodePos); // Kolom K
        
        if (obj.fotoUrl) {
          dataSheet.getRange(rowIdx, 12).setValue(obj.fotoUrl);
        }

        return { success: true, message: 'Data Siswa berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'NISN tidak ditemukan!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

function deleteData(nisn) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var dataSheet = ss.getSheetByName('DataSiswa');
    var data = dataSheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == nisn) {
        dataSheet.deleteRow(i + 1);
        return { success: true, message: 'Data Siswa berhasil dihapus!' };
      }
    }
    return { success: false, message: 'NISN tidak ditemukan!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}


// --- GET GURU ---
function getGuruData() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    if (!sheet) return { success: true, data: [] };
    
    var data = sheet.getDataRange().getValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      result.push({
        nip: data[i][0],
        nama: data[i][1],
        mapel: data[i][2],
        kelasAjar: data[i][3]
        // Jurusan Ajar dihapus
      });
    }
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- ADD GURU ---
function addGuru(obj) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    if (!sheet) {
      sheet = ss.insertSheet('DataGuru');
      sheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar']);
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == obj.nip) return { success: false, message: 'NIP Guru sudah terdaftar!' };
    }
    
    // Simpan tanpa jurusan
    sheet.appendRow([obj.nip, obj.nama, obj.mapel, obj.kelas]);
    return { success: true, message: 'Data Guru berhasil disimpan!' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- UPDATE GURU ---
function updateGuru(obj) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == obj.nip) {
        sheet.getRange(i + 1, 2).setValue(obj.nama);
        sheet.getRange(i + 1, 3).setValue(obj.mapel);
        sheet.getRange(i + 1, 4).setValue(obj.kelas);
        // Update jurusan dihapus
        return { success: true, message: 'Data Guru berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Guru tidak ditemukan!' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function deleteGuru(nip) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == nip) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'Guru berhasil dihapus!' };
      }
    }
    return { success: false, message: 'Guru tidak ditemukan!' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function getTeachersByStudent(kelasSiswa) { // Parameter jurusan dihapus
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    if (!sheet) return { success: false, message: 'Data Guru belum diatur.' };
    
    var data = sheet.getDataRange().getValues();
    var matchingTeachers = [];
    for (var i = 1; i < data.length; i++) {
      var gKelas = data[i][3];
      // Logika jurusan dihapus, hanya cek kelas
      if (gKelas == kelasSiswa) {
        matchingTeachers.push({
          nama: data[i][1],
          mapel: data[i][2]
        });
      }
    }
    return { success: true, data: matchingTeachers };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}


function uploadImage(base64, filename) {
  try {
    var base64Data = base64.split(',')[1];
    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', filename);
    
    // Pastikan folder ID benar. Jika error, ganti dengan folder ID spesifik atau root
    var folder;
    try {
      folder = DriveApp.getFolderById(FOLDER_ID);
    } catch(e) {
      folder = DriveApp.getRootFolder(); // Fallback ke root jika folder tidak ketemu
    }
    
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // GUNAKAN URL STANDAR GOOGLE DRIVE
    // Format ini lebih mudah dikenali untuk diproses nanti
    var directUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();
    
    return { success: true, url: directUrl };
  } catch (error) {
    return { success: false, message: 'Error upload: ' + error.toString() };
  }
}

// Helper URL Gambar (untuk menangani format link lama)
function processImageUrl(url) {
  if (!url) return '';
  if (url.toString().indexOf('drive.google.com') > -1 && url.toString().indexOf('id=') > -1) {
      try {
          var id = url.toString().split('id=')[1].split('&')[0];
          return 'https://lh3.googleusercontent.com/d/' + id; 
      } catch (e) {
          return url;
      }
  }
  return url;
}

function initializeSheets() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    Logger.log('🚀 Memulai inisialisasi sistem (Struktur Baru Tanpa Jurusan)...');
    
    // ==========================================
    // 1. SETUP SHEET USERS (Akun Login)
    // ==========================================
    var usersSheet = ss.getSheetByName('Users');
    if (usersSheet) ss.deleteSheet(usersSheet);
    usersSheet = ss.insertSheet('Users');
    
    usersSheet.appendRow(['username', 'password', 'role', 'nisn', 'nama_lengkap']);
    usersSheet.getRange(1, 1, 1, 5).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Data Dummy Users
    var usersData = [
      ['admin', 'admin123', 'Admin', '', 'Administrator Sistem'],
      ['guru1', 'guru123', 'Guru', '101', 'Pak Joko Fisika'],
      ['budi', 'budi123', 'Siswa', '2024001', 'Budi Santoso']
    ];
    usersSheet.getRange(2, 1, usersData.length, 5).setValues(usersData);
    
    // ==========================================
    // 2. SETUP SHEET DATA SISWA (Tanpa Jurusan)
    // ==========================================
    var dataSheet = ss.getSheetByName('DataSiswa');
    if (dataSheet) ss.deleteSheet(dataSheet);
    dataSheet = ss.insertSheet('DataSiswa');
    
    // Header Baru: Kolom Jurusan Dihapus
    var headersSiswa = [
      'Timestamp',      // A
      'Nama Lengkap',   // B
      'NISN',           // C
      'Jenis Kelamin',  // D
      'Tgl Lahir',      // E
      'Nama Ayah',      // F
      'Nama Ibu',       // G
      'No Handphone',   // H
      'Kelas',          // I
      'Alamat',         // J (Maju menggantikan Jurusan)
      'Kode Pos',       // K
      'Foto URL'        // L
    ];
    
    dataSheet.appendRow(headersSiswa);
    dataSheet.getRange(1, 1, 1, headersSiswa.length).setBackground('#34A853').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Formatting
    dataSheet.getRange("A:A").setNumberFormat("dd/mm/yyyy hh:mm:ss");
    dataSheet.getRange("E:E").setNumberFormat("yyyy-mm-dd"); 
    dataSheet.getRange("C:C").setNumberFormat("@"); // Text format untuk NISN
    dataSheet.getRange("H:H").setNumberFormat("@"); // Text format untuk HP
    dataSheet.getRange("K:K").setNumberFormat("@"); // Text format untuk Kode Pos (Sekarang Kolom K)
    
    // Data Dummy Siswa (Tanpa Jurusan)
    var now = new Date();
    var siswaData = [
      [
        now, 
        'Budi Santoso', 
        '2024001', 
        'L', 
        '2006-08-17', 
        'Bapak Budi', 
        'Ibu Budi', 
        '081234567890', 
        'XII', 
        'Jl. Merdeka No. 10', // Alamat langsung setelah Kelas
        '38001', 
        ''
      ]
    ];
    dataSheet.getRange(2, 1, siswaData.length, headersSiswa.length).setValues(siswaData);

    // ==========================================
    // 3. SETUP SHEET DATA GURU (Tanpa Jurusan Ajar)
    // ==========================================
    var guruSheet = ss.getSheetByName('DataGuru');
    if (guruSheet) ss.deleteSheet(guruSheet);
    guruSheet = ss.insertSheet('DataGuru');
    
    // Header Baru
    guruSheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar']);
    guruSheet.getRange(1, 1, 1, 4).setBackground('#F4B400').setFontColor('#FFFFFF').setFontWeight('bold');
    guruSheet.getRange("A:A").setNumberFormat("@"); // Format Text untuk NIP
    
    // Data Dummy Guru (Tanpa Jurusan Ajar)
    var guruData = [
      ['101', 'Pak Joko Fisika', 'Fisika', 'XII'],
      ['102', 'Bu Sri Math', 'Matematika', 'XII']
    ];
    guruSheet.getRange(2, 1, guruData.length, 4).setValues(guruData);

    // ==========================================
    // 4. SETUP SHEET CONFIG
    // ==========================================
    var configSheet = ss.getSheetByName('Config');
    if (configSheet) ss.deleteSheet(configSheet);
    configSheet = ss.insertSheet('Config');
    
    configSheet.appendRow(['Key', 'Value']);
    configSheet.getRange(1, 1, 1, 2).setBackground('#000000').setFontColor('#FFFFFF').setFontWeight('bold');
    
    var configData = [
      ['kop_instansi_1', 'PEMERINTAH PROVINSI BENGKULU'],
      ['kop_instansi_2', 'DINAS PENDIDIKAN DAN KEBUDAYAAN'],
      ['kop_instansi_3', 'SMA NEGERI CONTOH'],
      ['kop_alamat', 'Jl. Contoh No. 123, Kota Bengkulu'],
      ['kop_logo_url', ''],       
      ['kop_logo_kanan_url', ''], 
      ['ttd_kota', 'Bengkulu'],
      ['ttd_jabatan', 'Kepala Sekolah'],
      ['ttd_nama', 'Drs. H. Kepala Sekolah, M.Pd'],
      ['ttd_nip', '19700101 200001 1 001']
    ];
    configSheet.getRange(2, 1, configData.length, 2).setValues(configData);
    
    Logger.log('✅ Inisialisasi Selesai (Tanpa Jurusan).');
    return { success: true, message: 'Database berhasil di-reset dengan struktur baru (Tanpa Jurusan)!' };
  } catch (error) {
    Logger.log('❌ Error: ' + error.toString());
    return { success: false, message: error.toString() };
  }
}

function updateFotoSiswa(nisn, fotoUrl) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var dataSheet = ss.getSheetByName('DataSiswa');
    var data = dataSheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == nisn) { 
        dataSheet.getRange(i + 1, 1).setValue(new Date()); // Update Timestamp
        if (fotoUrl) {
          dataSheet.getRange(i + 1, 12).setValue(fotoUrl); // Kolom L adalah kolom ke-12
        }
        return { success: true, message: 'Foto profil berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'NISN tidak ditemukan!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

// ==========================================
// 4. FITUR EXPORT & LAPORAN (Admin Only)
// ==========================================

/**
 * Fungsi Utama Generate PDF
 * Menggunakan template HTML yang diminta user
 */
/**
 * Fungsi Utama Generate PDF
 * Menghilangkan kolom Jurusan agar data Alamat dan Kode Pos tidak bergeser
 */
function generatePDF(type, filters) {
  try {
    const config = getConfigMap();

    // 1. Data Tanda Tangan
    const ttdData = {
      kota: config['ttd_kota'] || 'Bengkulu',
      jabatan: config['ttd_jabatan'] || 'Kepala Sekolah',
      nama: config['ttd_nama'] || '..................',
      nip: config['ttd_nip'] || '..................'
    };

    // 2. Proses Logo
    const logoKiriSrc = processLogo(config['kop_logo_url']);
    const logoKananSrc = processLogo(config['kop_logo_kanan_url']);

    // 3. Data Kop Surat
    const kopData = {
      baris1: config['kop_instansi_1'] || 'PEMERINTAH PROVINSI',
      baris2: config['kop_instansi_2'] || 'DINAS PENDIDIKAN',
      baris3: config['kop_instansi_3'] || 'NAMA SEKOLAH',
      alamat: config['kop_alamat'] || 'Alamat Sekolah',
      logoKiri: logoKiriSrc,
      logoKanan: logoKananSrc
    };

    let data = [];
    let title = "";
    let subTitle = "";
    let headers = [];
    let subFolderName = "";

    // 4. Logika Pemilihan Data & Header (PASTIKAN "Jurusan" DIHAPUS DARI ARRAY HEADERS)
    if (type === 'data_siswa') {
      data = getExportData(type, filters);
      title = "LAPORAN DATA SISWA";
      subTitle = filters.kelas && filters.kelas !== 'all' ? `KELAS ${filters.kelas}` : "SEMUA SISWA";
      subFolderName = "LAPORAN SISWA";
      
      // PERBAIKAN: Array headers harus sinkron dengan jumlah kolom di getExportData
      headers = ["No", "Nama", "NISN", "L/P", "Tgl Lahir", "Ayah", "Ibu", "HP", "Kelas", "Alamat", "Kode Pos"]; 
    } 
    else if (type === 'data_guru') {
      data = getExportData(type, filters);
      title = "LAPORAN DATA GURU";
      subTitle = "DATA PENGAJAR AKTIF";
      subFolderName = "LAPORAN GURU";
      headers = ["No", "NIP", "Nama Guru", "Mata Pelajaran", "Kelas Ajar"];
    }

    // 5. Generate HTML dan Konversi ke PDF
    const html = generateReportHTML(title, subTitle, headers, data, ttdData, kopData);
    const blob = Utilities.newBlob(html, 'text/html', 'document.html');
    const pdfBlob = blob.getAs('application/pdf').setName(`${title} - ${new Date().getTime()}.pdf`);
    
    // 6. Simpan ke Drive
    var folderId;
    try { folderId = FOLDER_ID; } catch(e) { folderId = DriveApp.getRootFolder().getId(); }
    
    const rootFolder = DriveApp.getFolderById(folderId);
    let targetFolder;
    const folderSearch = rootFolder.getFoldersByName(subFolderName);
    
    if (folderSearch.hasNext()) targetFolder = folderSearch.next();
    else targetFolder = rootFolder.createFolder(subFolderName);

    const file = targetFolder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return { 
      success: true, 
      url: 'https://drive.google.com/uc?export=download&id=' + file.getId() 
    };

  } catch (e) {
    return { success: false, message: 'Gagal PDF: ' + e.toString() };
  }
}

function generateExcel(type, filters) {
  try {
    // Membuat Spreadsheet baru di Google Drive untuk proses export sementara
    var ss = SpreadsheetApp.create("Temp_Export_" + type + "_" + new Date().getTime());
    var sheet = ss.getActiveSheet();
    
    // Mengambil data terfilter dari fungsi helper getExportData
    var data = getExportData(type, filters);
    var headers = [];

    // Definisi Header Laporan berdasarkan tipe (Struktur Tanpa Jurusan)
    if (type === 'data_siswa') {
      headers = [
        "No", 
        "Nama Lengkap", 
        "NISN", 
        "L/P", 
        "Tgl Lahir", 
        "Nama Ayah", 
        "Nama Ibu", 
        "No HP", 
        "Kelas", 
        "Alamat", 
        "Kode Pos"
      ];
    } else {
      // Header untuk Data Guru
      headers = [
        "No", 
        "NIP", 
        "Nama Guru", 
        "Mata Pelajaran", 
        "Kelas Ajar"
      ];
    }

    // Menulis Baris Header ke Spreadsheet
    sheet.appendRow(headers);
    
    // Memberikan gaya pada Header (Tebal, Latar Kuning, dan Border)
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold')
               .setBackground('#FFFF00')
               .setBorder(true, true, true, true, true, true);

    // Menulis data jika array hasil pencarian tidak kosong
    if (data && data.length > 0) {
      /**
       * Pembersihan Data:
       * Menghilangkan tanda kutip tunggal (') di awal string yang 
       * sebelumnya digunakan untuk memproteksi format angka agar tetap sebagai teks.
       */
      var cleanData = data.map(function(row) {
        return row.map(function(cell) {
          if (typeof cell === 'string' && cell.startsWith("'")) {
            return cell.substring(1);
          }
          return cell;
        });
      });
      
      // Memasukkan data mulai dari baris kedua
      sheet.getRange(2, 1, cleanData.length, cleanData[0].length).setValues(cleanData);
      
      // Mengatur lebar kolom secara otomatis agar teks tidak terpotong
      sheet.autoResizeColumns(1, headers.length);
    }
    
    // Mengatur hak akses file agar bisa diakses oleh siapa saja yang memiliki link
    var fileId = ss.getId();
    var file = DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    /**
     * Membuat URL konversi otomatis. 
     * Google akan merubah Google Sheet tersebut menjadi file fisik .xlsx saat diunduh.
     */
    var downloadUrl = "https://docs.google.com/spreadsheets/d/" + fileId + "/export?format=xlsx";
    
    return { 
      success: true, 
      url: downloadUrl 
    };

  } catch (e) {
    // Menangkap pesan error jika terjadi kegagalan sistem
    return { 
      success: false, 
      message: 'Gagal generate Excel: ' + e.toString() 
    };
  }
}
// --- HELPER FUNCTIONS ---

/**
 * Fungsi Helper untuk mengambil dan memfilter data yang akan diekspor.
 * Menghasilkan array dua dimensi yang siap digunakan oleh fungsi PDF maupun Excel.
 */
function getExportData(type, filters) {
  var result = [];
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  if (type === 'data_siswa') {
    var sheet = ss.getSheetByName('DataSiswa');
    if (!sheet) return [];
    
    var raw = sheet.getDataRange().getValues();
    var no = 1;
    
    for (var i = 1; i < raw.length; i++) {
      // Kolom I (Indeks 8) adalah Kelas
      var kls = raw[i][8]; 
      
      // Logika Filter Kelas
      var passKelas = !filters.kelas || filters.kelas === 'all' || kls == filters.kelas;
      
      if (passKelas) {
        // Format Tanggal Lahir (Indeks 4 / Kolom E)
        var tglLahir = raw[i][4];
        if (tglLahir instanceof Date) {
            tglLahir = Utilities.formatDate(tglLahir, Session.getScriptTimeZone(), "dd-MM-yyyy");
        }
        
        /**
         * Susun Data Export Siswa (Tanpa Jurusan)
         * Urutan kolom mengikuti struktur sheet terbaru setelah kolom Jurusan dihapus.
         */
        result.push([
          no++,               // No (Manual)
          raw[i][1],          // Kolom B: Nama Lengkap
          "'" + raw[i][2],    // Kolom C: NISN (Diberi kutip agar format teks terjaga)
          raw[i][3],          // Kolom D: Jenis Kelamin (L/P)
          tglLahir,           // Kolom E: Tanggal Lahir
          raw[i][5],          // Kolom F: Nama Ayah
          raw[i][6],          // Kolom G: Nama Ibu
          "'" + raw[i][7],    // Kolom H: No Handphone
          raw[i][8],          // Kolom I: Kelas
          raw[i][9],          // Kolom J: Alamat (Maju menggantikan Jurusan)
          "'" + raw[i][10]    // Kolom K: Kode Pos
        ]);
      }
    }
  } 
  else if (type === 'data_guru') {
    var sheet = ss.getSheetByName('DataGuru');
    if (!sheet) return [];
    
    var raw = sheet.getDataRange().getValues();
    var no = 1;
    
    for (var i = 1; i < raw.length; i++) {
      /**
       * Susun Data Export Guru (Tanpa Jurusan Ajar)
       * Mengambil NIP, Nama, Mapel, dan Kelas Ajar.
       */
      result.push([
        no++,
        "'" + raw[i][0], // Kolom A: NIP
        raw[i][1],       // Kolom B: Nama Guru
        raw[i][2],       // Kolom C: Mata Pelajaran
        raw[i][3]        // Kolom D: Kelas Ajar
      ]);
    }
  }
  
  return result;
}

function getConfigMap() {
  var config = {};
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Config');
  
  // Jika sheet Config ada, baca isinya
  if (sheet) {
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      // Kolom A: Key, Kolom B: Value
      config[data[i][0]] = data[i][1];
    }
  }
  return config;
}

// ==========================================
// 5. API PENGATURAN (CONFIG)
// ==========================================

function getAppConfig() {
  try {
    return { success: true, data: getConfigMap() };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function saveAppConfig(formObject) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('Config');
    if (!sheet) { sheet = ss.insertSheet('Config'); sheet.appendRow(['Key', 'Value']); }
    
    var data = sheet.getDataRange().getValues();
    var map = {};
    for (var i = 1; i < data.length; i++) { map[data[i][0]] = i + 1; }

    // Tambahkan 'kop_logo_kanan_url' ke dalam daftar
    var keysToSave = [
      'kop_instansi_1', 'kop_instansi_2', 'kop_instansi_3', 'kop_alamat', 
      'kop_logo_url', 'kop_logo_kanan_url', // <--- INI TAMBAHANNYA
      'ttd_kota', 'ttd_jabatan', 'ttd_nama', 'ttd_nip'
    ];

    keysToSave.forEach(function(key) {
      var newValue = formObject[key];
      var targetRow = map[key];
      if (targetRow) { sheet.getRange(targetRow, 2).setValue(newValue); } 
      else { sheet.appendRow([key, newValue]); map[key] = sheet.getLastRow(); }
    });
    return { success: true, message: 'Konfigurasi berhasil diperbarui!' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function processLogo(url) {
  if (!url) return '';
  try {
    var blob;
    
    // 1. CEK APAKAH INI URL GOOGLE DRIVE?
    // Regex untuk mengambil ID dari link drive (id=... atau /d/.../)
    var driveIdMatch = url.match(/[-\w]{25,}/);
    
    if (driveIdMatch && (url.includes('drive.google.com') || url.includes('googleusercontent'))) {
      // Jika terdeteksi link Drive, ambil langsung pakai DriveApp (Lebih Stabil)
      var id = driveIdMatch[0];
      blob = DriveApp.getFileById(id).getBlob();
    } else {
      // 2. JIKA BUKAN (Link eksternal biasa), fetch dari internet
      blob = UrlFetchApp.fetch(url).getBlob();
    }

    // Convert ke Base64 agar bisa tampil di PDF
    var base64 = Utilities.base64Encode(blob.getBytes());
    return "data:image/jpeg;base64," + base64; // Pakai jpeg agar universal
    
  } catch (e) {
    Logger.log("Gagal memproses logo: " + e.toString());
    return ''; // Jika gagal, kembalikan kosong agar PDF tetap jadi (tanpa logo)
  }
}

// Update fungsi generateReportHTML (Sesuai request User)
function generateReportHTML(title, subTitle, headers, data, ttdData, kopData) {
  // 1. LOGIKA TANGGAL INDONESIA
  const today = new Date();
  const namaBulan = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni", 
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
  ];
  const tanggalIndo = `${today.getDate()} ${namaBulan[today.getMonth()]} ${today.getFullYear()}`;

  // 2. LOGIKA TABEL DATA
  let tableRows = '';
  if (data.length === 0) {
    tableRows = `<tr><td colspan="${headers.length}" style="text-align:center; padding: 20px;">Data tidak tersedia</td></tr>`;
  } else {
    data.forEach((row, index) => {
      let tds = row.map(cell => {
        let content = cell;
        if (typeof cell === 'string' && cell.startsWith("'")) content = cell.substring(1);
        return `<td style="border: 1px solid #000; padding: 4px;">${content}</td>`;
      }).join('');
      const bgColor = index % 2 === 0 ? '#ffffff' : '#f2f2f2'; 
      tableRows += `<tr style="background-color: ${bgColor};">${tds}</tr>`;
    });
  }

  let ths = headers.map(h => `<th style="border: 1px solid #000; padding: 5px; background-color: #d9d9d9; font-weight: bold; text-align: center;">${h}</th>`).join('');

  // 3. RETURN HTML UTUH
  return `
    <html>
      <head>
        <style>
          @page { size: A4 landscape; margin: 1cm; }
          body { font-family: 'Arial', sans-serif; font-size: 9px; -webkit-print-color-adjust: exact; }
          
          /* === UPDATE UKURAN FONT KOP DI SINI === */
          .kop-table { width: 100%; border-bottom: 3px double #000; margin-bottom: 15px; padding-bottom: 5px; }
          .kop-col-logo { width: 15%; text-align: center; vertical-align: middle; }
          .kop-col-text { width: 70%; text-align: center; vertical-align: middle; }
          .kop-img { max-height: 85px; max-width: 85px; } /* Logo sedikit dibesarkan */
          
          /* Baris 1: PEMERINTAH... (Dibesarkan ke 18px) */
          .kop-instansi-1 { font-size: 18px; font-weight: bold; text-transform: uppercase; margin: 0; line-height: 1.2; }
          
          /* Baris 2: DINAS PENDIDIKAN... (Dibesarkan ke 18px) */
          .kop-instansi-2 { font-size: 18px; font-weight: bold; text-transform: uppercase; margin: 0; line-height: 1.2; }
          
          /* Baris 3: NAMA SEKOLAH (Dibesarkan ke 24px agar dominan) */
          .kop-instansi-3 { font-size: 24px; font-weight: bold; text-transform: uppercase; margin: 5px 0; }
          
          .kop-alamat { font-size: 11px; font-style: italic; margin: 0; }
          /* ======================================= */

          .report-title { text-align: center; margin-bottom: 15px; }
          .report-title h2 { margin: 0; font-size: 14px; text-decoration: underline; text-transform: uppercase; }
          .report-title h3 { margin: 2px 0 0 0; font-size: 10px; font-weight: normal; }
          
          table.data-table { width: 100%; border-collapse: collapse; margin-bottom: 20px; }
          table.data-table th, table.data-table td { border: 1px solid #000; }
          .ttd-container { width: 100%; margin-top: 20px; }
        </style>
      </head>
      <body>
        <table class="kop-table">
          <tr>
            <td class="kop-col-logo">
               ${kopData.logoKiri ? `<img src="${kopData.logoKiri}" class="kop-img" />` : ''}
            </td>
            
            <td class="kop-col-text">
              <h3 class="kop-instansi-1">${kopData.baris1}</h3>
              <h3 class="kop-instansi-2">${kopData.baris2}</h3>
              <h1 class="kop-instansi-3">${kopData.baris3}</h1>
              <p class="kop-alamat">${kopData.alamat}</p>
            </td>
            
            <td class="kop-col-logo">
               ${kopData.logoKanan ? `<img src="${kopData.logoKanan}" class="kop-img" />` : ''}
            </td>
          </tr>
        </table>
        
        <div class="report-title"><h2>${title}</h2><h3>${subTitle}</h3></div>
        <table class="data-table"><thead><tr>${ths}</tr></thead><tbody>${tableRows}</tbody></table>
        
        <div class="ttd-container">
          <table style="width: 100%">
            <tr>
              <td width="70%"></td>
              <td width="30%" align="center">
                <p style="margin-bottom: 5px;">${ttdData.kota}, ${tanggalIndo}</p>
                <p style="margin: 0; font-weight: bold;">${ttdData.jabatan}</p>
                <br><br><br><br>
                <p style="margin: 0; text-decoration: underline; font-weight: bold;">${ttdData.nama}</p>
                <p style="margin: 0;">NIP. ${ttdData.nip}</p>
              </td>
            </tr>
          </table>
        </div>
      </body>
    </html>
  `;
}

// ==========================================
// HELPER: AMBIL DAFTAR JURUSAN UNIK
// ==========================================
function getJurusanList() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataSiswa');
    // Ambil data dari baris 2 sampai akhir, Kolom J (Index 10) adalah Jurusan
    // getRange(row, col, numRows, numCols) -> Kolom J adalah kolom ke-10
    var lastRow = sheet.getLastRow();
    
    if (lastRow < 2) return []; // Belum ada data
    
    // Ambil Kolom J (Jurusan)
    var rawData = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
    
    // Filter Unik & Bersihkan Data Kosong
    var uniqueJurusan = [];
    var map = {};
    
    for (var i = 0; i < rawData.length; i++) {
      var val = rawData[i][0];
      if (val && typeof val === 'string' && val.trim() !== "") {
        var cleanVal = val.trim();
        if (!map[cleanVal]) {
          uniqueJurusan.push(cleanVal);
          map[cleanVal] = true;
        }
      }
    }
    
    // Urutkan Abjad (A-Z)
    uniqueJurusan.sort();
    
    return uniqueJurusan;
  } catch (e) {
    Logger.log("Error getJurusanList: " + e.toString());
    return [];
  }
}

// --- TAMBAHAN BARU: AMBIL DAFTAR KELAS UNIK ---
function getKelasList() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataSiswa');
    var lastRow = sheet.getLastRow();
    
    if (lastRow < 2) return []; // Belum ada data
    
    // Ambil Kolom I (Index ke-9) yaitu kolom KELAS
    var rawData = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
    
    var uniqueKelas = [];
    var map = {};
    
    for (var i = 0; i < rawData.length; i++) {
      var val = rawData[i][0];
      if (val && typeof val === 'string' && val.trim() !== "") {
        var cleanVal = val.trim();
        if (!map[cleanVal]) {
          uniqueKelas.push(cleanVal);
          map[cleanVal] = true;
        }
      }
    }
    
    // Urutkan Abjad
    uniqueKelas.sort();
    return uniqueKelas;
    
  } catch (e) {
    Logger.log("Error getKelasList: " + e.toString());
    return [];
  }
}