// ================== KONFIGURASI ==================
// Ganti dengan ID Spreadsheet Anda
var SPREADSHEET_ID = 'Ganti dengan ID Spreadsheet Anda';
var FOLDER_ID = 'Ganti dengan ID Folder Google Drive untuk menyimpan foto';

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

    // --- Logika Izin Guru (Sama seperti sebelumnya) ---
    var guruPermissions = [];
    if (role === 'Guru') {
      var guruSheet = ss.getSheetByName('DataGuru');
      if (guruSheet) {
        var gData = guruSheet.getDataRange().getValues();
        for (var g = 1; g < gData.length; g++) {
          if (gData[g][0] == nisn) {
            guruPermissions.push({ kelas: gData[g][3], jurusan: gData[g][4] });
          }
        }
      }
    }
    // ------------------------------------------------

    var data = dataSheet.getDataRange().getValues();
    var result = [];

    for (var i = 1; i < data.length; i++) {
      // Format Timestamp
      var formattedDate = (data[i][0] instanceof Date) ? 
        Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss') : data[i][0].toString();

      // Format Tanggal Lahir untuk HTML input type="date" (YYYY-MM-DD)
      var tglLahirRaw = data[i][4];
      var tglLahirFmt = '';
      if (tglLahirRaw instanceof Date) {
        tglLahirFmt = Utilities.formatDate(tglLahirRaw, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        tglLahirFmt = tglLahirRaw;
      }

      var row = {
        timestamp: formattedDate,
        nama: data[i][1],       // Kolom B
        nisn: data[i][2],       // Kolom C
        jk: data[i][3],         // Kolom D (Baru)
        tglLahir: tglLahirFmt,  // Kolom E (Baru)
        namaAyah: data[i][5],   // Kolom F (Baru)
        namaIbu: data[i][6],    // Kolom G (Baru)
        noHp: data[i][7],       // Kolom H (Baru)
        kelas: data[i][8],      // Kolom I
        jurusan: data[i][9],    // Kolom J
        alamat: data[i][10],    // Kolom K
        kodePos: data[i][11],   // Kolom L (Baru)
        fotoUrl: processImageUrl(data[i][12]) // Kolom M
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
          if (row.kelas == perm.kelas && (row.jurusan == perm.jurusan || perm.jurusan.toLowerCase() == 'semua' || perm.jurusan.toLowerCase() == 'umum')) {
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

    // Cek NISN Duplikat
    var data = dataSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == obj.nisn) return { success: false, message: 'NISN sudah terdaftar!' };
    }

    var timestamp = new Date();
    // Susun array sesuai urutan kolom baru (A - M)
    var newRow = [
      timestamp,      // A
      obj.nama,       // B
      obj.nisn,       // C
      obj.jk,         // D
      obj.tglLahir,   // E
      obj.namaAyah,   // F
      obj.namaIbu,    // G
      obj.noHp,       // H
      obj.kelas,      // I
      obj.jurusan,    // J
      obj.alamat,     // K
      obj.kodePos,    // L
      obj.fotoUrl || '' // M
    ];

    dataSheet.appendRow(newRow);
    return { success: true, message: 'Data Siswa Lengkap berhasil ditambahkan!' };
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
      if (data[i][2] == obj.nisn) { // Cari berdasarkan NISN
        var rowIdx = i + 1;
        
        // Update Kolom sesuai index (1-based)
        dataSheet.getRange(rowIdx, 1).setValue(new Date()); // Timestamp
        dataSheet.getRange(rowIdx, 2).setValue(obj.nama);
        // NISN (Kolom 3) biasanya tidak diedit sebagai primary key
        dataSheet.getRange(rowIdx, 4).setValue(obj.jk);
        dataSheet.getRange(rowIdx, 5).setValue(obj.tglLahir);
        dataSheet.getRange(rowIdx, 6).setValue(obj.namaAyah);
        dataSheet.getRange(rowIdx, 7).setValue(obj.namaIbu);
        dataSheet.getRange(rowIdx, 8).setValue(obj.noHp);
        dataSheet.getRange(rowIdx, 9).setValue(obj.kelas);
        dataSheet.getRange(rowIdx, 10).setValue(obj.jurusan);
        dataSheet.getRange(rowIdx, 11).setValue(obj.alamat);
        dataSheet.getRange(rowIdx, 12).setValue(obj.kodePos);
        
        if (obj.fotoUrl) {
          dataSheet.getRange(rowIdx, 13).setValue(obj.fotoUrl);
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
        kelasAjar: data[i][3],
        jurusanAjar: data[i][4]
      });
    }
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function addGuru(obj) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    
    if (!sheet) {
      sheet = ss.insertSheet('DataGuru');
      sheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar', 'Jurusan Ajar']);
    }
    
    // Cek Duplikat NIP
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == obj.nip) return { success: false, message: 'NIP Guru sudah terdaftar!' };
    }
    
    sheet.appendRow([obj.nip, obj.nama, obj.mapel, obj.kelas, obj.jurusan]);
    return { success: true, message: 'Data Guru berhasil disimpan!' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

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
        sheet.getRange(i + 1, 5).setValue(obj.jurusan);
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

function getTeachersByStudent(kelasSiswa, jurusanSiswa) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName('DataGuru');
    
    if (!sheet) return { success: false, message: 'Data Guru belum diatur.' };
    
    var data = sheet.getDataRange().getValues();
    var matchingTeachers = [];
    
    for (var i = 1; i < data.length; i++) {
      var gKelas = data[i][3];  
      var gJurusan = data[i][4]; 
      
      var kelasMatch = (gKelas == kelasSiswa);
      var jurusanMatch = (gJurusan == jurusanSiswa || gJurusan.toLowerCase() == 'umum' || gJurusan.toLowerCase() == 'semua');
      
      if (kelasMatch && jurusanMatch) {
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
    Logger.log('🚀 Memulai inisialisasi sistem...');
    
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
    // 2. SETUP SHEET DATA SISWA (LENGKAP)
    // ==========================================
    var dataSheet = ss.getSheetByName('DataSiswa');
    if (dataSheet) ss.deleteSheet(dataSheet);
    dataSheet = ss.insertSheet('DataSiswa');
    
    var headersSiswa = [
      'Timestamp', 'Nama Lengkap', 'NISN', 'Jenis Kelamin', 'Tgl Lahir', 
      'Nama Ayah', 'Nama Ibu', 'No Handphone', 'Kelas', 'Jurusan', 
      'Alamat', 'Kode Pos', 'Foto URL'
    ];
    dataSheet.appendRow(headersSiswa);
    dataSheet.getRange(1, 1, 1, headersSiswa.length).setBackground('#34A853').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Formatting
    dataSheet.getRange("A:A").setNumberFormat("dd/mm/yyyy hh:mm:ss");
    dataSheet.getRange("E:E").setNumberFormat("yyyy-mm-dd"); 
    dataSheet.getRange("C:C").setNumberFormat("@"); 
    dataSheet.getRange("H:H").setNumberFormat("@"); 
    dataSheet.getRange("L:L").setNumberFormat("@"); 

    // Data Dummy Siswa
    var now = new Date();
    var siswaData = [
      [now, 'Budi Santoso', '2024001', 'L', '2006-08-17', 'Bapak Budi', 'Ibu Budi', '081234567890', 'XII', 'IPA 1', 'Jl. Merdeka No. 10', '38001', '']
    ];
    dataSheet.getRange(2, 1, siswaData.length, headersSiswa.length).setValues(siswaData);

    // ==========================================
    // 3. SETUP SHEET DATA GURU
    // ==========================================
    var guruSheet = ss.getSheetByName('DataGuru');
    if (guruSheet) ss.deleteSheet(guruSheet);
    guruSheet = ss.insertSheet('DataGuru');
    
    guruSheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar', 'Jurusan Ajar']);
    guruSheet.getRange(1, 1, 1, 5).setBackground('#F4B400').setFontColor('#FFFFFF').setFontWeight('bold');
    guruSheet.getRange("A:A").setNumberFormat("@");
      
    var guruData = [
      ['101', 'Pak Joko Fisika', 'Fisika', 'XII', 'IPA 1'],
      ['102', 'Bu Sri Math', 'Matematika', 'XII', 'IPA 1']
    ];
    guruSheet.getRange(2, 1, guruData.length, 5).setValues(guruData);

    // ==========================================
    // 4. SETUP SHEET CONFIG (LENGKAP DENGAN 2 LOGO)
    // ==========================================
    var configSheet = ss.getSheetByName('Config');
    if (configSheet) ss.deleteSheet(configSheet);
    configSheet = ss.insertSheet('Config');
    
    configSheet.appendRow(['Key', 'Value']);
    configSheet.getRange(1, 1, 1, 2).setBackground('#000000').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Default Config Data (Update Terbaru)
    var configData = [
      ['kop_instansi_1', 'PEMERINTAH PROVINSI BENGKULU'],
      ['kop_instansi_2', 'DINAS PENDIDIKAN DAN KEBUDAYAAN'],
      ['kop_instansi_3', 'SMA NEGERI CONTOH'],
      ['kop_alamat', 'Jl. Contoh No. 123, Kota Bengkulu'],
      ['kop_logo_url', ''],       // Logo Kiri (Kosongkan defaultnya agar user upload sendiri)
      ['kop_logo_kanan_url', ''], // Logo Kanan (Baru!)
      ['ttd_kota', 'Bengkulu'],
      ['ttd_jabatan', 'Kepala Sekolah'],
      ['ttd_nama', 'Drs. H. Kepala Sekolah, M.Pd'],
      ['ttd_nip', '19700101 200001 1 001']
    ];
    configSheet.getRange(2, 1, configData.length, 2).setValues(configData);
    
    Logger.log('✅ Inisialisasi Selesai.');
    return { success: true, message: 'Database berhasil di-reset lengkap dengan Sheet Config terbaru!' };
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
    
    // Loop cari NISN
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] == nisn) { 
        
        dataSheet.getRange(i + 1, 1).setValue(new Date());


        if (fotoUrl) {
          dataSheet.getRange(i + 1, 7).setValue(fotoUrl);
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
function generatePDF(type, filters) {
  try {
    const config = getConfigMap();
    
    // Data TTD
    const ttdData = {
      kota: config['ttd_kota'] || 'Bengkulu',
      jabatan: config['ttd_jabatan'] || 'Kepala Sekolah',
      nama: config['ttd_nama'] || '..................',
      nip: config['ttd_nip'] || '..................'
    };

    // PROSES DUA LOGO (KIRI & KANAN)
    const logoKiriSrc = processLogo(config['kop_logo_url']);
    const logoKananSrc = processLogo(config['kop_logo_kanan_url']); // Tambahan Baru

    // Data Kop
    const kopData = {
      baris1: config['kop_instansi_1'] || 'PEMERINTAH PROVINSI',
      baris2: config['kop_instansi_2'] || 'DINAS PENDIDIKAN',
      baris3: config['kop_instansi_3'] || 'NAMA SEKOLAH',
      alamat: config['kop_alamat'] || 'Alamat Sekolah',
      logoKiri: logoKiriSrc,
      logoKanan: logoKananSrc // Masukkan ke object data
    };

    // ... (Logika pemilihan data siswa/guru TETAP SAMA seperti sebelumnya) ...
    // ... Copy paste logika "if (type === 'data_siswa')" dari kode Anda sebelumnya di sini ...
    
    // Bagian bawah fungsi ini juga TETAP SAMA, hanya variabelnya saja yang dipastikan masuk
    // Saya tulis ulang singkatnya:
    
    let data = [], title = "", subTitle = "", headers = [], subFolderName = "";

    if (type === 'data_siswa') {
       data = getExportData(type, filters);
       title = "LAPORAN DATA SISWA";
       subTitle = filters.kelas ? `KELAS ${filters.kelas}` : "SEMUA SISWA";
       subFolderName = "LAPORAN SISWA";
       headers = ["No", "Nama", "NISN", "L/P", "Tgl Lahir", "Ayah", "Ibu", "HP", "Kelas", "Jurusan", "Alamat", "Kode Pos"];
    } else if (type === 'data_guru') {
       data = getExportData(type, filters);
       title = "LAPORAN DATA GURU";
       subTitle = "DATA PENGAJAR AKTIF";
       subFolderName = "LAPORAN GURU";
       headers = ["No", "NIP", "Nama Guru", "Mata Pelajaran", "Kelas Ajar", "Jurusan Ajar"];
    }

    const html = generateReportHTML(title, subTitle, headers, data, ttdData, kopData);
    const blob = Utilities.newBlob(html, 'text/html', 'document.html');
    const pdfBlob = blob.getAs('application/pdf').setName(`${title} - ${new Date().getTime()}.pdf`);
    
    // Simpan ke Drive (Kode tetap sama)
    var folderId; 
    try { folderId = FOLDER_ID; } catch(e) { folderId = DriveApp.getRootFolder().getId(); }
    
    const rootFolder = DriveApp.getFolderById(folderId);
    let targetFolder;
    const folderSearch = rootFolder.getFoldersByName(subFolderName);
    if (folderSearch.hasNext()) targetFolder = folderSearch.next();
    else targetFolder = rootFolder.createFolder(subFolderName);

    const file = targetFolder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return { success: true, url: 'https://drive.google.com/uc?export=download&id=' + file.getId() };

  } catch (e) {
    return { success: false, message: 'Gagal PDF: ' + e.toString() };
  }
}
/**
 * Fungsi Utama Generate Excel
 * Membuat Spreadsheet sementara lalu mengembalikan URL export .xlsx
 */
function generateExcel(type, filters) {
  try {
    var ss = SpreadsheetApp.create("Temp_Export");
    var sheet = ss.getActiveSheet();
    
    // Ambil data lengkap dari fungsi getExportData yg sudah diupdate
    var data = getExportData(type, filters);
    
    var headers = [];
    if (type === 'data_siswa') {
       // HEADER EXCEL LENGKAP
       headers = [
        "No", "Nama Lengkap", "NISN", "L/P", "Tgl Lahir", 
        "Nama Ayah", "Nama Ibu", "No HP", "Kelas", "Jurusan", 
        "Alamat", "Kode Pos"
       ];
    } else {
       headers = ["No", "NIP", "Nama Guru", "Mata Pelajaran", "Kelas Ajar", "Jurusan Ajar"];
    }

    // Styling Header
    sheet.appendRow(headers);
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold').setBackground('#FFFF00').setBorder(true, true, true, true, true, true);

    // Tulis Data
    if(data.length > 0) {
      // Bersihkan tanda kutip (') yg dipakai untuk PDF hack agar bersih di Excel
      // (Opsional: Jika ingin angka murni di excel. Jika ingin tetap text, biarkan saja)
      var cleanData = data.map(row => row.map(cell => 
        (typeof cell === 'string' && cell.startsWith("'")) ? cell.substring(1) : cell
      ));
      
      sheet.getRange(2, 1, cleanData.length, cleanData[0].length).setValues(cleanData);
    }
    
    // Auto Resize Kolom agar rapi
    if (data.length > 0) {
       sheet.autoResizeColumns(1, headers.length);
    }

    var fileId = ss.getId();
    var file = DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    var url = "https://docs.google.com/spreadsheets/d/" + fileId + "/export?format=xlsx";
    return { success: true, url: url };

  } catch (e) {
    return { success: false, message: 'Gagal generate Excel: ' + e.toString() };
  }
}
// --- HELPER FUNCTIONS ---

function getExportData(type, filters) {
  var result = [];
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  if (type === 'data_siswa') {
    var sheet = ss.getSheetByName('DataSiswa');
    var raw = sheet.getDataRange().getValues();
    var no = 1;
    
    // Loop mulai baris ke-2 (index 1) karena baris 1 adalah Header
    for (var i = 1; i < raw.length; i++) {
      // Filter Logic (Kelas & Jurusan)
      var kls = raw[i][8]; // Kolom I (Index 8)
      var jrs = raw[i][9]; // Kolom J (Index 9)
      
      var passKelas = !filters.kelas || filters.kelas === 'all' || kls == filters.kelas;
      var passJurusan = !filters.jurusan || filters.jurusan === 'all' || jrs == filters.jurusan;
      
      if (passKelas && passJurusan) {
        
        // Format Tanggal Lahir (agar tidak muncul jam/menit di PDF)
        var tglLahir = raw[i][4];
        if (tglLahir instanceof Date) {
            tglLahir = Utilities.formatDate(tglLahir, Session.getScriptTimeZone(), "dd-MM-yyyy");
        }

        // Susun Data Sesuai Permintaan:
        // No, Nama, NISN, JK, Tgl Lahir, Ayah, Ibu, HP, Kelas, Jurusan, Alamat, Kode Pos
        result.push([
          no++,               // No
          raw[i][1],          // Nama Lengkap (Kolom B)
          "'" + raw[i][2],    // NISN (Kolom C) - Pakai kutip biar jadi string di Excel
          raw[i][3],          // Jenis Kelamin (Kolom D)
          tglLahir,           // Tgl Lahir (Kolom E)
          raw[i][5],          // Nama Ayah (Kolom F)
          raw[i][6],          // Nama Ibu (Kolom G)
          "'" + raw[i][7],    // No HP (Kolom H)
          raw[i][8],          // Kelas (Kolom I)
          raw[i][9],          // Jurusan (Kolom J)
          raw[i][10],         // Alamat (Kolom K)
          "'" + raw[i][11]    // Kode Pos (Kolom L)
        ]);
      }
    }
  } 
  else if (type === 'data_guru') {
    // ... Logika Guru tetap sama seperti sebelumnya ...
    var sheet = ss.getSheetByName('DataGuru');
    if(!sheet) return [];
    var raw = sheet.getDataRange().getValues();
    var no = 1;
    for (var i = 1; i < raw.length; i++) {
      result.push([
        no++,
        "'" + raw[i][0], raw[i][1], raw[i][2], raw[i][3], raw[i][4]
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