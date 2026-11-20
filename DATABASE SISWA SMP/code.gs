// ================== KONFIGURASI ==================
// Ganti dengan ID Spreadsheet Anda
var SPREADSHEET_ID = 'ubah'; // Ganti dengan ID Spreadsheet Anda
var FOLDER_ID = 'ubah'; // Ganti dengan ID Folder Google Drive untuk menyimpan foto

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
    if (!dataSheet) {
      return { success: false, message: 'Sheet DataSiswa tidak ditemukan!' };
    }
    
    // --- UPDATE PERMISSION GURU (Tanpa Jurusan) ---
    var guruPermissions = [];
    if (role === 'Guru') {
      var guruSheet = ss.getSheetByName('DataGuru');
      if (guruSheet) {
        var gData = guruSheet.getDataRange().getValues();
        for (var g = 1; g < gData.length; g++) {
          if (gData[g][0] == nisn) { 
            guruPermissions.push({
              kelas: gData[g][3] // Hanya ambil Kelas
            });
          }
        }
      }
    }
    // --------------------------------
    
    var data = dataSheet.getDataRange().getValues();
    var result = [];
    
    for (var i = 1; i < data.length; i++) {
      var formattedDate = '';
      if (data[i][0] instanceof Date) {
        formattedDate = Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
      } else {
        formattedDate = data[i][0].toString();
      }

      // --- STRUKTUR BARU (Tanpa Jurusan) ---
      // Kolom 0: Timestamp
      // Kolom 1: Nama
      // Kolom 2: NISN
      // Kolom 3: Kelas
      // Kolom 4: Alamat (Maju dari index 5)
      // Kolom 5: FotoUrl (Maju dari index 6)
      
      var row = {
        timestamp: formattedDate,
        nama: data[i][1],
        nisn: data[i][2],
        kelas: data[i][3],
        // jurusan: data[i][4], <-- HAPUS INI
        alamat: data[i][4],  // Geser index jadi 4
        fotoUrl: processImageUrl(data[i][5]) // Geser index jadi 5
      };

      if (role === 'Admin') {
        result.push(row);
      } else if (role === 'Siswa') {
        if (data[i][2] == nisn) {
          result.push(row);
        }
      } else if (role === 'Guru') {
        var isStudentAllowed = false;
        for (var p = 0; p < guruPermissions.length; p++) {
           if (row.kelas == guruPermissions[p].kelas) { // Cek Kelas Saja
             isStudentAllowed = true;
             break; 
           }
        }
        if (isStudentAllowed) {
          result.push(row);
        }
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
      if (data[i][2] == obj.nisn) {
        return { success: false, message: 'NISN sudah terdaftar!' };
      }
    }
    
    var timestamp = new Date();
    // --- SUSUNAN DATA BARU ---
    var newRow = [
      timestamp,
      obj.nama,
      obj.nisn,
      obj.kelas,
      // obj.jurusan, <-- HAPUS
      obj.alamat,
      obj.fotoUrl || ''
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
        // Update kolom (Index + 1 karena row spreadsheet mulai dari 1)
        dataSheet.getRange(i + 1, 1).setValue(new Date());
        dataSheet.getRange(i + 1, 2).setValue(obj.nama);
        // NISN (Kolom 3) tidak diubah
        dataSheet.getRange(i + 1, 4).setValue(obj.kelas);
        
        // --- PERUBAHAN KOLOM ---
        // dataSheet.getRange(i + 1, 5).setValue(obj.jurusan); <-- HAPUS
        
        dataSheet.getRange(i + 1, 5).setValue(obj.alamat); // Alamat pindah ke Kolom 5 (E)
        
        if (obj.fotoUrl) {
          dataSheet.getRange(i + 1, 6).setValue(obj.fotoUrl); // Foto pindah ke Kolom 6 (F)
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
        kelasAjar: data[i][3]
        // jurusanAjar dihapus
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
      sheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar']); // Header Baru
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == obj.nip) return { success: false, message: 'NIP Guru sudah terdaftar!' };
    }
    
    // Hapus obj.jurusan
    sheet.appendRow([obj.nip, obj.nama, obj.mapel, obj.kelas]);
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
        // Hapus update jurusan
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
      // var gJurusan = data[i][4]; <-- HAPUS INI
      
      // LOGIKA BARU: CUKUP CEK KELAS SAJA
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
    
    var folder = DriveApp.getFolderById(FOLDER_ID);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // URL Hack agar gambar bisa tampil langsung di HTML (Anti-Block)
    var directUrl = 'https://lh3.googleusercontent.com/d/' + file.getId();
    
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
    
    // 1. SETUP SHEET USERS (UPDATE STRUKTUR)
    var usersSheet = ss.getSheetByName('Users');
    if (usersSheet) ss.deleteSheet(usersSheet);
    usersSheet = ss.insertSheet('Users');
    
    // Header baru: tambahkan 'nama_lengkap' di kolom E
    usersSheet.appendRow(['username', 'password', 'role', 'nisn', 'nama_lengkap']);
    usersSheet.getRange(1, 1, 1, 5).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Data User Default dengan Nama Lengkap
    var usersData = [
      ['admin', 'admin123', 'Admin', '', 'Administrator Sistem'],
      ['guru1', 'guru123', 'Guru', '101', 'Pak Joko Fisika'],
      ['guru2', 'guru456', 'Guru', '102', 'Bu Sri Matematika'],
      ['budi', 'budi123', 'Siswa', '2024001', 'Budi Santoso'],
      ['siti', 'siti123', 'Siswa', '2024002', 'Siti Nurhaliza']
    ];
    usersSheet.getRange(2, 1, usersData.length, 5).setValues(usersData);
    
// 2. SETUP SHEET DATA SISWA
    var dataSheet = ss.getSheetByName('DataSiswa');
    if (dataSheet) ss.deleteSheet(dataSheet);
    dataSheet = ss.insertSheet('DataSiswa');
    
    // HEADER BARU TANPA JURUSAN
    dataSheet.appendRow(['timestamp', 'nama', 'nisn', 'kelas', 'alamat', 'fotoUrl']);
    dataSheet.getRange(1, 1, 1, 6).setBackground('#34A853').setFontColor('#FFFFFF').setFontWeight('bold');
    
    var now = new Date();
    // CONTOH DATA BARU
    var siswaData = [
      [now, 'Budi Santoso', '2024001', 'XII', 'Jl. Merdeka No. 10', ''],
      [now, 'Siti Nurhaliza', '2024002', 'XII', 'Jl. Sudirman No. 25', '']
    ];
    dataSheet.getRange(2, 1, siswaData.length, 6).setValues(siswaData);
    dataSheet.getRange(2, 1, siswaData.length, 1).setNumberFormat('dd/mm/yyyy hh:mm:ss');

    // 3. SETUP SHEET DATA GURU
    var guruSheet = ss.getSheetByName('DataGuru');
    if (guruSheet) ss.deleteSheet(guruSheet);
    guruSheet = ss.insertSheet('DataGuru');
    
    // HEADER BARU TANPA JURUSAN
    guruSheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar']);
    guruSheet.getRange(1, 1, 1, 4).setBackground('#F4B400').setFontColor('#FFFFFF').setFontWeight('bold');
    
    var guruData = [
      ['101', 'Pak Joko Fisika', 'Fisika', 'XII'],
      ['102', 'Bu Sri Math', 'Matematika', 'XII']
    ];
    guruSheet.getRange(2, 1, guruData.length, 4).setValues(guruData);
    
    return { success: true, message: 'System Initialized Successfully (No Majors)!' };
  } catch (error) {
    Logger.log('Error: ' + error.toString());
    return { success: false, message: error.toString() };
  }
}



function initializeSheets() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    Logger.log('🚀 Memulai inisialisasi sistem...');
    
    // 1. SETUP SHEET USERS (UPDATE STRUKTUR)
    var usersSheet = ss.getSheetByName('Users');
    if (usersSheet) ss.deleteSheet(usersSheet);
    usersSheet = ss.insertSheet('Users');
    
    // Header baru: tambahkan 'nama_lengkap' di kolom E
    usersSheet.appendRow(['username', 'password', 'role', 'nisn', 'nama_lengkap']);
    usersSheet.getRange(1, 1, 1, 5).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Data User Default dengan Nama Lengkap
    var usersData = [
      ['admin', 'admin123', 'Admin', '', 'Administrator Sistem'],
      ['guru1', 'guru123', 'Guru', '101', 'Pak Joko Fisika'],
      ['guru2', 'guru456', 'Guru', '102', 'Bu Sri Matematika'],
      ['budi', 'budi123', 'Siswa', '2024001', 'Budi Santoso'],
      ['siti', 'siti123', 'Siswa', '2024002', 'Siti Nurhaliza']
    ];
    usersSheet.getRange(2, 1, usersData.length, 5).setValues(usersData);
    
// 2. SETUP SHEET DATA SISWA
    var dataSheet = ss.getSheetByName('DataSiswa');
    if (dataSheet) ss.deleteSheet(dataSheet);
    dataSheet = ss.insertSheet('DataSiswa');
    
    // HEADER BARU TANPA JURUSAN
    dataSheet.appendRow(['timestamp', 'nama', 'nisn', 'kelas', 'alamat', 'fotoUrl']);
    dataSheet.getRange(1, 1, 1, 6).setBackground('#34A853').setFontColor('#FFFFFF').setFontWeight('bold');
    
    var now = new Date();
    // CONTOH DATA BARU
    var siswaData = [
      [now, 'Budi Santoso', '2024001', 'XII', 'Jl. Merdeka No. 10', ''],
      [now, 'Siti Nurhaliza', '2024002', 'XII', 'Jl. Sudirman No. 25', '']
    ];
    dataSheet.getRange(2, 1, siswaData.length, 6).setValues(siswaData);
    dataSheet.getRange(2, 1, siswaData.length, 1).setNumberFormat('dd/mm/yyyy hh:mm:ss');

    // 3. SETUP SHEET DATA GURU
    var guruSheet = ss.getSheetByName('DataGuru');
    if (guruSheet) ss.deleteSheet(guruSheet);
    guruSheet = ss.insertSheet('DataGuru');
    
    // HEADER BARU TANPA JURUSAN
    guruSheet.appendRow(['NIP', 'Nama Guru', 'Mata Pelajaran', 'Kelas Ajar']);
    guruSheet.getRange(1, 1, 1, 4).setBackground('#F4B400').setFontColor('#FFFFFF').setFontWeight('bold');
    
    var guruData = [
      ['101', 'Pak Joko Fisika', 'Fisika', 'XII'],
      ['102', 'Bu Sri Math', 'Matematika', 'XII']
    ];
    guruSheet.getRange(2, 1, guruData.length, 4).setValues(guruData);
    
    return { success: true, message: 'System Initialized Successfully (No Majors)!' };
  } catch (error) {
    Logger.log('Error: ' + error.toString());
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
          // UPDATE KOLOM FOTO (Sekarang di kolom 6 / F)
          dataSheet.getRange(i + 1, 6).setValue(fotoUrl); 
        }
        
        return { success: true, message: 'Foto profil berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'NISN tidak ditemukan!' };
  } catch (error) {
    return { success: false, message: 'Error: ' + error.toString() };
  }
}