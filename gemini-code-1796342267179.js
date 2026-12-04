// Nama-nama sheet yang akan dibuat otomatis
const SHEET_GURU = "Guru";
const SHEET_SISWA = "Data_Siswa";
const SHEET_PRESENSI = "Presensi";
const SHEET_NILAI = "Nilai";

// Konfigurasi Arsip Google Drive
const ARCHIVE_EMAIL = "dwi.andika17@gmail.com";
const ARCHIVE_FOLDER_NAME = "Arsip_PJOK_SMA";

function doGet() {
  setupSheets();
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Sistem Presensi & Penilaian PJOK SMA')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Inisialisasi Sheet otomatis jika belum ada
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  if (!ss.getSheetByName(SHEET_GURU)) {
    const sGuru = ss.insertSheet(SHEET_GURU);
    sGuru.appendRow(["NIP", "Nama Lengkap"]);
    sGuru.appendRow(["198501012010011001", "Budi Santoso, S.Pd"]);
  }
  
  if (!ss.getSheetByName(SHEET_SISWA)) {
    const sSiswa = ss.insertSheet(SHEET_SISWA);
    sSiswa.appendRow(["Kelas", "NIS", "Nama Siswa", "Jenis Kelamin"]);
  }
  
  if (!ss.getSheetByName(SHEET_PRESENSI)) {
    const sPresensi = ss.insertSheet(SHEET_PRESENSI);
    sPresensi.appendRow(["ID_Log", "Tanggal", "Kelas", "NIS", "Nama Siswa", "Status"]);
  }
  
  if (!ss.getSheetByName(SHEET_NILAI)) {
    const sNilai = ss.insertSheet(SHEET_NILAI);
    sNilai.appendRow(["ID_Log", "Tanggal", "Kelas", "Materi", "NIS", "Nama Siswa", "Nilai"]);
  }
}

// Mendapatkan / Membuat Folder Arsip di Google Drive & Membagikan ke Email Tujuan
function getArchiveFolder() {
  let folder;
  const folders = DriveApp.getFoldersByName(ARCHIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    folder = folders.next();
  } else {
    folder = DriveApp.createFolder(ARCHIVE_FOLDER_NAME);
  }

  try {
    const currentUser = Session.getActiveUser().getEmail();
    if (currentUser && currentUser.toLowerCase() !== ARCHIVE_EMAIL.toLowerCase()) {
      folder.addEditor(ARCHIVE_EMAIL);
    }
  } catch (err) {
    // Abaikan jika pembatasan domain workspace
  }

  return folder;
}

// Simpan Arsip File ke Google Drive (Base64 / CSV / HTML Cetak)
function simpanArsipKeDrive(namaFile, mimeType, base64OrTextContent, kategori) {
  try {
    const folder = getArchiveFolder();
    let subFolder;
    const subName = kategori || "Umum";
    const subFolders = folder.getFoldersByName(subName);
    if (subFolders.hasNext()) {
      subFolder = subFolders.next();
    } else {
      subFolder = folder.createFolder(subName);
      try {
        subFolder.addEditor(ARCHIVE_EMAIL);
      } catch (e) {}
    }

    let blob;
    if (mimeType === "text/html" || mimeType === "text/csv") {
      blob = Utilities.newBlob(base64OrTextContent, mimeType, namaFile);
    } else {
      const decoded = Utilities.base64Decode(base64OrTextContent);
      blob = Utilities.newBlob(decoded, mimeType, namaFile);
    }

    const file = subFolder.createFile(blob);
    try {
      file.addEditor(ARCHIVE_EMAIL);
    } catch (e) {}

    return {
      success: true,
      fileName: file.getName(),
      fileUrl: file.getUrl(),
      sharedWith: ARCHIVE_EMAIL
    };
  } catch (err) {
    return {
      success: false,
      message: "Gagal mengarsipkan ke Drive: " + err.message
    };
  }
}

// Verifikasi Login (NIP atau Nama Lengkap + Password Pjokjaya02@)
function verifyLogin(username, password) {
  if (password !== "Pjokjaya02@") {
    return { success: false, message: "Password salah! Gunakan password yang ditentukan." };
  }
  
  const cleanUser = username.trim().toLowerCase();
  if (!cleanUser) {
    return { success: false, message: "Masukkan NIP atau Nama Lengkap." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_GURU);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    const nip = String(data[i][0]).trim().toLowerCase();
    const nama = String(data[i][1]).trim().toLowerCase();
    
    if (cleanUser === nip || cleanUser === nama) {
      return { 
        success: true, 
        guru: { nip: data[i][0], nama: data[i][1] } 
      };
    }
  }
  
  if (data.length <= 1) {
    return {
      success: true,
      guru: { nip: username.trim(), nama: username.trim() }
    };
  }

  return { success: false, message: "NIP atau Nama Lengkap tidak terdaftar di sheet Guru." };
}

// Import Data Siswa dari Excel (Array of Objects)
function importDataSiswa(rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SISWA);
  
  if (!rows || rows.length === 0) {
    return { success: false, message: "Data Excel kosong." };
  }

  const formattedRows = rows.map(r => [
    String(r.kelas || "").trim().toUpperCase(),
    String(r.nis || "-").trim(),
    String(r.nama || "").trim(),
    String(r.jk || "-").trim().toUpperCase()
  ]).filter(r => r[0] !== "" && r[2] !== "");

  if (formattedRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, formattedRows.length, 4).setValues(formattedRows);
  }
  
  return { success: true, count: formattedRows.length };
}

// Import Nilai per Materi dari File (Excel / CSV)
function importNilaiMateri(tanggal, kelasDefault, materiDefault, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NILAI);
  
  if (!rows || rows.length === 0) {
    return { success: false, message: "Data file kosong." };
  }

  const timestamp = new Date().getTime();
  const formattedRows = [];

  rows.forEach((r, idx) => {
    const kls = String(r.kelas || kelasDefault || "").trim().toUpperCase();
    const mat = String(r.materi || materiDefault || "").trim();
    const nis = String(r.nis || "-").trim();
    const nama = String(r.nama || "").trim();
    const nilaiNum = Number(r.nilai);

    if (kls !== "" && mat !== "" && nama !== "" && !isNaN(nilaiNum)) {
      formattedRows.push([
        timestamp + "_" + idx,
        tanggal,
        kls,
        mat,
        nis,
        nama,
        nilaiNum
      ]);
    }
  });

  if (formattedRows.length === 0) {
    return { success: false, message: "Tidak ada baris valid untuk disimpan (pastikan Kelas, Materi, Nama, dan Nilai terisi)." };
  }

  sheet.getRange(sheet.getLastRow() + 1, 1, formattedRows.length, 7).setValues(formattedRows);
  return { success: true, count: formattedRows.length };
}

// Ambil Daftar Kelas & Siswa
function getSiswaData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SISWA);
  const data = sheet.getDataRange().getValues();
  const list = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][2]) {
      list.push({
        rowIndex: i + 1,
        kelas: String(data[i][0]).trim(),
        nis: String(data[i][1]).trim(),
        nama: String(data[i][2]).trim(),
        jk: String(data[i][3]).trim()
      });
    }
  }
  return list;
}

// Hapus Satu Siswa berdasarkan Kelas, NIS, dan Nama
function hapusSiswa(kelas, nis, nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SISWA);
  const data = sheet.getDataRange().getValues();
  let deletedCount = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    const kls = String(data[i][0]).trim();
    const n = String(data[i][1]).trim();
    const nm = String(data[i][2]).trim();

    if (kls === kelas && n === nis && nm === nama) {
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  return { success: true, count: deletedCount };
}

// Hapus Seluruh Siswa dalam Satu Kelas (Opsional hapus juga Presensi & Nilai kelas tersebut)
function hapusKelas(kelas, hapusRiwayat) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetSiswa = ss.getSheetByName(SHEET_SISWA);
  const dataSiswa = sheetSiswa.getDataRange().getValues();
  let deletedSiswa = 0;

  for (let i = dataSiswa.length - 1; i >= 1; i--) {
    if (String(dataSiswa[i][0]).trim() === kelas) {
      sheetSiswa.deleteRow(i + 1);
      deletedSiswa++;
    }
  }

  if (hapusRiwayat) {
    hapusBarisByKelas(ss.getSheetByName(SHEET_PRESENSI), 2, kelas);
    hapusBarisByKelas(ss.getSheetByName(SHEET_NILAI), 2, kelas);
  }

  return { success: true, count: deletedSiswa };
}

function hapusBarisByKelas(sheet, colIndex, kelas) {
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][colIndex]).trim() === kelas) {
      sheet.deleteRow(i + 1);
    }
  }
}

// Simpan Presensi
function simpanPresensi(tanggal, kelas, records) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PRESENSI);
  const timestamp = new Date().getTime();
  
  const rows = records.map((rec, idx) => [
    timestamp + "_" + idx,
    tanggal,
    kelas,
    rec.nis,
    rec.nama,
    rec.status
  ]);
  
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
  }
  return { success: true };
}

// Simpan Nilai Materi
function simpanNilai(tanggal, kelas, materi, records) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NILAI);
  const timestamp = new Date().getTime();
  
  const rows = records.map((rec, idx) => [
    timestamp + "_" + idx,
    tanggal,
    kelas,
    materi.trim(),
    rec.nis,
    rec.nama,
    Number(rec.nilai) || 0
  ]);
  
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 7).setValues(rows);
  }
  return { success: true };
}

// Hapus Nilai berdasarkan filter (Kelas, Materi, Tanggal opsional, Siswa opsional)
function hapusNilaiData(kelas, materi, tanggal, namaSiswa) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NILAI);
  const data = sheet.getDataRange().getValues();
  let deletedCount = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    const rowTgl = formatTanggal(data[i][1]);
    const rowKelas = String(data[i][2]).trim();
    const rowMateri = String(data[i][3]).trim();
    const rowNama = String(data[i][5]).trim();

    const matchKelas = !kelas || rowKelas === kelas;
    const matchMateri = !materi || rowMateri === materi;
    const matchTanggal = !tanggal || rowTgl === tanggal;
    const matchNama = !namaSiswa || rowNama === namaSiswa;

    if (matchKelas && matchMateri && matchTanggal && matchNama) {
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  return { success: true, count: deletedCount };
}

// Hapus Data Presensi berdasarkan filter (Kelas, Nama Siswa opsional, Tanggal opsional)
function hapusPresensiData(kelas, namaSiswa, tanggal) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PRESENSI);
  const data = sheet.getDataRange().getValues();
  let deletedCount = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    const rowTgl = formatTanggal(data[i][1]);
    const rowKelas = String(data[i][2]).trim();
    const rowNama = String(data[i][4]).trim();

    const matchKelas = !kelas || rowKelas === kelas;
    const matchNama = !namaSiswa || rowNama === namaSiswa;
    const matchTanggal = !tanggal || rowTgl === tanggal;

    if (matchKelas && matchNama && matchTanggal) {
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  return { success: true, count: deletedCount };
}

// Ambil Data Rekap Presensi & Nilai untuk Cetak
function getRekapData(kelas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const siswaAll = getSiswaData().filter(s => s.kelas === kelas);
  
  const sPresensi = ss.getSheetByName(SHEET_PRESENSI).getDataRange().getValues();
  const presensiList = [];
  for (let i = 1; i < sPresensi.length; i++) {
    if (String(sPresensi[i][2]).trim() === kelas) {
      presensiList.push({
        tanggal: formatTanggal(sPresensi[i][1]),
        nis: String(sPresensi[i][3]).trim(),
        nama: String(sPresensi[i][4]).trim(),
        status: String(sPresensi[i][5]).trim()
      });
    }
  }
  
  const sNilai = ss.getSheetByName(SHEET_NILAI).getDataRange().getValues();
  const nilaiList = [];
  const materiSet = new Set();
  
  for (let i = 1; i < sNilai.length; i++) {
    if (String(sNilai[i][2]).trim() === kelas) {
      const mat = String(sNilai[i][3]).trim();
      materiSet.add(mat);
      nilaiList.push({
        tanggal: formatTanggal(sNilai[i][1]),
        materi: mat,
        nis: String(sNilai[i][4]).trim(),
        nama: String(sNilai[i][5]).trim(),
        nilai: Number(sNilai[i][6]) || 0
      });
    }
  }
  
  return {
    siswa: siswaAll,
    presensi: presensiList,
    nilai: nilaiList,
    materiList: Array.from(materiSet)
  };
}

function formatTanggal(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val);
}