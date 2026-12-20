/**
 * Google Apps Script - Backend Terpadu Website, CMS, SPMB, Portal Siswa & Data Siswa Aktif SMK MEKANIKA
 * Database: Google Sheets (Tab "Data Pendaftar", "Users", "CMS_Content", "Data Siswa Aktif", "Data Alumni")
 * Penyimpanan Berkas (KTP & Pas Foto): Google Drive
 */

const SHEET_NAME = "Data Pendaftar";
const USERS_SHEET_NAME = "Users";
const CMS_SHEET_NAME = "CMS_Content";
const ACTIVE_STUDENTS_SHEET = "Data Siswa Aktif";
const ALUMNI_SHEET_NAME = "Data Alumni";
const DRIVE_FOLDER_NAME = "Berkas SPMB SMK MEKANIKA 2025";

const HEADERS = [
  "Waktu Daftar", "Kode Registrasi", "Status Seleksi", "Jadwal Tes",
  "NISN", "NIK Siswa", "Nama Lengkap", "Jenis Kelamin", "Tempat Lahir",
  "Tanggal Lahir", "Status Keluarga", "Anak Ke", "Jumlah Saudara",
  "Tinggi Badan (cm)", "Hobi", "Cita-Cita", "Pernah PAUD/TK", "Nama PAUD/TK",
  "Email Siswa", "No HP/WA Siswa", "Nomor KIP", "Alamat KK",
  "Nama Ayah", "Pendidikan Ayah", "Pekerjaan Ayah", "Penghasilan Ayah",
  "No HP Ayah", "NIK Ayah", "Link KTP Ayah",
  "Nama Ibu", "Pendidikan Ibu", "Pekerjaan Ibu", "Penghasilan Ibu",
  "No HP Ibu", "NIK Ibu", "Link KTP Ibu",
  "Nama Wali", "Pendidikan Wali", "Pekerjaan Wali", "Penghasilan Wali",
  "No HP Wali", "NIK Wali", "Link KTP Wali",
  "NPSN Asal", "Nama Sekolah Asal", "Status Sekolah", "Tahun Lulus",
  "Jurusan Pilihan 1", "Jurusan Pilihan 2", "Mondok Pesantren",
  "Nama Pondok", "Nama Kyai", "No HP Kyai", "Alamat Pondok",
  "Link Pas Foto 3x4", "Password Siswa", "Catatan Admin"
];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 56).setValue("Password Siswa").setFontWeight("bold").setBackground("#e2e7ff");
    sheet.getRange(1, 57).setValue("Catatan Admin").setFontWeight("bold").setBackground("#e2e7ff");
  }
  return sheet;
}

function getOrCreateUsersSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(USERS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Username", "Password", "Nama Lengkap", "Role"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.appendRow(["admin", "admin123", "Humas & IT SMK Mekanika", "admin"]);
    sheet.appendRow(["staf", "staf123", "Staf Pelayanan SPMB", "staf"]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateCmsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CMS_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(CMS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Key", "UpdatedAt", "UpdatedBy", "JsonData"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateActiveStudentsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ACTIVE_STUDENTS_SHEET);
  if (!sheet) sheet = ss.insertSheet(ACTIVE_STUDENTS_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["ID", "Waktu Input", "NIS / NISN", "Nama Lengkap", "Jurusan", "Kelas", "Status"]);
    sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateAlumniSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ALUMNI_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(ALUMNI_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["ID", "Waktu Input", "Nama Lengkap", "Tahun Lulus", "Jurusan", "Pekerjaan / Peran", "Kutipan Testimoni", "Link Foto"]);
    sheet.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function listAlumniItems() {
  const sheet = getOrCreateAlumniSheet();
  const rows = sheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0] && !rows[i][2]) continue;
    items.push({
      id: String(rows[i][0] || ("ALU-ROW-" + (i + 1))),
      waktu_input: String(rows[i][1] || ""),
      name: String(rows[i][2] || ""),
      year: String(rows[i][3] || ""),
      major: String(rows[i][4] || ""),
      role: String(rows[i][5] || ""),
      quote: String(rows[i][6] || ""),
      photo: String(rows[i][7] || "")
    });
  }
  return items;
}

function findStudentRowByNisnAndRegCode(sheet, nisn, regCode) {
  const values = sheet.getDataRange().getValues();
  const nisnClean = String(nisn || "").trim().toLowerCase();
  const regClean = String(regCode || "").trim().toLowerCase();
  if (!nisnClean || !regClean) {
    return { error: "NISN dan Kode Registrasi wajib diisi." };
  }
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowReg = String(row[1] || "").trim().toLowerCase();
    const rowNisn = String(row[4] || "").trim().toLowerCase();
    if (rowReg === regClean && rowNisn === nisnClean) {
      return { rowIndex: i + 1, row: row };
    }
  }
  return { error: "Data siswa dengan NISN dan Kode Registrasi tersebut tidak ditemukan." };
}

function computeActiveStudentCounts() {
  const sheet = getOrCreateActiveStudentsSheet();
  const rows = sheet.getDataRange().getValues();
  const counts = {
    total: 0,
    byMajor: {
      "Teknik Kendaraan Ringan (TKR)": 0,
      "Teknik Sepeda Motor (TSM)": 0,
      "Desain Komunikasi Visual (DKV)": 0,
      "Akuntansi dan Keuangan Lembaga (AKL)": 0,
      "Asisten Keperawatan dan Caregiver (AKC)": 0
    }
  };
  for (let i = 1; i < rows.length; i++) {
    const nama = String(rows[i][3] || "").trim();
    const jurusan = String(rows[i][4] || "").trim();
    const status = String(rows[i][6] || "Aktif").trim();
    if (!nama || status === "Nonaktif") continue;
    counts.total++;
    if (counts.byMajor[jurusan] !== undefined) {
      counts.byMajor[jurusan]++;
    } else if (jurusan) {
      counts.byMajor[jurusan] = 1;
    }
  }
  return counts;
}

function authenticateUser(username, password) {
  const usersSheet = getOrCreateUsersSheet();
  const rows = usersSheet.getDataRange().getValues();
  const u = String(username || "").trim();
  const p = String(password || "").trim();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === u && String(rows[i][1]).trim() === p) {
      return {
        username: String(rows[i][0]).trim(),
        name: String(rows[i][2] || rows[i][0]).trim(),
        role: String(rows[i][3] || "staf").trim().toLowerCase()
      };
    }
  }
  return null;
}

function findStudentRow(sheet, identifier, password) {
  const values = sheet.getDataRange().getValues();
  const idClean = String(identifier || "").trim().toLowerCase();
  const pwdClean = String(password || "").trim();
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const regCode = String(row[1] || "").trim().toLowerCase();
    const nisn = String(row[4] || "").trim().toLowerCase();
    const storedPwd = String(row[55] || "").trim();
    if ((regCode === idClean || nisn === idClean) && idClean !== "") {
      if (storedPwd === pwdClean) return { rowIndex: i + 1, row: row };
      return { error: "Password salah." };
    }
  }
  return { error: "NISN atau Kode Registrasi tidak ditemukan." };
}

function getOrCreateFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

function saveBase64File(fileObj, prefix, folder) {
  if (!fileObj || !fileObj.base64 || !fileObj.name) return "-";
  try {
    const contentType = fileObj.type || "application/octet-stream";
    const bytes = Utilities.base64Decode(fileObj.base64);
    const blob = Utilities.newBlob(bytes, contentType, prefix + "_" + fileObj.name);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return "Gagal upload: " + err.message;
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function rowToApplicantObject(row, rowIndex) {
  return {
    rowIndex: rowIndex,
    waktu_daftar: row[0] ? String(row[0]) : "",
    regCode: String(row[1] || ""),
    selectionStatus: String(row[2] || ""),
    schedule: String(row[3] || ""),
    nisn: String(row[4] || ""),
    nik_siswa: String(row[5] || ""),
    nama_siswa: String(row[6] || ""),
    gender: String(row[7] || ""),
    tempat_lahir: String(row[8] || ""),
    tanggal_lahir: String(row[9] || ""),
    family_status: String(row[10] || ""),
    anak_ke: String(row[11] || ""),
    jumlah_saudara: String(row[12] || ""),
    tinggi_badan: String(row[13] || ""),
    hobi: String(row[14] || ""),
    cita_cita: String(row[15] || ""),
    pernah_paud: String(row[16] || ""),
    nama_paud: String(row[17] || ""),
    email_siswa: String(row[18] || ""),
    hp_siswa: String(row[19] || ""),
    nomor_kip: String(row[20] || ""),
    alamat_kk: String(row[21] || ""),
    nama_ayah: String(row[22] || ""),
    hp_ayah: String(row[26] || ""),
    link_ktp_ayah: String(row[28] || ""),
    nama_ibu: String(row[29] || ""),
    hp_ibu: String(row[33] || ""),
    link_ktp_ibu: String(row[35] || ""),
    nama_wali: String(row[36] || ""),
    link_ktp_wali: String(row[42] || ""),
    npsn_asal: String(row[43] || ""),
    nama_sekolah_asal: String(row[44] || ""),
    school_status: String(row[45] || ""),
    tahun_lulus: String(row[46] || ""),
    jurusan_satu: String(row[47] || ""),
    jurusan_dua: String(row[48] || ""),
    mondok: String(row[49] || ""),
    nama_pondok: String(row[50] || ""),
    link_pas_foto: String(row[54] || ""),
    catatan_admin: String(row[56] || "")
  };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = e.postData ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = String(data.action || "").trim();

    // 1. LOGIN ADMIN / STAF
    if (action === "login") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Username atau password salah." });
      return jsonResponse({ status: "success", user: user });
    }

    // 2. LOGIN SISWA
    if (action === "student_login") {
      const sheet = getOrCreateSheet();
      const found = findStudentRow(sheet, data.identifier, data.password);
      if (found.error) return jsonResponse({ status: "error", message: found.error });
      return jsonResponse({ status: "success", student: rowToApplicantObject(found.row, found.rowIndex) });
    }

    // 3. UPLOAD ULANG BERKAS SISWA
    if (action === "student_reupload") {
      const sheet = getOrCreateSheet();
      const found = findStudentRow(sheet, data.identifier, data.password);
      if (found.error) return jsonResponse({ status: "error", message: found.error });
      const folder = getOrCreateFolder();
      const regCode = String(found.row[1] || "");
      const nisn = String(found.row[4] || "siswa");
      const filePrefix = nisn + "_" + regCode + "_REUPLOAD";
      const fileType = data.fileType || "";
      const fileObj = data.fileObj;
      if (!fileObj || !fileObj.base64) return jsonResponse({ status: "error", message: "Berkas tidak valid." });

      const newUrl = saveBase64File(fileObj, filePrefix + "_" + fileType, folder);
      if (fileType === "pas_foto") sheet.getRange(found.rowIndex, 55).setValue(newUrl);
      else if (fileType === "ktp_ayah") sheet.getRange(found.rowIndex, 29).setValue(newUrl);
      else if (fileType === "ktp_ibu") sheet.getRange(found.rowIndex, 36).setValue(newUrl);
      else if (fileType === "ktp_wali") sheet.getRange(found.rowIndex, 43).setValue(newUrl);
      else return jsonResponse({ status: "error", message: "Jenis berkas tidak dikenali." });

      sheet.getRange(found.rowIndex, 3).setValue("Menunggu Verifikasi Ulang");
      const updatedRow = sheet.getRange(found.rowIndex, 1, 1, HEADERS.length).getValues()[0];
      return jsonResponse({
        status: "success",
        message: "Berkas berhasil diperbarui dan dikirim ulang untuk diverifikasi.",
        student: rowToApplicantObject(updatedRow, found.rowIndex)
      });
    }

    // 3B. PORTAL SISWA (NISN + KODE REGISTRASI)
    if (action === "student_portal") {
      const sheet = getOrCreateSheet();
      const found = findStudentRowByNisnAndRegCode(sheet, data.nisn, data.regCode);
      if (found.error) return jsonResponse({ status: "error", message: found.error });
      return jsonResponse({ status: "success", student: rowToApplicantObject(found.row, found.rowIndex) });
    }

    // 3C. UPLOAD ULANG BERKAS (NISN + KODE REGISTRASI, MULTI-FILE)
    if (action === "reupload") {
      const sheet = getOrCreateSheet();
      const found = findStudentRowByNisnAndRegCode(sheet, data.nisn, data.regCode);
      if (found.error) return jsonResponse({ status: "error", message: found.error });
      const folder = getOrCreateFolder();
      const regCode = String(found.row[1] || "");
      const nisn = String(found.row[4] || "siswa");
      const filePrefix = nisn + "_" + regCode + "_REUPLOAD";
      let uploadedCount = 0;

      if (data.file_pas_foto && data.file_pas_foto.base64) {
        sheet.getRange(found.rowIndex, 55).setValue(saveBase64File(data.file_pas_foto, filePrefix + "_Foto_3x4", folder));
        uploadedCount++;
      }
      if (data.file_ktp_ayah && data.file_ktp_ayah.base64) {
        sheet.getRange(found.rowIndex, 29).setValue(saveBase64File(data.file_ktp_ayah, filePrefix + "_KTP_Ayah", folder));
        uploadedCount++;
      }
      if (data.file_ktp_ibu && data.file_ktp_ibu.base64) {
        sheet.getRange(found.rowIndex, 36).setValue(saveBase64File(data.file_ktp_ibu, filePrefix + "_KTP_Ibu", folder));
        uploadedCount++;
      }
      if (data.file_ktp_wali && data.file_ktp_wali.base64) {
        sheet.getRange(found.rowIndex, 43).setValue(saveBase64File(data.file_ktp_wali, filePrefix + "_KTP_Wali", folder));
        uploadedCount++;
      }

      if (uploadedCount === 0) {
        return jsonResponse({ status: "error", message: "Tidak ada berkas baru yang dipilih untuk diunggah." });
      }
      sheet.getRange(found.rowIndex, 3).setValue("Menunggu Verifikasi Ulang");
      const updatedRow = sheet.getRange(found.rowIndex, 1, 1, HEADERS.length).getValues()[0];
      return jsonResponse({
        status: "success",
        message: "Berkas berhasil diunggah ulang untuk diverifikasi.",
        student: rowToApplicantObject(updatedRow, found.rowIndex)
      });
    }

    // 4. LIST DATA PENDAFTAR (ADMIN & STAF)
    if (action === "list") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid. Silakan login ulang." });
      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const items = [];
      for (let i = 1; i < values.length; i++) {
        if (!values[i][1]) continue;
        items.push(rowToApplicantObject(values[i], i + 1));
      }
      return jsonResponse({ status: "success", role: user.role, items: items.reverse() });
    }

    // 5. UPDATE PENDAFTAR & NOTIFIKASI (KHUSUS ADMIN)
    if (action === "update") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: Akun Staf hanya diizinkan melihat dan menarik data." });

      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const targetCode = String(data.regCode || "").trim();
      let targetRow = -1;
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][1]).trim() === targetCode) { targetRow = i + 1; break; }
      }
      if (targetRow === -1) return jsonResponse({ status: "error", message: "Data pendaftar tidak ditemukan." });

      const updates = data.updates || {};
      if (updates.selectionStatus !== undefined) sheet.getRange(targetRow, 3).setValue(updates.selectionStatus);
      if (updates.schedule !== undefined) sheet.getRange(targetRow, 4).setValue(updates.schedule);
      if (updates.nisn !== undefined) sheet.getRange(targetRow, 5).setValue(updates.nisn);
      if (updates.nik_siswa !== undefined) sheet.getRange(targetRow, 6).setValue(updates.nik_siswa);
      if (updates.nama_siswa !== undefined) sheet.getRange(targetRow, 7).setValue(updates.nama_siswa);
      if (updates.hp_siswa !== undefined) sheet.getRange(targetRow, 20).setValue(updates.hp_siswa);
      if (updates.nama_sekolah_asal !== undefined) sheet.getRange(targetRow, 45).setValue(updates.nama_sekolah_asal);
      if (updates.jurusan_satu !== undefined) sheet.getRange(targetRow, 48).setValue(updates.jurusan_satu);
      if (updates.jurusan_dua !== undefined) sheet.getRange(targetRow, 49).setValue(updates.jurusan_dua);
      const adminNoteVal = updates.catatan_admin !== undefined ? updates.catatan_admin : updates.catatanAdmin;
      if (adminNoteVal !== undefined) sheet.getRange(targetRow, 57).setValue(adminNoteVal);

      return jsonResponse({ status: "success", message: "Data dan notifikasi siswa berhasil diperbarui." });
    }

    // 5A. HAPUS DATA PENDAFTAR (KHUSUS ADMIN)
    if (action === "delete") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: Akun Staf tidak diizinkan menghapus data pendaftar." });

      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const targetCode = String(data.regCode || "").trim();
      const reqRow = Number(data.rowIndex || 0);
      let targetRow = -1;

      if (reqRow >= 2 && reqRow <= values.length && String(values[reqRow - 1][1] || "").trim() === targetCode) {
        targetRow = reqRow;
      } else if (targetCode) {
        for (let i = 1; i < values.length; i++) {
          if (String(values[i][1] || "").trim() === targetCode) {
            targetRow = i + 1;
            break;
          }
        }
      }
      if (targetRow === -1) return jsonResponse({ status: "error", message: "Data pendaftar tidak ditemukan." });
      sheet.deleteRow(targetRow);
      return jsonResponse({ status: "success", message: "Data pendaftar " + targetCode + " berhasil dihapus." });
    }

    // 5B. UPLOAD FOTO GALERI CMS KE GOOGLE DRIVE (KHUSUS ADMIN)
    if (action === "upload_cms_media") {
      const user = authenticateUser(data.username, data.password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      }
      if (user.role !== "admin") {
        return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat mengunggah media CMS." });
      }
      const fileObj = data.fileObj;
      if (!fileObj || !fileObj.base64 || !fileObj.name) {
        return jsonResponse({ status: "error", message: "File gambar tidak valid." });
      }
      const folder = getOrCreateFolder();
      const contentType = fileObj.type || "image/jpeg";
      const bytes = Utilities.base64Decode(fileObj.base64);
      const blob = Utilities.newBlob(bytes, contentType, "CMS_" + (data.majorCode || "MEDIA") + "_" + fileObj.name);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const directUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
      return jsonResponse({ status: "success", url: directUrl });
    }

    // 6. SIMPAN CMS WEBSITE (KHUSUS ADMIN)
    if (action === "save_cms") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: Akun Staf tidak diizinkan mengubah konten CMS." });

      const cmsSheet = getOrCreateCmsSheet();
      const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      const jsonStr = JSON.stringify(data.cmsData || {});
      if (jsonStr.length > 49000) {
        return jsonResponse({ status: "error", message: "Ukuran data CMS terlalu besar untuk 1 sel Google Sheets (maks. 49.000 karakter). Gunakan fitur upload foto agar tersimpan sebagai link Google Drive." });
      }
      const rows = cmsSheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === "site_config") { foundRow = i + 1; break; }
      }
      if (foundRow === -1) cmsSheet.appendRow(["site_config", now, user.username, jsonStr]);
      else {
        cmsSheet.getRange(foundRow, 2).setValue(now);
        cmsSheet.getRange(foundRow, 3).setValue(user.username);
        cmsSheet.getRange(foundRow, 4).setValue(jsonStr);
      }
      return jsonResponse({ status: "success", updatedAt: now, message: "Konten CMS berhasil dipublikasikan." });
    }

    // 7. LIST DATA SISWA AKTIF (ADMIN & STAF)
    if (action === "list_active_students") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      const sheet = getOrCreateActiveStudentsSheet();
      const rows = sheet.getDataRange().getValues();
      const items = [];
      for (let i = 1; i < rows.length; i++) {
        if (!rows[i][0]) continue;
        items.push({
          id: String(rows[i][0]),
          waktu_input: String(rows[i][1] || ""),
          nisn: String(rows[i][2] || ""),
          nama: String(rows[i][3] || ""),
          jurusan: String(rows[i][4] || ""),
          kelas: String(rows[i][5] || ""),
          status: String(rows[i][6] || "Aktif")
        });
      }
      return jsonResponse({ status: "success", items: items.reverse(), counts: computeActiveStudentCounts() });
    }

    // 8. TAMBAH DATA SISWA AKTIF (KHUSUS ADMIN)
    if (action === "add_active_student") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat menambah data siswa." });

      const s = data.student || {};
      if (!s.nama || !s.jurusan) return jsonResponse({ status: "error", message: "Nama dan jurusan wajib diisi." });

      const sheet = getOrCreateActiveStudentsSheet();
      const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      const id = "STD-" + Date.now();
      sheet.appendRow([id, now, s.nisn || "-", s.nama, s.jurusan, s.kelas || "X", s.status || "Aktif"]);

      return jsonResponse({
        status: "success",
        message: "Siswa berhasil ditambahkan.",
        student: { id, waktu_input: now, nisn: s.nisn || "-", nama: s.nama, jurusan: s.jurusan, kelas: s.kelas || "X", status: s.status || "Aktif" },
        counts: computeActiveStudentCounts()
      });
    }

    // 9. HAPUS DATA SISWA AKTIF (KHUSUS ADMIN)
    if (action === "delete_active_student") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak." });

      const sheet = getOrCreateActiveStudentsSheet();
      const rows = sheet.getDataRange().getValues();
      const targetId = String(data.id || "").trim();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === targetId) {
          sheet.deleteRow(i + 1);
          return jsonResponse({ status: "success", message: "Data siswa dihapus.", counts: computeActiveStudentCounts() });
        }
      }
      return jsonResponse({ status: "error", message: "Data siswa tidak ditemukan." });
    }

    // 9B. LIST USER CMS & SPMB (KHUSUS ADMIN)
    if (action === "list_users") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak." });

      const usersSheet = getOrCreateUsersSheet();
      const rows = usersSheet.getDataRange().getValues();
      const users = [];
      for (let i = 1; i < rows.length; i++) {
        if (!rows[i][0]) continue;
        users.push({
          username: String(rows[i][0]).trim(),
          name: String(rows[i][2] || rows[i][0]).trim(),
          role: String(rows[i][3] || "staf").trim().toLowerCase()
        });
      }
      return jsonResponse({ status: "success", users: users });
    }

    // 9C. TAMBAH USER BARU KE TAB USERS (KHUSUS ADMIN)
    if (action === "add_user") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang bisa menambah user." });

      const newUsername = String(data.newUsername || "").trim();
      const newPassword = String(data.newPassword || "").trim();
      const newName = String(data.newName || newUsername).trim();
      const newRole = String(data.newRole || "staf").trim().toLowerCase();

      if (!newUsername || !newPassword) {
        return jsonResponse({ status: "error", message: "Username dan password wajib diisi." });
      }
      if (newPassword.length < 6) {
        return jsonResponse({ status: "error", message: "Password minimal 6 karakter." });
      }
      if (newRole !== "admin" && newRole !== "staf") {
        return jsonResponse({ status: "error", message: "Level akses tidak valid." });
      }

      const usersSheet = getOrCreateUsersSheet();
      const rows = usersSheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim().toLowerCase() === newUsername.toLowerCase()) {
          return jsonResponse({ status: "error", message: "Username '" + newUsername + "' sudah terdaftar." });
        }
      }

      usersSheet.appendRow([newUsername, newPassword, newName, newRole]);
      return jsonResponse({ status: "success", message: "User " + newUsername + " berhasil ditambahkan ke Google Sheets." });
    }

    // 9D. HAPUS USER DARI TAB USERS (KHUSUS ADMIN)
    if (action === "delete_user") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak." });

      const targetUsername = String(data.targetUsername || "").trim();
      if (!targetUsername) return jsonResponse({ status: "error", message: "Username target kosong." });
      if (targetUsername.toLowerCase() === user.username.toLowerCase()) {
        return jsonResponse({ status: "error", message: "Tidak dapat menghapus akun yang sedang aktif digunakan." });
      }

      const usersSheet = getOrCreateUsersSheet();
      const rows = usersSheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim().toLowerCase() === targetUsername.toLowerCase()) {
          usersSheet.deleteRow(i + 1);
          return jsonResponse({ status: "success", message: "User " + targetUsername + " berhasil dihapus." });
        }
      }
      return jsonResponse({ status: "error", message: "User tidak ditemukan." });
    }

    // 9E. LIST DATA ALUMNI (ADMIN & STAF)
    if (action === "list_alumni") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      return jsonResponse({ status: "success", items: listAlumniItems() });
    }

    // 9F. TAMBAH DATA ALUMNI KE TAB DATA ALUMNI (KHUSUS ADMIN)
    if (action === "add_alumni") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat menambah data alumni." });

      const a = data.alumni || {};
      const name = String(a.name || "").trim();
      const year = String(a.year || "").trim();
      const major = String(a.major || "").trim();
      const role = String(a.role || "").trim();
      const quote = String(a.quote || "").trim();
      const photo = String(a.photo || "").trim();
      if (!name || !year || !role || !quote) {
        return jsonResponse({ status: "error", message: "Nama, Tahun Lulus, Pekerjaan, dan Kutipan Testimoni wajib diisi." });
      }

      const sheet = getOrCreateAlumniSheet();
      const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      const id = "ALU-" + Date.now();
      sheet.appendRow([id, now, name, year, major, role, quote, photo]);
      return jsonResponse({
        status: "success",
        message: "Data alumni berhasil ditambahkan ke Google Sheets.",
        item: { id: id, waktu_input: now, name: name, year: year, major: major, role: role, quote: quote, photo: photo },
        items: listAlumniItems()
      });
    }

    // 9G. UPDATE DATA ALUMNI DI TAB DATA ALUMNI (KHUSUS ADMIN)
    if (action === "update_alumni") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat mengubah data alumni." });

      const a = data.alumni || {};
      const targetId = String(a.id || data.id || "").trim();
      const name = String(a.name || "").trim();
      const year = String(a.year || "").trim();
      const major = String(a.major || "").trim();
      const role = String(a.role || "").trim();
      const quote = String(a.quote || "").trim();
      const photo = String(a.photo || "").trim();
      if (!targetId) return jsonResponse({ status: "error", message: "ID alumni tidak ditemukan." });
      if (!name || !year || !role || !quote) {
        return jsonResponse({ status: "error", message: "Nama, Tahun Lulus, Pekerjaan, dan Kutipan Testimoni wajib diisi." });
      }

      const sheet = getOrCreateAlumniSheet();
      const rows = sheet.getDataRange().getValues();
      const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === targetId) {
          sheet.getRange(i + 1, 2, 1, 7).setValues([[now, name, year, major, role, quote, photo]]);
          return jsonResponse({
            status: "success",
            message: "Data alumni berhasil diperbarui di Google Sheets.",
            item: { id: targetId, waktu_input: now, name: name, year: year, major: major, role: role, quote: quote, photo: photo },
            items: listAlumniItems()
          });
        }
      }
      return jsonResponse({ status: "error", message: "Data alumni tidak ditemukan." });
    }

    // 9H. HAPUS DATA ALUMNI DARI TAB DATA ALUMNI (KHUSUS ADMIN)
    if (action === "delete_alumni") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat menghapus data alumni." });

      const targetId = String(data.id || "").trim();
      const sheet = getOrCreateAlumniSheet();
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === targetId) {
          sheet.deleteRow(i + 1);
          return jsonResponse({
            status: "success",
            message: "Data alumni berhasil dihapus dari Google Sheets.",
            items: listAlumniItems()
          });
        }
      }
      return jsonResponse({ status: "error", message: "Data alumni tidak ditemukan." });
    }

    // 10. PENDAFTARAN SISWA BARU (HANYA JIKA action === "register" DAN DATA WAJIB TERISI)
    if (action !== "register") {
      return jsonResponse({ status: "error", message: "Action tidak dikenali: " + action });
    }
    if (!String(data.nisn || "").trim() || !String(data.nama_siswa || "").trim()) {
      return jsonResponse({ status: "error", message: "Data pendaftaran tidak lengkap (NISN dan Nama wajib diisi)." });
    }
    const sheet = getOrCreateSheet();
    const folder = getOrCreateFolder();
    const nextNumber = Math.max(sheet.getLastRow(), 1);
    const padded = String(nextNumber).padStart(4, "0");
    const regCode = "MEK-2025-" + padded;
    const status = "Menunggu Verifikasi & Uji Diagnostik";
    const schedule = "18 Juli 2025 (08:30 WIB)";
    const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

    const filePrefix = (data.nisn || "siswa") + "_" + regCode;
    const linkKtpAyah = saveBase64File(data.file_ktp_ayah, filePrefix + "_KTP_Ayah", folder);
    const linkKtpIbu = saveBase64File(data.file_ktp_ibu, filePrefix + "_KTP_Ibu", folder);
    const linkKtpWali = saveBase64File(data.file_ktp_wali, filePrefix + "_KTP_Wali", folder);
    const linkPasFoto = saveBase64File(data.file_pas_foto, filePrefix + "_Foto_3x4", folder);

    const row = [
      now, regCode, status, schedule,
      data.nisn || "", data.nik_siswa || "", data.nama_siswa || "", data.gender || "",
      data.tempat_lahir || "", data.tanggal_lahir || "", data.family_status || "",
      data.anak_ke || "", data.jumlah_saudara || "", data.tinggi_badan || "",
      data.hobi || "", data.cita_cita || "", data.pernah_paud || "", data.nama_paud || "",
      data.email_siswa || "", data.hp_siswa || "", data.nomor_kip || "", data.alamat_kk || "",
      data.nama_ayah || "", data.pendidikan_ayah || "", data.pekerjaan_ayah || "",
      data.penghasilan_ayah || "", data.hp_ayah || "", data.nik_ayah || "", linkKtpAyah,
      data.nama_ibu || "", data.pendidikan_ibu || "", data.pekerjaan_ibu || "",
      data.penghasilan_ibu || "", data.hp_ibu || "", data.nik_ibu || "", linkKtpIbu,
      data.nama_wali || "", data.pendidikan_wali || "", data.pekerjaan_wali || "",
      data.penghasilan_wali || "", data.hp_wali || "", data.nik_wali || "", linkKtpWali,
      data.npsn_asal || "", data.nama_sekolah_asal || "", data.school_status || "",
      data.tahun_lulus || "", data.jurusan_satu || "", data.jurusan_dua || "",
      data.mondok || "", data.nama_pondok || "", data.nama_kyai || "",
      data.hp_kyai || "", data.alamat_pondok || "", linkPasFoto,
      data.password_siswa || "", ""
    ];

    sheet.appendRow(row);
    return jsonResponse({
      status: "success",
      regCode: regCode,
      studentName: data.nama_siswa || "Calon Siswa",
      nisn: data.nisn || "-",
      majorOne: data.jurusan_satu || "-",
      selectionStatus: status,
      schedule: schedule
    });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message || "Terjadi kesalahan saat memproses data." });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "";

    if (action === "get_cms") {
      const cmsSheet = getOrCreateCmsSheet();
      const rows = cmsSheet.getDataRange().getValues();
      let cmsData = null;
      let updatedAt = "";
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === "site_config") {
          updatedAt = String(rows[i][1] || "");
          cmsData = JSON.parse(rows[i][3] || "{}");
          break;
        }
      }
      const studentCounts = computeActiveStudentCounts();
      const alumniItems = listAlumniItems();
      return jsonResponse({
        status: "success",
        updatedAt: updatedAt,
        cmsData: cmsData,
        studentCounts: studentCounts,
        alumni: alumniItems
      });
    }

    if (action === "get_alumni") {
      return jsonResponse({ status: "success", items: listAlumniItems() });
    }

    if (action !== "check") {
      return jsonResponse({ status: "ok", message: "API Website, CMS, Portal Siswa & Data Siswa Aktif SMK MEKANIKA aktif." });
    }

    const query = (e.parameter.q || "").trim().toLowerCase();
    if (!query) return jsonResponse({ status: "error", message: "Parameter pencarian kosong." });

    const sheet = getOrCreateSheet();
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const regCode = String(row[1] || "").trim().toLowerCase();
      const nisn = String(row[4] || "").trim().toLowerCase();
      if (regCode === query || nisn === query) {
        return jsonResponse({
          status: "found",
          regCode: row[1],
          selectionStatus: row[2],
          schedule: row[3],
          nisn: row[4],
          studentName: row[6],
          majorOne: row[47]
        });
      }
    }
    return jsonResponse({ status: "not_found" });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message });
  }
}
