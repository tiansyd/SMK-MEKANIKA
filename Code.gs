/**
 * Google Apps Script - Backend Terpadu Website, CMS, SPMB & Portal Siswa SMK MEKANIKA 2025/2026
 * Database: Google Sheets (Tab "Data Pendaftar", "Users", "CMS_Content")
 * Penyimpanan Berkas (KTP & Pas Foto): Google Drive
 */

const SHEET_NAME = "Data Pendaftar";
const USERS_SHEET_NAME = "Users";
const CMS_SHEET_NAME = "CMS_Content";
const DRIVE_FOLDER_NAME = "Berkas SPMB SMK MEKANIKA 2025";

const HEADERS = [
  "Waktu Daftar",
  "Kode Registrasi",
  "Status Seleksi",
  "Jadwal Tes",
  "NISN",
  "NIK Siswa",
  "Nama Lengkap",
  "Jenis Kelamin",
  "Tempat Lahir",
  "Tanggal Lahir",
  "Status Keluarga",
  "Anak Ke",
  "Jumlah Saudara",
  "Tinggi Badan (cm)",
  "Hobi",
  "Cita-Cita",
  "Pernah PAUD/TK",
  "Nama PAUD/TK",
  "Email Siswa",
  "No HP/WA Siswa",
  "Nomor KIP",
  "Alamat KK",
  "Nama Ayah",
  "Pendidikan Ayah",
  "Pekerjaan Ayah",
  "Penghasilan Ayah",
  "No HP Ayah",
  "NIK Ayah",
  "Link KTP Ayah",
  "Nama Ibu",
  "Pendidikan Ibu",
  "Pekerjaan Ibu",
  "Penghasilan Ibu",
  "No HP Ibu",
  "NIK Ibu",
  "Link KTP Ibu",
  "Nama Wali",
  "Pendidikan Wali",
  "Pekerjaan Wali",
  "Penghasilan Wali",
  "No HP Wali",
  "NIK Wali",
  "Link KTP Wali",
  "NPSN Asal",
  "Nama Sekolah Asal",
  "Status Sekolah",
  "Tahun Lulus",
  "Jurusan Pilihan 1",
  "Jurusan Pilihan 2",
  "Mondok Pesantren",
  "Nama Pondok",
  "Nama Kyai",
  "No HP Kyai",
  "Alamat Pondok",
  "Link Pas Foto 3x4",
  "Password Siswa",
  "Catatan Admin",
  "Link Kartu Keluarga (KK)",
  "Link Akta Kelahiran"
];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // Pastikan kolom Password Siswa (56) & Catatan Admin (57) tersedia jika sheet sudah ada sebelumnya
    sheet.getRange(1, 56).setValue("Password Siswa").setFontWeight("bold").setBackground("#e2e7ff");
    sheet.getRange(1, 57).setValue("Catatan Admin").setFontWeight("bold").setBackground("#e2e7ff");
    sheet.getRange(1, 58).setValue("Link Kartu Keluarga (KK)").setFontWeight("bold").setBackground("#e2e7ff");
    sheet.getRange(1, 59).setValue("Link Akta Kelahiran").setFontWeight("bold").setBackground("#e2e7ff");
  }
  return sheet;
}

function getOrCreateUsersSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
  }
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
  if (!sheet) {
    sheet = ss.insertSheet(CMS_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Key", "UpdatedAt", "UpdatedBy", "JsonData"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#e2e7ff");
    sheet.setFrozenRows(1);
  }
  return sheet;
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
      if (storedPwd === pwdClean) {
        return { rowIndex: i + 1, row: row };
      }
      return { error: "Password salah." };
    }
  }
  return { error: "NISN atau Kode Registrasi tidak ditemukan." };
}

function getOrCreateFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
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
    catatan_admin: String(row[56] || ""),
    link_kk: String(row[57] || ""),
    link_akte: String(row[58] || ""),
    link_akta: String(row[58] || "")
  };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = e.postData ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = data.action || "register";

    // 1. LOGIN ADMIN / STAF
    if (action === "login") {
      const user = authenticateUser(data.username, data.password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Username atau password salah." });
      }
      return jsonResponse({ status: "success", user: user });
    }

    // 2. LOGIN SISWA (MELIHAT BERKAS, STATUS & NOTIFIKASI ADMIN)
    if (action === "student_login") {
      const sheet = getOrCreateSheet();
      const found = findStudentRow(sheet, data.identifier, data.password);
      if (found.error) {
        return jsonResponse({ status: "error", message: found.error });
      }
      return jsonResponse({
        status: "success",
        student: rowToApplicantObject(found.row, found.rowIndex)
      });
    }

    // 3. UPLOAD ULANG BERKAS OLEH SISWA YANG SUDAH LOGIN
    if (action === "student_reupload") {
      const sheet = getOrCreateSheet();
      const found = findStudentRow(sheet, data.identifier, data.password);
      if (found.error) {
        return jsonResponse({ status: "error", message: found.error });
      }
      const folder = getOrCreateFolder();
      const regCode = String(found.row[1] || "");
      const nisn = String(found.row[4] || "siswa");
      const filePrefix = nisn + "_" + regCode + "_REUPLOAD";
      const fileType = data.fileType || "";
      const fileObj = data.fileObj;

      if (!fileObj || !fileObj.base64) {
        return jsonResponse({ status: "error", message: "Berkas tidak valid." });
      }

      const newUrl = saveBase64File(fileObj, filePrefix + "_" + fileType, folder);
      if (fileType === "pas_foto") sheet.getRange(found.rowIndex, 55).setValue(newUrl);
      else if (fileType === "ktp_ayah") sheet.getRange(found.rowIndex, 29).setValue(newUrl);
      else if (fileType === "ktp_ibu") sheet.getRange(found.rowIndex, 36).setValue(newUrl);
      else if (fileType === "ktp_wali") sheet.getRange(found.rowIndex, 43).setValue(newUrl);
      else if (fileType === "kk") sheet.getRange(found.rowIndex, 58).setValue(newUrl);
      else if (fileType === "akte" || fileType === "akta") sheet.getRange(found.rowIndex, 59).setValue(newUrl);
      else return jsonResponse({ status: "error", message: "Jenis berkas tidak dikenali." });

      // Update status menjadi Menunggu Verifikasi Ulang
      sheet.getRange(found.rowIndex, 3).setValue("Menunggu Verifikasi Ulang");
      const updatedRow = sheet.getRange(found.rowIndex, 1, 1, HEADERS.length).getValues()[0];

      return jsonResponse({
        status: "success",
        message: "Berkas berhasil diperbarui dan dikirim ulang untuk diverifikasi.",
        student: rowToApplicantObject(updatedRow, found.rowIndex)
      });
    }

    // 4. LIST DATA PENDAFTAR (ADMIN & STAF)
    if (action === "list") {
      const user = authenticateUser(data.username, data.password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Sesi tidak valid. Silakan login ulang." });
      }
      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const items = [];
      for (let i = 1; i < values.length; i++) {
        if (!values[i][1]) continue;
        items.push(rowToApplicantObject(values[i], i + 1));
      }
      return jsonResponse({ status: "success", role: user.role, items: items.reverse() });
    }

    // 5. UPDATE, VERIFIKASI & KIRIM NOTIFIKASI ADMIN KE SISWA (KHUSUS ADMIN)
    if (action === "update") {
      const user = authenticateUser(data.username, data.password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      }
      if (user.role !== "admin") {
        return jsonResponse({ status: "error", message: "Akses ditolak: Akun Staf hanya diizinkan melihat dan menarik data." });
      }

      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const targetCode = String(data.regCode || "").trim();
      let targetRow = -1;
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][1]).trim() === targetCode) {
          targetRow = i + 1;
          break;
        }
      }
      if (targetRow === -1) {
        return jsonResponse({ status: "error", message: "Data pendaftar tidak ditemukan." });
      }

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
      if (updates.catatan_admin !== undefined) sheet.getRange(targetRow, 57).setValue(updates.catatan_admin);

      return jsonResponse({ status: "success", message: "Data dan notifikasi siswa berhasil diperbarui." });
    }

    // 6. SIMPAN & PUBLIKASIKAN KONTEN CMS WEBSITE (KHUSUS ADMIN)
    if (action === "save_cms") {
      const user = authenticateUser(data.username, data.password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      }
      if (user.role !== "admin") {
        return jsonResponse({ status: "error", message: "Akses ditolak: Akun Staf tidak diizinkan mengubah konten CMS." });
      }

      const cmsSheet = getOrCreateCmsSheet();
      const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      const jsonStr = JSON.stringify(data.cmsData || {});
      const rows = cmsSheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === "site_config") {
          foundRow = i + 1;
          break;
        }
      }
      if (foundRow === -1) {
        cmsSheet.appendRow(["site_config", now, user.username, jsonStr]);
      } else {
        cmsSheet.getRange(foundRow, 2).setValue(now);
        cmsSheet.getRange(foundRow, 3).setValue(user.username);
        cmsSheet.getRange(foundRow, 4).setValue(jsonStr);
      }

      return jsonResponse({ status: "success", updatedAt: now, message: "Konten CMS berhasil dipublikasikan." });
    }

    // 6B. HAPUS DATA PENDAFTAR (KHUSUS ADMIN)
    if (action === "delete") {
      const user = authenticateUser(data.username, data.password);
      if (!user) return jsonResponse({ status: "error", message: "Sesi tidak valid." });
      if (user.role !== "admin") return jsonResponse({ status: "error", message: "Akses ditolak: hanya Admin yang dapat menghapus data." });
      const sheet = getOrCreateSheet();
      const values = sheet.getDataRange().getValues();
      const targetCode = String(data.regCode || "").trim();
      const targetRowIdx = Number(data.rowIndex || 0);

      if (targetRowIdx >= 2 && targetRowIdx <= values.length) {
        if (!targetCode || String(values[targetRowIdx - 1][1]).trim() === targetCode) {
          sheet.deleteRow(targetRowIdx);
          return jsonResponse({ status: "success", message: "Data " + (targetCode || ("baris " + targetRowIdx)) + " berhasil dihapus." });
        }
      }
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][1]).trim() === targetCode) {
          sheet.deleteRow(i + 1);
          return jsonResponse({ status: "success", message: "Data " + targetCode + " berhasil dihapus." });
        }
      }
      return jsonResponse({ status: "error", message: "Data tidak ditemukan." });
    }

    // 7. PENDAFTARAN SISWA BARU (PUBLIK) - Hanya jalan jika action === "register" & data wajib terisi
    if (action !== "register") {
      return jsonResponse({ status: "error", message: "Aksi tidak dikenali: " + action });
    }
    if (!String(data.nisn || "").trim() || !String(data.nama_siswa || "").trim()) {
      return jsonResponse({ status: "error", message: "Pendaftaran ditolak: NISN dan Nama Lengkap wajib diisi." });
    }

    const sheet = getOrCreateSheet();
    const folder = getOrCreateFolder();

    const existingRows = sheet.getDataRange().getValues();
    let maxSeq = 0;
    for (let i = 1; i < existingRows.length; i++) {
      const codeStr = String(existingRows[i][1] || "");
      const m = codeStr.match(/(\d+)$/);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > maxSeq) maxSeq = n;
      }
    }
    const nowDate = new Date();
    const currentYear = Utilities.formatDate(nowDate, "Asia/Jakarta", "yyyy");
    const nextNumber = Math.max(maxSeq + 1, sheet.getLastRow(), 1);
    const padded = String(nextNumber).padStart(4, "0");
    const regCode = "MEK-" + currentYear + "-" + padded;
    const status = "Menunggu Verifikasi & Uji Diagnostik";

    const bulanIndo = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
    const testDate = new Date(nowDate.getTime() + 3 * 24 * 60 * 60 * 1000);
    const dayNum = Number(Utilities.formatDate(testDate, "Asia/Jakarta", "u"));
    if (dayNum === 7) {
      testDate.setTime(testDate.getTime() + 24 * 60 * 60 * 1000);
    }
    const testDay = Number(Utilities.formatDate(testDate, "Asia/Jakarta", "d"));
    const testMonthIdx = Number(Utilities.formatDate(testDate, "Asia/Jakarta", "M")) - 1;
    const testYear = Utilities.formatDate(testDate, "Asia/Jakarta", "yyyy");
    const schedule = testDay + " " + bulanIndo[testMonthIdx] + " " + testYear + " (08:30 WIB)";
    const now = Utilities.formatDate(nowDate, "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

    const filePrefix = (data.nisn || "siswa") + "_" + regCode;
    const linkKtpAyah = saveBase64File(data.file_ktp_ayah, filePrefix + "_KTP_Ayah", folder);
    const linkKtpIbu = saveBase64File(data.file_ktp_ibu, filePrefix + "_KTP_Ibu", folder);
    const linkKtpWali = saveBase64File(data.file_ktp_wali, filePrefix + "_KTP_Wali", folder);
    const linkPasFoto = saveBase64File(data.file_pas_foto, filePrefix + "_Foto_3x4", folder);
    const linkKK = saveBase64File(data.file_kk, filePrefix + "_Kartu_Keluarga", folder);
    const linkAkte = saveBase64File(data.file_akta || data.file_akte, filePrefix + "_Akta_Kelahiran", folder);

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
      data.password_siswa || "", "", linkKK, linkAkte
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
    return jsonResponse({
      status: "error",
      message: err.message || "Terjadi kesalahan saat memproses data."
    });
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
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === "site_config") {
          return jsonResponse({
            status: "success",
            updatedAt: String(rows[i][1] || ""),
            cmsData: JSON.parse(rows[i][3] || "{}")
          });
        }
      }
      return jsonResponse({ status: "empty", cmsData: null });
    }

    if (action !== "check") {
      return jsonResponse({ status: "ok", message: "API Website, CMS, Portal Siswa & SPMB SMK MEKANIKA aktif." });
    }

    const query = (e.parameter.q || "").trim().toLowerCase();
    if (!query) {
      return jsonResponse({ status: "error", message: "Parameter pencarian kosong." });
    }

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
