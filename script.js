// ============================================================
//  SISTEM ARSIP DIGITAL - Google Apps Script Backend
//  File: code.gs
//  Versi: 2.0 – Auto Setup (Tidak perlu isi ID manual)
//
//  CARA PAKAI:
//  1. Paste kode ini ke Apps Script Editor
//  2. Pilih fungsi "initSetup" lalu klik ▶ Run
//  3. Izinkan semua permission yang diminta
//  4. Cek log → salin URL Spreadsheet untuk referensi
//  5. Deploy sebagai Web App
//  6. Login: username=admin | password=admin123
// ============================================================

// ─── KONSTANTA NAMA ──────────────────────────────────────────
const APP_NAME         = "Sistem Arsip Digital";
const SHEET_USERS      = "Users";
const SHEET_ARSIP      = "ArsipMasuk";
const SHEET_KATEGORI   = "KategoriArsip";
const SHEET_RIWAYAT    = "RiwayatDibagikan";
const SHEET_LOG        = "LogAkses";
const FOLDER_NAME      = "Arsip Digital – Files";
const SPREADSHEET_NAME = "Arsip Digital – Database";

// ─── BATAS UPLOAD ────────────────────────────────────────────
const MAX_FILE_SIZE = 5 * 1024 * 1024; // 5 MB
const ALLOWED_MIMES = [
  "application/pdf",
  "image/jpeg",
  "image/png",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
];

// ─── HEADER KOLOM TIAP SHEET ─────────────────────────────────
const HEADERS = {
  "Users": ["id", "nama", "username", "password", "role", "divisi", "created_at"],
  "ArsipMasuk": ["id", "nama_dokumen", "kategori", "divisi",
          "created_by", "file_url", "file_name", "timestamp"],
  "KategoriArsip": ["id", "nama_kategori", "deskripsi", "created_at"],
  "RiwayatDibagikan": ["id", "arsip_id", "nama_dokumen", "dibagikan_oleh", "dibagikan_ke", "catatan", "timestamp"],
  "LogAkses": ["id", "username", "aksi", "keterangan", "timestamp"],
};

// ─── KUNCI SCRIPT PROPERTIES ─────────────────────────────────
// ID Spreadsheet & Folder disimpan di Script Properties agar
// tidak perlu hardcode → otomatis saat initSetup() dijalankan.
const PROP_SS_ID     = "SPREADSHEET_ID";
const PROP_FOLDER_ID = "DRIVE_FOLDER_ID";


// ════════════════════════════════════════════════════════════
//  ENTRY POINT
// ════════════════════════════════════════════════════════════

/**
 * doGet – Serve index.html sebagai halaman Web App.
 */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("index")
    .setTitle(APP_NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ════════════════════════════════════════════════════════════
//  HELPER: SCRIPT PROPERTIES
// ════════════════════════════════════════════════════════════

function getProp(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

function setProp(key, value) {
  PropertiesService.getScriptProperties().setProperty(key, value);
}


// ════════════════════════════════════════════════════════════
//  HELPER: SPREADSHEET & DRIVE (auto-create jika belum ada)
// ════════════════════════════════════════════════════════════

/**
 * getSpreadsheet – Buka spreadsheet yang tersimpan.
 * Jika belum ada, buat otomatis lalu simpan ID-nya.
 */
function getSpreadsheet() {
  var ssId = getProp(PROP_SS_ID);

  if (!ssId) {
    Logger.log("Spreadsheet belum ada. Membuat baru...");
    var ss = SpreadsheetApp.create(SPREADSHEET_NAME);
    ssId   = ss.getId();
    setProp(PROP_SS_ID, ssId);
    Logger.log("Spreadsheet dibuat: " + ss.getUrl());
    return ss;
  }

  try {
    return SpreadsheetApp.openById(ssId);
  } catch (e) {
    Logger.log("Spreadsheet ID tidak valid, membuat ulang...");
    var ss2 = SpreadsheetApp.create(SPREADSHEET_NAME);
    setProp(PROP_SS_ID, ss2.getId());
    return ss2;
  }
}

/**
 * getDriveFolder – Buka folder Drive untuk menyimpan file arsip.
 * Jika belum ada, buat otomatis.
 */
function getDriveFolder() {
  var folderId = getProp(PROP_FOLDER_ID);

  if (!folderId) {
    Logger.log("Folder Drive belum ada. Membuat baru...");
    var folder = DriveApp.createFolder(FOLDER_NAME);
    folderId   = folder.getId();
    setProp(PROP_FOLDER_ID, folderId);
    Logger.log("Folder dibuat: " + folder.getUrl());
    return folder;
  }

  try {
    return DriveApp.getFolderById(folderId);
  } catch (e) {
    Logger.log("Folder Drive tidak ditemukan, membuat ulang...");
    var folder2 = DriveApp.createFolder(FOLDER_NAME);
    setProp(PROP_FOLDER_ID, folder2.getId());
    return folder2;
  }
}

/**
 * getOrCreateSheet – Ambil sheet berdasarkan nama.
 * Jika belum ada, buat sheet baru + tulis header kolom.
 */
function getOrCreateSheet(sheetName) {
  var ss    = getSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    var headers = HEADERS[sheetName];
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length)
           .setFontWeight("bold")
           .setBackground("#1e293b")
           .setFontColor("#ffffff")
           .setHorizontalAlignment("center");
      sheet.setFrozenRows(1);
    }
    Logger.log("Sheet '" + sheetName + "' berhasil dibuat.");
  }

  return sheet;
}

/**
 * sheetToObjects – Ubah data 2D array sheet menjadi array of objects.
 * Baris pertama = header (dijadikan key objek).
 */
function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];

  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) {
      obj[h] = row[i] !== undefined ? row[i] : "";
    });
    return obj;
  });
}

/**
 * generateId – Buat ID unik: PREFIX-TIMESTAMP-RANDOM
 */
function generateId(prefix) {
  var ts  = new Date().getTime().toString(36).toUpperCase();
  var rnd = Math.random().toString(36).substr(2, 5).toUpperCase();
  return prefix + "-" + ts + "-" + rnd;
}

/**
 * sanitize – Bersihkan string input dari karakter berbahaya.
 */
function sanitize(str) {
  if (typeof str !== "string") return "";
  return str.trim().replace(/[<>"'`]/g, "");
}


// ════════════════════════════════════════════════════════════
//  AUTHENTICATION
// ════════════════════════════════════════════════════════════

/**
 * loginUser – Validasi username & password dari sheet USERS.
 *
 * Dipanggil frontend via:
 *   google.script.run.withSuccessHandler(fn).loginUser(username, password)
 *
 * @param {string} username
 * @param {string} password
 * @returns {{ success: boolean, user?: Object, message?: string }}
 */
function loginUser(username, password) {
  try {
    var uname = sanitize(username);
    var upass = sanitize(password);

    if (!uname || !upass) {
      return { success: false, message: "Username dan password wajib diisi." };
    }

    var sheet = getOrCreateSheet(SHEET_USERS);
    var users = sheetToObjects(sheet);

    // Cari user yang cocok (case-sensitive)
    var found = null;
    for (var i = 0; i < users.length; i++) {
      if (String(users[i].username) === uname && String(users[i].password) === upass) {
        found = users[i];
        break;
      }
    }

    if (!found) {
      return { success: false, message: "Username atau password salah." };
    }

    // Kembalikan data user TANPA password
    addLogAkses(found.username, "LOGIN", "Login berhasil – role: " + found.role);
    return {
      success: true,
      user: {
        id    : String(found.id),
        nama  : String(found.nama),
        role  : String(found.role).toLowerCase(),
        divisi: String(found.divisi),
      },
    };
  } catch (e) {
    Logger.log("loginUser error: " + e);
    return { success: false, message: "Terjadi kesalahan server. Coba lagi." };
  }
}


// ════════════════════════════════════════════════════════════
//  MANAJEMEN USER
// ════════════════════════════════════════════════════════════

/**
 * getUsers – Ambil semua data pengguna (tanpa field password).
 * @returns {{ success: boolean, data?: Object[], message?: string }}
 */
function getUsers() {
  try {
    var sheet = getOrCreateSheet(SHEET_USERS);
    var users = sheetToObjects(sheet);

    var safe = users.map(function(u) {
      return {
        id        : String(u.id),
        nama      : String(u.nama),
        username  : String(u.username),
        role      : String(u.role),
        divisi    : String(u.divisi),
        created_at: String(u.created_at),
      };
    });

    return { success: true, data: safe };
  } catch (e) {
    Logger.log("getUsers error: " + e);
    return { success: false, message: "Gagal mengambil data pengguna." };
  }
}

/**
 * addUser – Tambah pengguna baru ke sheet USERS.
 * @param {{ nama, username, password, role, divisi }} data
 * @returns {{ success: boolean, message: string }}
 */
function addUser(data) {
  try {
    var nama     = sanitize(data.nama);
    var username = sanitize(data.username);
    var password = sanitize(data.password);
    var role     = sanitize(data.role).toLowerCase();
    var divisi   = sanitize(data.divisi);

    // Validasi
    if (!nama)               return { success: false, message: "Nama lengkap wajib diisi." };
    if (!username)           return { success: false, message: "Username wajib diisi." };
    if (!password)           return { success: false, message: "Password wajib diisi." };
    if (!role)               return { success: false, message: "Role wajib dipilih." };
    if (username.length < 3) return { success: false, message: "Username minimal 3 karakter." };
    if (password.length < 6) return { success: false, message: "Password minimal 6 karakter." };

    var validRoles = ["superadmin", "admin"];
    if (validRoles.indexOf(role) === -1) {
      return { success: false, message: "Role tidak valid." };
    }
    if (role === "admin" && !divisi) {
      return { success: false, message: "Divisi wajib dipilih untuk role Admin." };
    }

    var sheet = getOrCreateSheet(SHEET_USERS);
    var users = sheetToObjects(sheet);

    // Cek duplikat username
    for (var i = 0; i < users.length; i++) {
      if (String(users[i].username) === username) {
        return { success: false, message: "Username '" + username + "' sudah digunakan." };
      }
    }

    var id  = generateId("USR");
    var now = new Date().toISOString();
    sheet.appendRow([id, nama, username, password, role, divisi, now]);

    Logger.log("User baru: " + username + " (" + role + ")");
    return { success: true, message: "Pengguna '" + nama + "' berhasil ditambahkan." };

  } catch (e) {
    Logger.log("addUser error: " + e);
    return { success: false, message: "Gagal menambahkan pengguna: " + e.message };
  }
}

/**
 * updateUser – Edit data pengguna berdasarkan ID.
 * @param {{ id, nama, username, password, role, divisi }} data
 * @returns {{ success: boolean, message: string }}
 */
function updateUser(data) {
  try {
    var id       = sanitize(data.id);
    var nama     = sanitize(data.nama);
    var username = sanitize(data.username);
    var password = sanitize(data.password);
    var role     = sanitize(data.role).toLowerCase();
    var divisi   = sanitize(data.divisi);

    if (!id)       return { success: false, message: "ID pengguna tidak valid." };
    if (!nama)     return { success: false, message: "Nama lengkap wajib diisi." };
    if (!username) return { success: false, message: "Username wajib diisi." };
    if (!role)     return { success: false, message: "Role wajib dipilih." };

    var sheet    = getOrCreateSheet(SHEET_USERS);
    var allData  = sheet.getDataRange().getValues();
    var headers  = allData[0];
    var idCol    = headers.indexOf("id");
    var userCol  = headers.indexOf("username");

    // Cari baris target
    var targetRow = -1;
    for (var i = 1; i < allData.length; i++) {
      if (String(allData[i][idCol]) === id) {
        targetRow = i + 1; // 1-based
        break;
      }
    }
    if (targetRow === -1) return { success: false, message: "Pengguna tidak ditemukan." };

    // Cek duplikat username (kecuali user ini sendiri)
    for (var j = 1; j < allData.length; j++) {
      if (String(allData[j][userCol]) === username && String(allData[j][idCol]) !== id) {
        return { success: false, message: "Username '" + username + "' sudah digunakan pengguna lain." };
      }
    }

    // Kolom: 1=id, 2=nama, 3=username, 4=password, 5=role, 6=divisi, 7=created_at
    sheet.getRange(targetRow, 2).setValue(nama);
    sheet.getRange(targetRow, 3).setValue(username);
    if (password && password.length >= 6) {
      sheet.getRange(targetRow, 4).setValue(password);
    }
    sheet.getRange(targetRow, 5).setValue(role);
    sheet.getRange(targetRow, 6).setValue(role === "superadmin" ? "" : divisi);

    Logger.log("User diperbarui: " + username);
    return { success: true, message: "Data pengguna '" + nama + "' berhasil diperbarui." };

  } catch (e) {
    Logger.log("updateUser error: " + e);
    return { success: false, message: "Gagal memperbarui pengguna: " + e.message };
  }
}

/**
 * deleteUser – Hapus pengguna berdasarkan ID.
 * Tidak bisa menghapus Super Admin terakhir.
 * @param {string} userId
 * @returns {{ success: boolean, message: string }}
 */
function deleteUser(userId) {
  try {
    var id = sanitize(userId);
    if (!id) return { success: false, message: "ID pengguna tidak valid." };

    var sheet    = getOrCreateSheet(SHEET_USERS);
    var allData  = sheet.getDataRange().getValues();
    var headers  = allData[0];
    var idCol    = headers.indexOf("id");
    var roleCol  = headers.indexOf("role");

    // Cari user yang akan dihapus
    var targetRow  = -1;
    var targetRole = "";
    for (var i = 1; i < allData.length; i++) {
      if (String(allData[i][idCol]) === id) {
        targetRow  = i + 1;
        targetRole = String(allData[i][roleCol]).toLowerCase();
        break;
      }
    }
    if (targetRow === -1) return { success: false, message: "Pengguna tidak ditemukan." };

    // Proteksi: tidak boleh hapus superadmin terakhir
    if (targetRole === "superadmin") {
      var superCount = 0;
      for (var j = 1; j < allData.length; j++) {
        if (String(allData[j][roleCol]).toLowerCase() === "superadmin") superCount++;
      }
      if (superCount <= 1) {
        return { success: false, message: "Tidak dapat menghapus Super Admin terakhir!" };
      }
    }

    sheet.deleteRow(targetRow);
    Logger.log("User dihapus: ID=" + id);
    return { success: true, message: "Pengguna berhasil dihapus." };

  } catch (e) {
    Logger.log("deleteUser error: " + e);
    return { success: false, message: "Gagal menghapus pengguna: " + e.message };
  }
}


// ════════════════════════════════════════════════════════════
//  MANAJEMEN ARSIP
// ════════════════════════════════════════════════════════════

/**
 * uploadFile – Upload file ke Drive & simpan metadata ke sheet ARSIP.
 *
 * Parameter dari frontend:
 * {
 *   fileName    : string   – nama file asli
 *   mimeType    : string   – MIME type
 *   base64Data  : string   – konten file base64 (TANPA prefix data:...)
 *   namaDokumen : string
 *   kategori    : string
 *   divisi      : string
 *   createdBy   : string   – nama pengguna yang upload
 * }
 *
 * @param {Object} data
 * @returns {{ success: boolean, message: string, arsipId?: string }}
 */
function uploadFile(data) {
  try {
    var namaDokumen = sanitize(data.namaDokumen);
    var kategori    = sanitize(data.kategori);
    var divisi      = sanitize(data.divisi);
    var createdBy   = sanitize(data.createdBy);
    var mimeType    = sanitize(data.mimeType);
    var fileName    = sanitize(data.fileName).replace(/[\/\\:*?"<>|]/g, "_");

    // Validasi wajib
    if (!namaDokumen) return { success: false, message: "Nama dokumen wajib diisi." };
    if (!kategori)    return { success: false, message: "Kategori wajib diisi." };
    if (!divisi)      return { success: false, message: "Divisi wajib dipilih." };
    if (!createdBy)   return { success: false, message: "Info pengguna tidak valid." };
    if (!data.base64Data) return { success: false, message: "File tidak boleh kosong." };

    // Validasi MIME type
    if (ALLOWED_MIMES.indexOf(mimeType) === -1) {
      return { success: false, message: "Format tidak didukung. Gunakan PDF, JPG, PNG, atau DOCX." };
    }

    // Decode base64 & cek ukuran
    var decoded  = Utilities.base64Decode(data.base64Data);
    var fileSize = decoded.length;
    if (fileSize > MAX_FILE_SIZE) {
      var mb = (fileSize / 1024 / 1024).toFixed(2);
      return { success: false, message: "File terlalu besar (" + mb + " MB). Maks. 5 MB." };
    }

    // Buat nama file unik
    var now      = new Date();
    var tsStr    = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
    var safeName = namaDokumen.replace(/\s+/g, "_").replace(/[^a-zA-Z0-9_\-]/g, "");
    var storedName = tsStr + "_" + safeName + "_" + fileName;

    // Upload ke Google Drive
    var folder    = getDriveFolder();
    var blob      = Utilities.newBlob(decoded, mimeType, storedName);
    var driveFile = folder.createFile(blob);

    // Set akses: siapa pun dengan link bisa lihat
    driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var fileUrl = driveFile.getUrl();

    // Simpan metadata ke sheet ARSIP
    var arsipId = generateId("ARS");
    var sheet   = getOrCreateSheet(SHEET_ARSIP);

    sheet.appendRow([
      arsipId,
      namaDokumen,
      kategori,
      divisi,
      createdBy,
      fileUrl,
      storedName,
      now.toISOString(),
    ]);

    Logger.log("Arsip disimpan: " + arsipId + " | " + namaDokumen);
    return { success: true, message: "Arsip berhasil disimpan!", arsipId: arsipId };

  } catch (e) {
    Logger.log("uploadFile error: " + e);
    return { success: false, message: "Gagal upload: " + e.message };
  }
}

/**
 * getArsip – Ambil daftar arsip.
 * Admin hanya melihat arsip divisinya; superadmin melihat semua.
 *
 * @param {{ role: string, divisi: string }} userInfo
 * @returns {{ success: boolean, data?: Object[], message?: string }}
 */
function getArsip(userInfo) {
  try {
    var sheet = getOrCreateSheet(SHEET_ARSIP);
    var data  = sheetToObjects(sheet);

    // Filter divisi untuk role admin
    if (userInfo && String(userInfo.role).toLowerCase() === "admin" && userInfo.divisi) {
      data = data.filter(function(a) {
        return String(a.divisi) === String(userInfo.divisi);
      });
    }

    // Urutkan terbaru di atas
    data.sort(function(a, b) {
      return new Date(b.timestamp) - new Date(a.timestamp);
    });

    return { success: true, data: data };
  } catch (e) {
    Logger.log("getArsip error: " + e);
    return { success: false, message: "Gagal mengambil data arsip: " + e.message };
  }
}

/**
 * deleteArsip – Hapus record arsip dari sheet (file di Drive tetap).
 * @param {string} arsipId
 * @returns {{ success: boolean, message: string }}
 */
function deleteArsip(arsipId) {
  try {
    var id = sanitize(arsipId);
    if (!id) return { success: false, message: "ID arsip tidak valid." };

    var sheet   = getOrCreateSheet(SHEET_ARSIP);
    var allData = sheet.getDataRange().getValues();
    var headers = allData[0];
    var idCol   = headers.indexOf("id");

    var targetRow = -1;
    for (var i = 1; i < allData.length; i++) {
      if (String(allData[i][idCol]) === id) {
        targetRow = i + 1;
        break;
      }
    }

    if (targetRow === -1) return { success: false, message: "Arsip tidak ditemukan." };

    sheet.deleteRow(targetRow);
    return { success: true, message: "Arsip berhasil dihapus dari daftar." };

  } catch (e) {
    Logger.log("deleteArsip error: " + e);
    return { success: false, message: "Gagal menghapus arsip: " + e.message };
  }
}


// ════════════════════════════════════════════════════════════
//  SETUP AWAL ← JALANKAN FUNGSI INI SATU KALI
// ════════════════════════════════════════════════════════════

/**
 * initSetup – Setup otomatis lengkap.
 *
 * Yang dilakukan secara otomatis:
 *   ✅ Membuat Google Spreadsheet baru
 *   ✅ Membuat folder Google Drive baru
 *   ✅ Membuat sheet USERS & ARSIP dengan header
 *   ✅ Membuat akun Super Admin pertama
 *   ✅ Menyimpan semua ID ke Script Properties
 *
 * CARA MENJALANKAN:
 *   1. Buka Apps Script Editor (script.google.com)
 *   2. Di dropdown fungsi (toolbar atas), pilih "initSetup"
 *   3. Klik tombol ▶ Run
 *   4. Klik "Review Permissions" → pilih akun Google Anda → Allow
 *   5. Lihat log di bagian bawah untuk URL Spreadsheet & Folder
 */
function initSetup() {
  Logger.log("╔══════════════════════════════════════╗");
  Logger.log("║   SISTEM ARSIP DIGITAL – INIT SETUP  ║");
  Logger.log("╚══════════════════════════════════════╝");

  // ── 1. Spreadsheet ────────────────────────────────
  Logger.log("\n[1/5] Inisialisasi Spreadsheet...");
  var ss = getSpreadsheet();
  Logger.log("      ✅ Spreadsheet: " + ss.getUrl());

  // ── 2. Folder Drive ───────────────────────────────
  Logger.log("\n[2/5] Inisialisasi Folder Drive...");
  var folder = getDriveFolder();
  Logger.log("      ✅ Folder: " + folder.getUrl());

  // ── 3. Sheet USERS ────────────────────────────────
  Logger.log("\n[3/7] Membuat Sheet Users...");
  var sheetUsers = getOrCreateSheet(SHEET_USERS);
  Logger.log("      ✅ Sheet Users siap.");

  // ── 4. Sheet ARSIP ────────────────────────────────
  Logger.log("\n[4/7] Membuat Sheet ArsipMasuk...");
  var sheetArsip = getOrCreateSheet(SHEET_ARSIP);
  Logger.log("      ✅ Sheet ArsipMasuk siap.");

  // ── 5. Sheet KATEGORI ARSIP ───────────────────────
  Logger.log("\n[5/7] Membuat Sheet KategoriArsip...");
  var sheetKategori = getOrCreateSheet(SHEET_KATEGORI);
  Logger.log("      ✅ Sheet KategoriArsip siap.");

  // ── 6. Sheet RIWAYAT DIBAGIKAN ────────────────────
  Logger.log("\n[6/7] Membuat Sheet RiwayatDibagikan...");
  var sheetRiwayat = getOrCreateSheet(SHEET_RIWAYAT);
  Logger.log("      ✅ Sheet RiwayatDibagikan siap.");

  // ── 7. Sheet LOG AKSES ────────────────────────────
  Logger.log("\n[7/7] Membuat Sheet LogAkses...");
  var sheetLog = getOrCreateSheet(SHEET_LOG);
  Logger.log("      ✅ Sheet LogAkses siap.");

  // Hapus sheet default "Sheet1" / "Lembar1" jika ada
  var defaultSheet = ss.getSheetByName("Sheet1") || ss.getSheetByName("Lembar1");
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
    Logger.log("      🗑️  Sheet default dihapus.");
  }

  // ── Akun Super Admin ──────────────────────────────
  Logger.log("\nMembuat akun Super Admin pertama...");
  var users         = sheetToObjects(sheetUsers);
  var hasSuperAdmin = false;
  for (var i = 0; i < users.length; i++) {
    if (String(users[i].role).toLowerCase() === "superadmin") {
      hasSuperAdmin = true;
      break;
    }
  }

  if (!hasSuperAdmin) {
    var adminId = generateId("USR");
    var now     = new Date().toISOString();
    sheetUsers.appendRow([adminId, "Super Administrator", "admin", "admin123", "superadmin", "", now]);
    Logger.log("      ✅ Akun Super Admin dibuat!");
    Logger.log("         Username : admin");
    Logger.log("         Password : admin123");
    Logger.log("         ⚠️  GANTI PASSWORD SETELAH LOGIN PERTAMA!");
  } else {
    Logger.log("      ℹ️  Super Admin sudah ada, tidak perlu dibuat ulang.");
  }

  // ── Ringkasan ─────────────────────────────────────
  Logger.log("\n╔══════════════════════════════════════╗");
  Logger.log("║         ✅  SETUP SELESAI!            ║");
  Logger.log("╚══════════════════════════════════════╝");
  Logger.log("\n📊 Spreadsheet : " + ss.getUrl());
  Logger.log("📁 Folder Drive: " + folder.getUrl());
  Logger.log("\n👉 Langkah selanjutnya:");
  Logger.log("   1. Klik Deploy → New Deployment → Web App");
  Logger.log("   2. Execute as : Me");
  Logger.log("   3. Who has access : Anyone");
  Logger.log("   4. Klik Deploy → salin URL Web App");
  Logger.log("   5. Buka URL → Login: admin / admin123");
}

/**
 * getSetupInfo – Cek status konfigurasi yang tersimpan.
 * Jalankan kapan saja untuk melihat URL Spreadsheet & Folder.
 */
function getSetupInfo() {
  var ssId     = getProp(PROP_SS_ID)     || "(belum diset – jalankan initSetup)";
  var folderId = getProp(PROP_FOLDER_ID) || "(belum diset – jalankan initSetup)";

  Logger.log("=== Info Konfigurasi ===");
  Logger.log("Spreadsheet ID : " + ssId);
  Logger.log("Folder Drive ID: " + folderId);

  try {
    if (getProp(PROP_SS_ID)) {
      var ss = SpreadsheetApp.openById(getProp(PROP_SS_ID));
      Logger.log("Spreadsheet URL: " + ss.getUrl());
    }
  } catch(e) { Logger.log("Spreadsheet tidak bisa dibuka: " + e.message); }

  try {
    if (getProp(PROP_FOLDER_ID)) {
      var f = DriveApp.getFolderById(getProp(PROP_FOLDER_ID));
      Logger.log("Folder URL     : " + f.getUrl());
    }
  } catch(e) { Logger.log("Folder tidak bisa dibuka: " + e.message); }
}

/**
 * resetSetup – Hapus konfigurasi tersimpan (HATI-HATI!).
 * Gunakan hanya jika ingin setup ulang dari awal.
 * Setelah ini, jalankan initSetup() lagi.
 */
function resetSetup() {
  PropertiesService.getScriptProperties().deleteAllProperties();
  Logger.log("Semua konfigurasi dihapus. Jalankan initSetup() untuk setup ulang.");
}


// ════════════════════════════════════════════════════════════
//  REGISTRASI SUPER ADMIN (dari Frontend HTML)
// ════════════════════════════════════════════════════════════

/**
 * registerSuperAdmin – Daftarkan Super Admin pertama.
 * Hanya berhasil jika belum ada akun Super Admin di sistem.
 *
 * @param {{ nama, username, password }} data
 * @returns {{ success: boolean, message: string }}
 */
function registerSuperAdmin(data) {
  try {
    var nama     = sanitize(data.nama);
    var username = sanitize(data.username);
    var password = sanitize(data.password);

    if (!nama)               return { success: false, message: "Nama lengkap wajib diisi." };
    if (!username)           return { success: false, message: "Username wajib diisi." };
    if (!password)           return { success: false, message: "Password wajib diisi." };
    if (username.length < 3) return { success: false, message: "Username minimal 3 karakter." };
    if (password.length < 6) return { success: false, message: "Password minimal 6 karakter." };

    var sheet = getOrCreateSheet(SHEET_USERS);
    var users = sheetToObjects(sheet);

    // Cek apakah sudah ada Super Admin → tolak pendaftaran
    var hasSuperAdmin = false;
    for (var i = 0; i < users.length; i++) {
      if (String(users[i].role).toLowerCase() === "superadmin") {
        hasSuperAdmin = true;
        break;
      }
    }
    if (hasSuperAdmin) {
      return { success: false, message: "Super Admin sudah terdaftar. Silakan login atau hubungi administrator." };
    }

    // Cek duplikat username
    for (var j = 0; j < users.length; j++) {
      if (String(users[j].username) === username) {
        return { success: false, message: "Username '" + username + "' sudah digunakan." };
      }
    }

    var id  = generateId("USR");
    var now = new Date().toISOString();
    sheet.appendRow([id, nama, username, password, "superadmin", "", now]);

    // Catat di LogAkses
    addLogAkses(username, "REGISTER", "Pendaftaran Super Admin pertama");

    Logger.log("Super Admin didaftarkan: " + username);
    return { success: true, message: "Super Admin '" + nama + "' berhasil didaftarkan." };

  } catch (e) {
    Logger.log("registerSuperAdmin error: " + e);
    return { success: false, message: "Gagal mendaftarkan: " + e.message };
  }
}

/**
 * addLogAkses – Catat aktivitas ke sheet LogAkses.
 * Dipanggil secara internal.
 */
function addLogAkses(username, aksi, keterangan) {
  try {
    var sheet = getOrCreateSheet(SHEET_LOG);
    var id    = generateId("LOG");
    var now   = new Date().toISOString();
    sheet.appendRow([id, username || "-", aksi || "-", keterangan || "-", now]);
  } catch (e) {
    Logger.log("addLogAkses error: " + e);
  }
}

/**
 * getLogAkses – Ambil data log akses (hanya superadmin).
 * @returns {{ success: boolean, data?: Object[], message?: string }}
 */
function getLogAkses() {
  try {
    var sheet = getOrCreateSheet(SHEET_LOG);
    var data  = sheetToObjects(sheet);
    data.sort(function(a, b) { return new Date(b.timestamp) - new Date(a.timestamp); });
    return { success: true, data: data };
  } catch (e) {
    Logger.log("getLogAkses error: " + e);
    return { success: false, message: "Gagal memuat log akses." };
  }
}

/**
 * getKategoriArsip – Ambil daftar kategori arsip.
 * @returns {{ success: boolean, data?: Object[], message?: string }}
 */
function getKategoriArsip() {
  try {
    var sheet = getOrCreateSheet(SHEET_KATEGORI);
    var data  = sheetToObjects(sheet);
    return { success: true, data: data };
  } catch (e) {
    Logger.log("getKategoriArsip error: " + e);
    return { success: false, message: "Gagal memuat kategori arsip." };
  }
}

/**
 * addKategoriArsip – Tambah kategori baru.
 * @param {{ namaKategori, deskripsi }} data
 * @returns {{ success: boolean, message: string }}
 */
function addKategoriArsip(data) {
  try {
    var nama  = sanitize(data.namaKategori);
    var desk  = sanitize(data.deskripsi || "");
    if (!nama) return { success: false, message: "Nama kategori wajib diisi." };

    var sheet   = getOrCreateSheet(SHEET_KATEGORI);
    var katList = sheetToObjects(sheet);
    for (var i = 0; i < katList.length; i++) {
      if (String(katList[i].nama_kategori).toLowerCase() === nama.toLowerCase()) {
        return { success: false, message: "Kategori '" + nama + "' sudah ada." };
      }
    }

    var id  = generateId("KAT");
    var now = new Date().toISOString();
    sheet.appendRow([id, nama, desk, now]);
    return { success: true, message: "Kategori '" + nama + "' berhasil ditambahkan." };
  } catch (e) {
    Logger.log("addKategoriArsip error: " + e);
    return { success: false, message: "Gagal menambah kategori: " + e.message };
  }
}

/**
 * deleteKategoriArsip – Hapus kategori berdasarkan ID.
 * @param {string} katId
 * @returns {{ success: boolean, message: string }}
 */
function deleteKategoriArsip(katId) {
  try {
    var id = sanitize(katId);
    if (!id) return { success: false, message: "ID tidak valid." };

    var sheet   = getOrCreateSheet(SHEET_KATEGORI);
    var allData = sheet.getDataRange().getValues();
    var headers = allData[0];
    var idCol   = headers.indexOf("id");

    var targetRow = -1;
    for (var i = 1; i < allData.length; i++) {
      if (String(allData[i][idCol]) === id) { targetRow = i + 1; break; }
    }
    if (targetRow === -1) return { success: false, message: "Kategori tidak ditemukan." };

    sheet.deleteRow(targetRow);
    return { success: true, message: "Kategori berhasil dihapus." };
  } catch (e) {
    Logger.log("deleteKategoriArsip error: " + e);
    return { success: false, message: "Gagal menghapus kategori: " + e.message };
  }
}

/**
 * getRiwayatDibagikan – Ambil riwayat berbagi arsip.
 * @returns {{ success: boolean, data?: Object[], message?: string }}
 */
function getRiwayatDibagikan() {
  try {
    var sheet = getOrCreateSheet(SHEET_RIWAYAT);
    var data  = sheetToObjects(sheet);
    data.sort(function(a, b) { return new Date(b.timestamp) - new Date(a.timestamp); });
    return { success: true, data: data };
  } catch (e) {
    Logger.log("getRiwayatDibagikan error: " + e);
    return { success: false, message: "Gagal memuat riwayat." };
  }
}