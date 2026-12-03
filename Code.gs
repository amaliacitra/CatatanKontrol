/**
 * CatatanKontrol — Google Apps Script Backend API
 * -------------------------------------------------
 * Backend untuk aplikasi web "CatatanKontrol" (pencatatan kontrol rumah sakit
 * dan verifikasi info medis ke dokter).
 *
 * - Google Sheets  = database
 * - Google Drive   = penyimpanan foto (folder "CatatanKontrol_Photos")
 *
 * Setup singkat:
 *   1. Buat Google Sheet baru, beri nama sheet pertamanya "Catatan".
 *      (Baris pertama otomatis diisi header oleh fungsi ensureSheet_.)
 *   2. Buka menu Extensions > Apps Script, tempel seluruh isi file ini.
 *   3. (Opsional) Isi PIN_SESUAI_KEINGINAN di bawah.
 *   4. Deploy > New deployment > Web app:
 *        - Execute as : Me
 *        - Who has access : Anyone
 *   5. Salin URL Web App ke konstanta GAS_WEB_APP_URL di index.html.
 */

// ============================================================
// KONFIGURASI
// ============================================================

// PIN default 6 digit. GANTI dengan PIN Anda sendiri sebelum deploy.
// PIN juga bisa disimpan secara aman via menu run "setPin_" (Script Properties).
var PIN_DEFAULT = "564805";

// Nama sheet tempat menyimpan catatan. Dibuat otomatis jika belum ada.
var SHEET_NAME = "Catatan";

// Nama folder di Google Drive untuk menyimpan foto.
var PHOTOS_FOLDER_NAME = "CatatanKontrol_Photos";

// ============================================================
// FUNGSI PEMBANTU (HELPER) UMUM
// ============================================================

/**
 * Mengembalikan respon JSON standar dengan dukungan CORS untuk semua origin.
 */
function jsonResponse_(payload, status) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

/**
 * Mencari atau membuat folder foto di Google Drive.
 */
function getPhotosFolder_() {
  var folders = DriveApp.getFoldersByName(PHOTOS_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(PHOTOS_FOLDER_NAME);
}

/**
 * Menjalankan fungsi sesuai aksi berdasarkan parameter `action`.
 */
function route_(action, params) {
  switch (action) {
    case "getAll":
      return getAll_();
    case "create":
      return create_(params);
    case "update":
      return update_(params);
    case "delete":
      return delete_(params);
    case "verifyPin":
      return verifyPin_(params);
    default:
      return { success: false, error: "Aksi tidak dikenal: " + action };
  }
}

// ============================================================
// HANDLER ENTRY POINT (doGet & doPost)
// ============================================================

/**
 * GET /?action=getAll
 * Mengembalikan seluruh data catatan dari Sheet sebagai array JSON.
 */
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || "getAll";
  var result = route_(action, e.parameter || {});
  return jsonResponse_(result);
}

/**
 * POST — Menerima aksi create / update / verifyPin.
 * Body dikirim dengan Content-Type: text/plain;charset=utf-8 agar
 * tidak memicu preflight CORS pada Google Apps Script.
 */
function doPost(e) {
  var payload = {};
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ success: false, error: "Body JSON tidak valid." });
  }

  var action = payload.action || (e.parameter && e.parameter.action);
  var result = route_(action, payload);
  return jsonResponse_(result);
}

// ============================================================
// VERIFIKASI PIN
// ============================================================

/**
 * Memeriksa PIN. PIN dibaca dari Script Properties bila ada,
 * jika tidak fallback ke PIN_DEFAULT.
 */
function getPin_() {
  var props = PropertiesService.getScriptProperties();
  var stored = props.getProperty("PIN");
  return stored || PIN_DEFAULT;
}

function setPin_(newPin) {
  // Jalankan fungsi ini dari editor Apps Script untuk menyimpan PIN secara aman.
  PropertiesService.getScriptProperties().setProperty("PIN", newPin);
}

function verifyPin_(params) {
  var pin = (params && params.pin) || "";
  var valid = String(pin).trim() === getPin_();
  if (!valid) {
    return { success: false, error: "PIN salah." };
  }
  return { success: true, message: "PIN benar." };
}

// ============================================================
// SHEET / DATABASE
// ============================================================

/**
 * Header kolom database. URUTAN INI JANGAN DIUBAH setelah data ada,
 * karena baris data merujuk pada posisi kolom.
 */
var HEADERS = [
  "id", // 0 — ID unik baris (mis. TS-<timestamp>)
  "tanggal", // 1 — Tanggal kontrol (YYYY-MM-DD)
  "dokter", // 2 — Nama dokter / poli
  "topik", // 3 — Topik / keluhan
  "info", // 4 — Info / hasil riset mandiri (yang mau ditanya)
  "jawaban", // 5 — Jawaban / penjelasan dokter
  "status", // 6 — pending / valid / mitos
  "photoFileId", // 7 — ID file foto di Google Drive (untuk thumbnail)
  "photoUrl", // 8 — URL foto yang bisa diakses publik
  "createdAt", // 9 — Timestamp dibuat
  "updatedAt", // 10 — Timestamp terakhir diubah
];

/**
 * Memastikan spreadsheet punya sheet "Catatan" dengan header. Mengembalikan sheet.
 */
function ensureSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  // Pastikan header terisi (tidak menimpa jika sudah ada header).
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    // Kunci baris header agar tidak mudah terhapus / terkunci teks tebal.
    sheet
      .getRange(1, 1, 1, HEADERS.length)
      .setFontWeight("bold")
      .setBackground("#FFFFFF");
  }
  return sheet;
}

/**
 * Membaca SEMUA baris data (tanpa baris header) menjadi array objek.
 */
function getAll_() {
  var sheet = ensureSheet_();
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow < 2) {
    return { success: true, data: [] };
  }

  var rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var data = rows.map(function (row) {
    var obj = {};
    for (var i = 0; i < HEADERS.length; i++) {
      obj["" + HEADERS[i]] = row[i] !== undefined ? row[i] : "";
    }
    return obj;
  });

  // Urutkan dari terbaru ke terlama berdasarkan createdAt (fallback ke id).
  data.sort(function (a, b) {
    var at = a.createdAt || a.id || "";
    var bt = b.createdAt || b.id || "";
    return bt < at ? -1 : bt > at ? 1 : 0;
  });

  return { success: true, data: data };
}

/**
 * Mencari indeks baris (1-based di Sheet, termasuk baris header) berdasarkan id.
 * Mengembalikan -1 jika tidak ditemukan.
 */
function findRowByIndex_(sheet, id) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  // Ambil hanya kolom id (kolom 1).
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    // Nilai bisa berupa angka/number dari Sheet, samakan dulu jadi string.
    if (String(ids[i][0]).trim() === String(id).trim()) {
      return i + 2; // +2 karena mulai dari baris 2 dan index i berbasis 0
    }
  }
  return -1;
}

// ============================================================
// AKSI: CREATE (tambah catatan + upload foto)
// ============================================================

function create_(params) {
  var sheet = ensureSheet_();

  // Validasi minimal: tanggal, dokter, topik wajib.
  var tanggal = clean_(params.tanggal);
  var dokter = clean_(params.dokter);
  var topik = clean_(params.topik);

  if (!tanggal)
    return { success: false, error: "Tanggal kontrol wajib diisi." };
  if (!dokter)
    return { success: false, error: "Nama dokter / poli wajib diisi." };
  if (!topik) return { success: false, error: "Topik / keluhan wajib diisi." };

  var now = new Date();
  var id = "TS-" + now.getTime();

  var info = clean_(params.info);
  var jawaban = clean_(params.jawaban);
  var status = clean_(params.status) || "pending";
  if (["pending", "valid", "mitos"].indexOf(status) === -1) status = "pending";

  // --- Upload foto bila ada data foto ---
  var photoFileId = "";
  var photoUrl = "";

  if (params.photo && String(params.photo).length > 0) {
    try {
      var uploaded = uploadPhoto_(params.photo, id);
      photoFileId = uploaded.fileId;
      photoUrl = uploaded.url;
    } catch (err) {
      // Foto gagal upload tidak menggagalkan seluruh catatan, tapi dicatat.
      Logger.log("Foto gagal di-upload: " + err);
    }
  }

  sheet.appendRow([
    id,
    tanggal,
    dokter,
    topik,
    info,
    jawaban,
    status,
    photoFileId,
    photoUrl,
    now.toISOString(),
    now.toISOString(),
  ]);

  return {
    success: true,
    message: "Catatan berhasil disimpan.",
    data: {
      id: id,
      photoFileId: photoFileId,
      photoUrl: photoUrl,
    },
  };
}

// ============================================================
// AKSI: UPDATE (ubah status verifikasi + jawaban dokter + edit catatan)
// ============================================================

function update_(params) {
  var sheet = ensureSheet_();
  var id = clean_(params.id);

  if (!id) return { success: false, error: "ID catatan wajib diisi." };

  var row = findRowByIndex_(sheet, id);
  if (row === -1) return { success: false, error: "Catatan tidak ditemukan." };

  var now = new Date().toISOString();

  // Status (kolom 7) — hanya jika dikirim dan valid.
  if (params.hasOwnProperty("status")) {
    var status = clean_(params.status);
    if (status && ["pending", "valid", "mitos"].indexOf(status) === -1) {
      return { success: false, error: "Status tidak valid." };
    }
    if (status) {
      sheet.getRange(row, 7).setValue(status);
    }
  }

  // Teks catatan — hanya kolom yang dikirim yang di-update.
  // Kolom (1-based): tanggal=2, dokter=3, topik=4, info=5, jawaban=6,
  // photoFileId=8, photoUrl=9, updatedAt=11.
  if (params.hasOwnProperty("tanggal"))
    sheet.getRange(row, 2).setValue(clean_(params.tanggal));
  if (params.hasOwnProperty("dokter"))
    sheet.getRange(row, 3).setValue(clean_(params.dokter));
  if (params.hasOwnProperty("topik"))
    sheet.getRange(row, 4).setValue(clean_(params.topik));
  if (params.hasOwnProperty("info"))
    sheet.getRange(row, 5).setValue(clean_(params.info));
  if (params.hasOwnProperty("jawaban")) {
    var jb = params.jawaban;
    sheet.getRange(row, 6).setValue(jb === null || jb === undefined ? "" : jb);
  }

  // Foto — tiga kemungkinan:
  //  - removePhoto === true  -> hapus foto lama (best effort)
  //  - photo non-kosong      -> upload foto baru, hapus foto lama
  //  - keduanya tidak ada    -> biarkan foto apa adanya
  var photoFileId = String(sheet.getRange(row, 8).getValue() || "").trim();
  if (params.removePhoto === true) {
    if (photoFileId) {
      try {
        DriveApp.getFileById(photoFileId).setTrashed(true);
      } catch (err) {
        Logger.log("Foto lama gagal dihapus saat hapus foto: " + err);
      }
    }
    sheet.getRange(row, 8).setValue("");
    sheet.getRange(row, 9).setValue("");
  } else if (params.photo && String(params.photo).length > 0) {
    try {
      var uploaded = uploadPhoto_(params.photo, id);
      if (photoFileId) {
        try {
          DriveApp.getFileById(photoFileId).setTrashed(true);
        } catch (err) {
          Logger.log("Foto lama gagal dihapus saat ganti foto: " + err);
        }
      }
      sheet.getRange(row, 8).setValue(uploaded.fileId);
      sheet.getRange(row, 9).setValue(uploaded.url);
    } catch (err) {
      Logger.log("Foto gagal di-upload saat update: " + err);
    }
  }

  sheet.getRange(row, 11).setValue(now); // kolom updatedAt

  return { success: true, message: "Catatan berhasil diperbarui." };
}

// ============================================================
// AKSI: DELETE (hapus catatan + foto terkait di Drive)
// ============================================================

/**
 * Menghapus baris catatan berdasarkan id.
 * Foto di Google Drive (bila ada) ikut dihapus — best effort:
 * jika gagal menghapus file Drive, baris tetap dihapus dan error dicatat di log.
 */
function delete_(params) {
  var sheet = ensureSheet_();
  var id = clean_(params.id);

  if (!id) return { success: false, error: "ID catatan wajib diisi." };

  var row = findRowByIndex_(sheet, id);
  if (row === -1) return { success: false, error: "Catatan tidak ditemukan." };

  // Baca photoFileId (kolom 8) sebelum baris dihapus.
  var photoFileId = String(sheet.getRange(row, 8).getValue() || "").trim();

  // Hapus file foto di Drive — best effort, jangan gagalkan penghapusan baris.
  if (photoFileId) {
    try {
      DriveApp.getFileById(photoFileId).setTrashed(true);
    } catch (err) {
      Logger.log("Foto gagal dihapus dari Drive: " + err);
    }
  }

  sheet.deleteRow(row);
  return { success: true, message: "Catatan berhasil dihapus." };
}

// ============================================================
// UPLOAD FOTO KE GOOGLE DRIVE
// ============================================================

/**
 * Menerima Base64 data URL JPEG, menyimpannya ke folder foto,
 * lalu membuat link publik (Anyone with link / Viewer).
 */
function uploadPhoto_(dataUrl, label) {
  // Format: "data:image/jpeg;base64,...."
  var match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) {
    throw new Error("Format data foto tidak valid.");
  }

  var mimeType = match[1];
  var base64 = match[2];
  var blob = Utilities.newBlob(
    Utilities.base64Decode(base64),
    mimeType,
    "foto_" + label + ".jpg",
  );

  var folder = getPhotosFolder_();
  var file = folder.createFile(blob);

  // Set permission agar bisa dilihat siapa pun yang punya link.
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    fileId: file.getId(),
    // Pakai UC (use-case) export untuk JPEG punya tampilan langsung di <img>.
    url: "https://drive.google.com/uc?export=view&id=" + file.getId(),
  };
}

// ============================================================
// UTILITAS KECIL
// ============================================================

/** Normalisasi string (trim + convert undefined/null ke string kosong). */
function clean_(v) {
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

/**
 * Fungsi debug: jalankan dari editor untuk menyetel PIN ke Script Properties.
 * Contoh: setPin_('987654');
 */
function setPin(newPin) {
  PropertiesService.getScriptProperties().setProperty("PIN", newPin);
}
