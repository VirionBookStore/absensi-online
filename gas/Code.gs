// --- BAGIAN 1: WEB APP ROUTING (GET & POST) ---
function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Gravion Absensi Online')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  if (!e || !e.postData || !e.postData.contents) return jsonOutput_({ success: false, message: "Payload kosong." });
  try {
    var request = JSON.parse(e.postData.contents), action = String(request.action || ""), payload = request.payload || {}, actor = null, result;
    if (action !== "loginUser" && action !== "getAppSettings") {
      actor = getSessionUser_(payload.sessionToken);
      if (!actor) return jsonOutput_({ success: false, code: "SESSION_EXPIRED", message: "Sesi berakhir. Silakan login kembali." });
    }
    switch (action) {
      case "loginUser": result = loginUser(payload.username, payload.password); break;
      case "logoutUser": result = logoutUser(payload.sessionToken); break;
      case "getMonthlyAlfaNotice": result = getMonthlyAlfaNotice(payload.sessionToken, payload.phase); break;
      case "acknowledgeMonthlyAlfaNotice": result = acknowledgeMonthlyAlfaNotice(payload.sessionToken, payload.monthKey, payload.phase); break;
      case "getAppSettings": result = getAppSettings(); break;
      case "getTodayStatus": result = getTodayStatus(actor.id); break;
      case "getCabangList": result = getCabangList(); break;
      case "submitAbsensi": payload.userId = actor.id; payload.userName = actor.nama; result = submitAbsensi(payload, actor); break;
      case "getJadwalKerja": result = getJadwalKerja(); break;
      case "saveJadwalKerja": requireRole_(actor, ["owner", "admin"]); result = saveJadwalKerja(payload.jadwalData); break;
      case "getDashboardStats": result = getDashboardStats(actor); break;
      case "getAbsensiHistory": result = getAbsensiHistory(actor); break;
      case "saveCabang": requireRole_(actor, ["owner", "admin"]); result = saveCabang(payload.cabangData); break;
      case "getKaryawanAll": result = getKaryawanAll(actor); break;
      case "saveKaryawan": requireRole_(actor, ["owner", "admin"]); result = saveKaryawan(payload.karyawanData, actor.role, actor); break;
      case "saveAppSettings": requireRole_(actor, ["owner", "admin"]); result = saveAppSettings(payload.logoUrl); break;
      case "getAttendanceSettings": result = getAttendanceSettings(actor); break;
      case "saveAttendanceSettings": requireRole_(actor, ["owner"]); result = saveAttendanceSettings(payload, actor); break;
      case "overrideAttendanceStatus": requireRole_(actor, ["owner", "admin"]); result = overrideAttendanceStatus(payload, actor); break;
      case "saveAttendanceNote": requireRole_(actor, ["owner", "admin"]); result = saveAttendanceNote(payload, actor); break;
      case "getAttendancePhoto": requireRole_(actor, ["owner"]); result = getAttendancePhoto(payload.absensiId, actor); break;
      default: result = { success: false, message: "Aksi backend tidak ditemukan: " + action };
    }
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({ success: false, message: "Kesalahan server: " + err.toString() });
  }
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// --- HELPER SESSION, ROLE & SCHEMA ---
function cleanupExpiredAbsensiSessions_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  var now = Date.now();
  var maxAge = 30 * 24 * 60 * 60 * 1000;
  Object.keys(all).forEach(function(key) {
    if (key.indexOf("ABS_SESSION_") !== 0) return;
    try {
      var session = JSON.parse(all[key]);
      if (!session.createdAt || now - Number(session.createdAt) > maxAge) {
        props.deleteProperty(key);
      }
    } catch (e) {
      props.deleteProperty(key);
    }
  });
}

function logoutUser(token) {
  if (token) {
    var key = "ABS_SESSION_" + String(token);
    PropertiesService.getScriptProperties().deleteProperty(key);
    CacheService.getScriptCache().remove(key);
  }
  return { success: true, message: "Logout berhasil." };
}

function getSessionUser_(token) {
  if (!token) return null;
  var key = "ABS_SESSION_" + String(token);
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(key);

  // Migrasi sesi lama dari CacheService; sesi lama diberi masa berlaku 30 hari
  // sejak pertama kali berhasil dimigrasikan.
  if (!raw) {
    raw = CacheService.getScriptCache().get(key);
    if (raw) {
      try {
        var legacy = JSON.parse(raw);
        if (!legacy.createdAt) legacy.createdAt = Date.now();
        raw = JSON.stringify(legacy);
        props.setProperty(key, raw);
      } catch (e) {
        return null;
      }
    }
  }
  if (!raw) return null;

  var parsed;
  try {
    parsed = JSON.parse(raw);
  } catch (e) {
    props.deleteProperty(key);
    return null;
  }

  var createdAt = Number(parsed.createdAt || 0);
  var maxAge = 30 * 24 * 60 * 60 * 1000;
  if (!createdAt || Date.now() - createdAt >= maxAge) {
    props.deleteProperty(key);
    CacheService.getScriptCache().remove(key);
    return null;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Karyawan");
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(parsed.userId)) {
      if (String(data[i][7] || "Aktif").trim().toLowerCase() !== "aktif") return null;
      return {
        id: String(data[i][0]),
        username: String(data[i][1]),
        nama: String(data[i][3]),
        jabatan: String(data[i][4]),
        cabangId: String(data[i][5]),
        role: String(data[i][6]).toLowerCase()
      };
    }
  }
  return null;
}
function requireRole_(actor, allowedRoles) {
  if (!actor || allowedRoles.indexOf(String(actor.role).toLowerCase()) === -1) {
    throw new Error("Akses ditolak untuk role Anda.");
  }
}

function ensureAttendanceSchema_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi");
  if (!sheet) {
    initDatabase();
    sheet = ss.getSheetByName("Absensi");
  }
  var requiredHeaders = [
    "ID_Absensi", "Tanggal", "Jam", "ID_Karyawan", "Nama_Karyawan", "Tipe_Absen",
    "ID_Cabang", "Nama_Cabang", "Pendapatan_Sales_Cash", "Jarak_Meter", "Akurasi_GPS_Meter",
    "Deteksi_Fake_GPS", "Status_Absensi", "Latitude", "Longitude", "Link_Maps",
    "Catatan", "Drive_File_ID", "Link_Foto_Drive", "Alasan_Status",
    "Status_Asli", "Diubah_Oleh", "Waktu_Diubah"
  ];
  var lastCol = sheet.getLastColumn();
  var currentHeaders = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  for (var i = 0; i < requiredHeaders.length; i++) {
    if (currentHeaders.indexOf(requiredHeaders[i]) === -1) {
      sheet.getRange(1, currentHeaders.length + 1).setValue(requiredHeaders[i]).setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
      currentHeaders.push(requiredHeaders[i]);
    }
  }
  return { sheet: sheet, headers: currentHeaders };
}

function headerCol_(headers, name) {
  var idx = headers.indexOf(name);
  return idx === -1 ? 1 : idx + 1;
}

// --- BAGIAN 2: FUNGSI-FUNGSI LOGIKA BACKEND APLIKASI ---
function initDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Script harus terikat dengan Google Sheet atau dipanggil dari Spreadsheet aktif.");
  var sheetCabang = ss.getSheetByName("Cabang_Toko");
  if (!sheetCabang) {
    sheetCabang = ss.insertSheet("Cabang_Toko");
    sheetCabang.appendRow(["ID_Cabang", "Nama_Cabang", "Alamat", "Latitude", "Longitude", "Radius_Meter", "Status"]);
    sheetCabang.getRange("A1:G1").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
    sheetCabang.appendRow(["CAB-001", "Toko Pusat - Bandung", "Jl. Asia Afrika No. 100", -6.921476, 107.61093, 50, "Aktif"]);
  }
  var sheetKaryawan = ss.getSheetByName("Karyawan");
  if (!sheetKaryawan) {
    sheetKaryawan = ss.insertSheet("Karyawan");
    sheetKaryawan.appendRow(["ID_Karyawan", "Username", "Password", "Nama_Lengkap", "Jabatan", "ID_Cabang", "Role", "Status", "Foto_Wajib"]);
    sheetKaryawan.getRange("A1:I1").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
    sheetKaryawan.appendRow(["EMP-000", "owner", "owner123", "Pemilik Toko", "Owner / Pemilik Utama", "CAB-001", "owner", "Aktif", "TIDAK"]);
    sheetKaryawan.appendRow(["EMP-001", "admin", "admin123", "Administrator Utama", "Manager Operasional", "CAB-001", "admin", "Aktif", "TIDAK"]);
    sheetKaryawan.appendRow(["EMP-002", "karyawan1", "123456", "Budi Santoso", "Staf Kasir", "CAB-001", "karyawan", "Aktif", "TIDAK"]);
  }
  var sheetAbsensi = ss.getSheetByName("Absensi");
  if (!sheetAbsensi) {
    sheetAbsensi = ss.insertSheet("Absensi");
    sheetAbsensi.appendRow([
      "ID_Absensi", "Tanggal", "Jam", "ID_Karyawan", "Nama_Karyawan", "Tipe_Absen",
      "ID_Cabang", "Nama_Cabang", "Pendapatan_Sales_Cash", "Jarak_Meter", "Akurasi_GPS_Meter",
      "Deteksi_Fake_GPS", "Status_Absensi", "Latitude", "Longitude", "Link_Maps",
      "Catatan", "Drive_File_ID", "Link_Foto_Drive", "Alasan_Status"
    ]);
    sheetAbsensi.getRange("A1:T1").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
  }
  var sheetJadwal = ss.getSheetByName("Jadwal_Kerja");
  if (!sheetJadwal) {
    sheetJadwal = ss.insertSheet("Jadwal_Kerja");
    sheetJadwal.appendRow(["ID_Karyawan", "Tanggal", "Shift"]);
    sheetJadwal.getRange("A1:C1").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
  }
  return { success: true, message: "Database dan Tabel Google Sheet berhasil dibuat!" };
}

function loginUser(username, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, message: "Spreadsheet tidak ditemukan." };
    var sheet = ss.getSheetByName("Karyawan");
    if (!sheet) { initDatabase(); sheet = ss.getSheetByName("Karyawan"); }
    var data = sheet.getDataRange().getValues();
    var inputUser = String(username || '').trim().toLowerCase();
    var inputPass = String(password || '').trim();
    for (var i = 1; i < data.length; i++) {
      var dbUser = String(data[i][1] || '').trim().toLowerCase();
      var dbPass = String(data[i][2] || '').trim();
      var dbStatus = String(data[i][7] || 'Aktif').trim();
      if (dbUser === inputUser && dbPass === inputPass) {
        if (dbStatus.toLowerCase() !== "aktif") return { success: false, message: "Akun Anda saat ini tidak aktif." };
        cleanupExpiredAbsensiSessions_();
        var token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
        PropertiesService.getScriptProperties().setProperty(
          "ABS_SESSION_" + token,
          JSON.stringify({ userId: String(data[i][0]), createdAt: Date.now() })
        );
        return {
          success: true,
          user: {
            id: String(data[i][0]),
            username: String(data[i][1]),
            nama: String(data[i][3]),
            jabatan: String(data[i][4]),
            cabangId: String(data[i][5]),
            role: String(data[i][6]).toLowerCase(),
            sessionToken: token
          }
        };
      }
    }
    return { success: false, message: "Username atau Password salah!" };
  } catch (e) {
    return { success: false, message: "Terjadi kesalahan server: " + e.toString() };
  }
}


// --- NOTIFIKASI INDIKASI ALFA BULANAN UNTUK KARYAWAN ---
function getMonthlyAlfaNotice(sessionToken, phase) {
  var actor = getSessionUser_(sessionToken);
  if (!actor) return { success: false, show: false, code: "SESSION_EXPIRED" };
  if (String(actor.role).toLowerCase() !== "karyawan") return { success: true, show: false };

  phase = String(phase || "PAGI").toUpperCase();
  if (phase !== "PAGI" && phase !== "PULANG") phase = "PAGI";

  var schema = ensureAttendanceSchema_();
  var data = schema.sheet.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var monthKey = Utilities.formatDate(new Date(), tz, "yyyy-MM");
  var monthPrefix = monthKey + "-";
  var colTanggal = headerCol_(schema.headers, "Tanggal") - 1;
  var colUser = headerCol_(schema.headers, "ID_Karyawan") - 1;
  var colStatus = headerCol_(schema.headers, "Status_Absensi") - 1;
  var alfaDates = {};

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colUser]) !== String(actor.id)) continue;
    var status = String(data[i][colStatus] || "").trim().toUpperCase();
    if (status !== "ALFA" && status.indexOf("ALFA ") !== 0 && status.indexOf("ALFA(") !== 0) continue;
    var rawDate = data[i][colTanggal];
    var dateKey = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, tz, "yyyy-MM-dd")
      : String(rawDate || "").trim().substring(0, 10);
    if (dateKey.indexOf(monthPrefix) === 0) alfaDates[dateKey] = true;
  }

  var alfaDateList = Object.keys(alfaDates).sort();
  var phaseKey = phase === "PULANG" ? "SORE" : "PAGI";
  var ackKey = "ABS_ALFA_ACK_" + String(actor.id) + "_" + monthKey + "_" + phaseKey;
  var props = PropertiesService.getScriptProperties();
  var acknowledged = [];
  try {
    var rawAck = props.getProperty(ackKey);
    // Migrasi konfirmasi lama ke fase PAGI saja, supaya tidak mengganggu pengingat sore.
    if (rawAck === null && phaseKey === "PAGI") rawAck = props.getProperty("ABS_ALFA_ACK_" + String(actor.id) + "_" + monthKey);
    acknowledged = JSON.parse(rawAck || "[]");
  } catch (e) { acknowledged = []; }

  var acknowledgedMap = {};
  acknowledged.forEach(function(d) { acknowledgedMap[String(d)] = true; });
  var hasUnacknowledgedAlfa = alfaDateList.some(function(d) { return !acknowledgedMap[d]; });

  return {
    success: true,
    show: alfaDateList.length > 0 && hasUnacknowledgedAlfa,
    count: alfaDateList.length,
    month: monthKey,
    phase: phase
  };
}

function acknowledgeMonthlyAlfaNotice(sessionToken, monthKey, phase) {
  var actor = getSessionUser_(sessionToken);
  if (!actor) return { success: false, code: "SESSION_EXPIRED", message: "Sesi berakhir. Silakan login kembali." };
  if (String(actor.role).toLowerCase() !== "karyawan") {
    return { success: false, message: "Notifikasi ini hanya untuk karyawan." };
  }

  var currentMonth = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM");
  if (String(monthKey) !== currentMonth) {
    return { success: false, message: "Periode notifikasi sudah tidak berlaku." };
  }

  phase = String(phase || "PAGI").toUpperCase();
  if (phase !== "PAGI" && phase !== "PULANG") phase = "PAGI";

  var schema = ensureAttendanceSchema_();
  var data = schema.sheet.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var prefix = currentMonth + "-";
  var dateCol = headerCol_(schema.headers, "Tanggal") - 1;
  var userCol = headerCol_(schema.headers, "ID_Karyawan") - 1;
  var statusCol = headerCol_(schema.headers, "Status_Absensi") - 1;
  var dates = {};
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][userCol]) !== String(actor.id)) continue;
    var status = String(data[i][statusCol] || "").trim().toUpperCase();
    if (status !== "ALFA" && status.indexOf("ALFA ") !== 0 && status.indexOf("ALFA(") !== 0) continue;
    var rawDate = data[i][dateCol];
    var dateKey = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, tz, "yyyy-MM-dd")
      : String(rawDate || "").trim().substring(0, 10);
    if (dateKey.indexOf(prefix) === 0) dates[dateKey] = true;
  }

  var phaseKey = phase === "PULANG" ? "SORE" : "PAGI";
  var ackKey = "ABS_ALFA_ACK_" + String(actor.id) + "_" + currentMonth + "_" + phaseKey;
  PropertiesService.getScriptProperties().setProperty(ackKey, JSON.stringify(Object.keys(dates).sort()));
  return { success: true, message: "Notifikasi fase " + phaseKey + " sudah dikonfirmasi." };
}

function getTodayStatus(userId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi");
  if (!sheet) return { masuk: null, pulang: null };
  var data = sheet.getDataRange().getValues();
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  var statusResult = { masuk: null, pulang: null };
  for (var i = 1; i < data.length; i++) {
    var rowTanggal = data[i][1] instanceof Date ? Utilities.formatDate(data[i][1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(data[i][1]);
    var rowUserId = String(data[i][3]);
    var rowTipe = String(data[i][5]);
    var rowJam = data[i][2] instanceof Date ? Utilities.formatDate(data[i][2], Session.getScriptTimeZone(), "HH:mm") : String(data[i][2]).substring(0, 5);
    if (rowTanggal === todayStr && rowUserId === String(userId)) {
      if (rowTipe === "MASUK") statusResult.masuk = rowJam;
      if (rowTipe === "PULANG") statusResult.pulang = rowJam;
    }
  }
  return statusResult;
}

function getCabangList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Cabang_Toko");
  if (!sheet) { initDatabase(); sheet = ss.getSheetByName("Cabang_Toko"); }
  var data = sheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][6]).trim() === "Aktif") {
      list.push({
        id: String(data[i][0]),
        nama: String(data[i][1]),
        alamat: String(data[i][2]),
        lat: Number(data[i][3]),
        lng: Number(data[i][4]),
        radius: Number(data[i][5])
      });
    }
  }
  return list;
}

function submitAbsensi(payload, actor) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetAbsensi = ss.getSheetByName("Absensi");
  var sheetCabang = ss.getSheetByName("Cabang_Toko");
  if (!sheetAbsensi || !sheetCabang) { initDatabase(); sheetAbsensi = ss.getSheetByName("Absensi"); sheetCabang = ss.getSheetByName("Cabang_Toko"); }

  var schema = ensureAttendanceSchema_();
  var kar = ss.getSheetByName("Karyawan");
  var karRows = kar.getDataRange().getValues();
  var photoRequiredUser = false;
  for (var ki = 1; ki < karRows.length; ki++) {
    if (String(karRows[ki][0]) === String(actor.id)) {
      photoRequiredUser = String(karRows[ki][8] || "TIDAK").toUpperCase() === "YA";
      break;
    }
  }
 var requirePhotoPulang = (payload.tipe === "PULANG") && (getSettingValue_("REQUIRE_PHOTO_PULANG", "TIDAK") === "YA");
  if ((photoRequiredUser || requirePhotoPulang) && !payload.photoData) {
    return {
      success: false,
      status: "REJECTED",
      message: requirePhotoPulang ? "Foto wajib diambil langsung saat absen PULANG." : "Foto wajib diambil langsung saat mengirim absensi."
    };
  }

  // Validasi anti-curang: foto tidak boleh lebih lama dari 90 detik sebelum dikirim
  if (payload.photoData) {
    var capturedMs = Number(payload.photoCapturedAt || 0);
    var serverNowMs = new Date().getTime();
    if (!capturedMs || Math.abs(serverNowMs - capturedMs) > 90000) {
      return {
        success: false,
        status: "REJECTED",
        message: "Waktu foto sudah kadaluarsa (>1 menit). Silakan ambil foto ulang secara langsung!"
      };
    }
  }

  var now = new Date();
  var dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");
  var timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm:ss");
  var existingData = sheetAbsensi.getDataRange().getValues();
  for (var i = 1; i < existingData.length; i++) {
    var rowTanggal = existingData[i][1] instanceof Date ? Utilities.formatDate(existingData[i][1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(existingData[i][1]);
    if (rowTanggal === dateStr && String(existingData[i][3]) === String(payload.userId) && String(existingData[i][5]) === payload.tipe) {
      return { success: false, status: "REJECTED", message: "Anda sudah melakukan Absen " + payload.tipe + " hari ini!" };
    }
  }

  var cabangData = null;
  var dataCabang = sheetCabang.getDataRange().getValues();
  for (var c = 1; c < dataCabang.length; c++) {
    if (String(dataCabang[c][0]) === String(payload.cabangId)) {
      cabangData = { id: dataCabang[c][0], nama: dataCabang[c][1], lat: Number(dataCabang[c][3]), lng: Number(dataCabang[c][4]), radius: Number(dataCabang[c][5]) };
      break;
    }
  }
  if (!cabangData) return { success: false, message: "Cabang toko tidak ditemukan!" };

  var distanceMeter = calculateHaversineDistance(payload.lat, payload.lng, cabangData.lat, cabangData.lng);
  if (distanceMeter > 500) {
    return { success: false, status: "REJECTED", message: "Batas terlampaui! Jarak Anda " + Math.round(distanceMeter) + "m. Maksimal radius absensi adalah 500m." };
  }

  var isFakeGps = false;
  var statusAbsen = "HADIR";
  if (payload.isFakeDetected || payload.accuracy === 0) {
    isFakeGps = true;
    statusAbsen = "ALFA (FAKE GPS)";
  } else if (distanceMeter > cabangData.radius) {
    statusAbsen = "ALFA (DILUAR RADIUS)";
  }

  var absensiId = "ABS-" + now.getTime();
  var linkMaps = "https://www.google.com/maps?q=" + payload.lat + "," + payload.lng;
  var salesCashVal = payload.tipe === 'PULANG' ? (payload.pendapatanSalesCash || 0) : 0;
  var driveInfo = payload.photoData ? saveAttendancePhoto_(payload.photoData, actor, payload.tipe, now) : { fileId: "", fileUrl: "" };

  sheetAbsensi.appendRow([
    absensiId, dateStr, timeStr, payload.userId, payload.userName, payload.tipe,
    cabangData.id, cabangData.nama, salesCashVal, Math.round(distanceMeter),
    Math.round(payload.accuracy || 0), isFakeGps ? "YA" : "TIDAK", statusAbsen,
    payload.lat, payload.lng, linkMaps, "", driveInfo.fileId, driveInfo.fileUrl, ""
  ]);

  var checkoutMessage = (payload.tipe === "PULANG" && statusAbsen === "HADIR") ? getSettingValue_("CHECKOUT_MESSAGE", "Terima kasih, hati-hati di perjalanan!") : "";
  return {
    success: true,
    message: isFakeGps ? "Lokasi palsu terdeteksi! Dicatat sebagai ALFA." : (statusAbsen === "HADIR" ? "Absen " + payload.tipe + " Berhasil!" : "Lokasi diluar radius toko (" + Math.round(distanceMeter) + "m). Dicatat sebagai ALFA."),
    status: statusAbsen,
    jarak: Math.round(distanceMeter),
    checkoutMessage: checkoutMessage
  };
}

function calculateHaversineDistance(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) + Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) * Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * (2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)));
}

function getJadwalKerja() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Jadwal_Kerja");
  if (!sheet) { initDatabase(); sheet = ss.getSheetByName("Jadwal_Kerja"); }
  var data = sheet.getDataRange().getValues();
  var schedules = [];
  for (var i = 1; i < data.length; i++) {
    var tanggal = data[i][1] instanceof Date ? Utilities.formatDate(data[i][1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(data[i][1]);
    schedules.push({ idKaryawan: String(data[i][0]), tanggal: tanggal, shift: String(data[i][2]) });
  }
  return schedules;
}

function saveJadwalKerja(jadwalData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Jadwal_Kerja");
  if (!sheet) return { success: false, message: "Sheet Jadwal Kerja tidak ditemukan!" };
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 3).clearContent();
  if (jadwalData && jadwalData.length > 0) {
    var rowsToInsert = jadwalData.map(function (s) { return [s.idKaryawan, s.tanggal, s.shift]; });
    sheet.getRange(2, 1, rowsToInsert.length, 3).setValues(rowsToInsert);
  }
  return { success: true, message: "Jadwal kerja berhasil disimpan!" };
}

function getDashboardStats(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetAbsensi = ss.getSheetByName("Absensi");
  var sheetKaryawan = ss.getSheetByName("Karyawan");
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  var role = req ? req.role : "admin";
  var cabangIdReq = req ? req.cabangId : "";
  var totalKaryawan = 0, totalHadir = 0, totalAlfa = 0, totalFake = 0;
  if (sheetKaryawan) {
    var dataKar = sheetKaryawan.getDataRange().getValues();
    for (var k = 1; k < dataKar.length; k++) {
      var karCabangId = String(dataKar[k][5]);
      if (role === "admin" && karCabangId !== String(cabangIdReq)) continue;
      totalKaryawan++;
    }
  }
  if (sheetAbsensi) {
    var dataAbs = sheetAbsensi.getDataRange().getValues();
    for (var i = 1; i < dataAbs.length; i++) {
      var rowTanggal = dataAbs[i][1] instanceof Date ? Utilities.formatDate(dataAbs[i][1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(dataAbs[i][1]);
      if (rowTanggal === todayStr) {
        var rowCabangId = String(dataAbs[i][6]);
        if (role === "admin" && rowCabangId !== String(cabangIdReq)) continue;
        var status = String(dataAbs[i][12]);
        if (status === "HADIR") totalHadir++;
        else if (status.indexOf("ALFA") !== -1) totalAlfa++;
        if (String(dataAbs[i][11]).indexOf("YA") !== -1) totalFake++;
      }
    }
  }
  return { totalKaryawan: totalKaryawan, hadirHariIni: totalHadir, alfaHariIni: totalAlfa, fakeDetectedHariIni: totalFake };
}

function getAbsensiHistory(actor) {
  var schema = ensureAttendanceSchema_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  var userId = actor ? actor.id : "";
  var role = actor ? actor.role : "karyawan";
  var cabangIdReq = actor ? actor.cabangId : "";
  var colCatatan = headerCol_(schema.headers, "Catatan") - 1;
  var colAlasan = headerCol_(schema.headers, "Alasan_Status") - 1;
  var colFileId = headerCol_(schema.headers, "Drive_File_ID") - 1;
  var colFileUrl = headerCol_(schema.headers, "Link_Foto_Drive") - 1;

  for (var i = data.length - 1; i >= 1; i--) {
    var row = data[i];
    var rowUserId = String(row[3]);
    var rowCabangId = String(row[6]);
    if (role === "admin" && rowCabangId !== String(cabangIdReq)) continue;
    if (role === "karyawan" && rowUserId !== String(userId)) continue;
    result.push({
      id: row[0],
      tanggal: row[1] instanceof Date ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(row[1]),
      jam: row[2] instanceof Date ? Utilities.formatDate(row[2], Session.getScriptTimeZone(), "HH:mm:ss") : String(row[2]).substring(0, 5),
      userId: rowUserId,
      namaKaryawan: row[4],
      tipe: row[5],
      cabangNama: row[7],
      pendapatanSalesCash: row[8] || 0,
      jarak: row[9],
      akurasi: row[10],
      status: row[12],
      linkMaps: row[15],
      absensiId: row[0],
      catatan: row[colCatatan] || "",
      alasanStatus: row[colAlasan] || "",
      hasPhoto: !!row[colFileId],
      photoUrl: row[colFileUrl] || ""
    });
  }
  return result;
}

function saveCabang(cabangData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Cabang_Toko");
  if (!sheet) { initDatabase(); sheet = ss.getSheetByName("Cabang_Toko"); }
  if (cabangData.id) {
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(cabangData.id)) {
        sheet.getRange(i + 1, 2, 1, 6).setValues([[cabangData.nama, cabangData.alamat, Number(cabangData.lat), Number(cabangData.lng), Number(cabangData.radius), "Aktif"]]);
        return { success: true, message: "Cabang berhasil diperbarui!" };
      }
    }
  } else {
    var newId = "CAB-" + (new Date().getTime().toString().substr(-5));
    sheet.appendRow([newId, cabangData.nama, cabangData.alamat, Number(cabangData.lat), Number(cabangData.lng), Number(cabangData.radius), "Aktif"]);
    return { success: true, message: "Cabang baru ditambahkan!" };
  }
}

function getKaryawanAll(actor) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Karyawan");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var list = [];
  var role = actor ? actor.role : "admin";
  var cabangIdReq = actor ? actor.cabangId : "";
  for (var i = 1; i < data.length; i++) {
    var karCabangId = String(data[i][5]);
    if (role === "admin" && karCabangId !== String(cabangIdReq)) continue;
    list.push({
      id: data[i][0],
      username: data[i][1],
      nama: data[i][3],
      jabatan: data[i][4],
      cabangId: data[i][5],
      role: data[i][6],
      status: data[i][7],
      photoRequired: String(data[i][8] || "TIDAK").toUpperCase() === "YA"
    });
  }
  return list;
}

function saveKaryawan(karyawanData, userRole, actor) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Karyawan");
  if (!sheet) { initDatabase(); sheet = ss.getSheetByName("Karyawan"); }
  if (sheet.getLastColumn() < 9) sheet.getRange(1, 9).setValue("Foto_Wajib").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
  if (userRole === "admin" && String(karyawanData.role).toLowerCase() === "owner") return { success: false, message: "Akses Ditolak: Admin tidak bisa membuat akun Owner!" };
  if (karyawanData.id) {
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(karyawanData.id)) {
        var existingRole = String(data[i][6]).toLowerCase();
        if (userRole === "admin" && existingRole === "owner") return { success: false, message: "Akses Ditolak: Admin tidak bisa mengedit akun Owner!" };
        if (actor && actor.role === "admin" && String(data[i][5]) !== String(actor.cabangId)) return { success: false, message: "Admin hanya dapat mengelola karyawan di cabangnya." };
        if (karyawanData.password) sheet.getRange(i + 1, 3).setValue(karyawanData.password);
        sheet.getRange(i + 1, 2).setValue(karyawanData.username);
        sheet.getRange(i + 1, 4, 1, 5).setValues([[karyawanData.nama, karyawanData.jabatan, karyawanData.cabangId || data[i][5], karyawanData.role, "Aktif"]]);
        if (actor && actor.role === "owner" && sheet.getLastColumn() >= 9) sheet.getRange(i + 1, 9).setValue(karyawanData.photoRequired ? "YA" : "TIDAK");
        return { success: true, message: "Data Karyawan berhasil diperbarui!" };
      }
    }
  } else {
    if (!karyawanData.password) return { success: false, message: "Password wajib diisi untuk karyawan baru." };
    if (actor && actor.role === "admin" && String(karyawanData.cabangId || actor.cabangId) !== String(actor.cabangId)) return { success: false, message: "Admin hanya dapat menambahkan karyawan ke cabangnya." };
    var newId = "EMP-" + (new Date().getTime().toString().substr(-5));
    sheet.appendRow([newId, karyawanData.username, karyawanData.password, karyawanData.nama, karyawanData.jabatan, karyawanData.cabangId || (actor && actor.role === 'admin' ? actor.cabangId : 'CAB-001'), karyawanData.role, "Aktif", (actor && actor.role === "owner" && karyawanData.photoRequired) ? "YA" : "TIDAK"]);
    return { success: true, message: "Karyawan baru berhasil ditambahkan!" };
  }
}

// --- PENGATURAN LOGO & ABSENSI OWNER ---
function getSettingValue_(key, defaultVal) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Pengaturan");
  if (!sheet || sheet.getLastRow() < 2) return defaultVal;
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return String(data[i][1]);
  }
  return defaultVal;
}

function setSettingValue_(key, val) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Pengaturan");
  if (!sheet) {
    sheet = ss.insertSheet("Pengaturan");
    sheet.getRange("A1:B1").setValues([["Kunci", "Nilai"]]).setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
  }
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === key) {
        sheet.getRange(i + 2, 2).setValue(val);
        return;
      }
    }
  }
  sheet.appendRow([key, val]);
}

function saveAppSettings(logoUrl) {
  try {
    var value = String(logoUrl || "").trim();
    if (!value) return { success: false, message: "Link/logo kosong." };
    setSettingValue_("APP_LOGO_URL", value);
    return { success: true, message: "Logo berhasil disimpan di Google Sheet!" };
  } catch (e) {
    return { success: false, message: "Gagal menyimpan logo: " + e.toString() };
  }
}

function getAppSettings() {
  try {
    return String(getSettingValue_("APP_LOGO_URL", "") || "").trim();
  } catch (e) {
    return "";
  }
}

function getAttendanceSettings(actor) {
  var requireCheckoutPhoto = getSettingValue_("REQUIRE_PHOTO_PULANG", "TIDAK") === "YA";
  var checkoutMessage = getSettingValue_("CHECKOUT_MESSAGE", "Terima kasih, hati-hati di perjalanan!");
  var userPhotoRequired = false;
  if (actor) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var kar = ss.getSheetByName("Karyawan");
    if (kar) {
      var rows = kar.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(actor.id)) {
          userPhotoRequired = String(rows[i][8] || "TIDAK").toUpperCase() === "YA";
          break;
        }
      }
    }
  }
  return {
    photoRequired: userPhotoRequired,
    requirePhotoPulang: requireCheckoutPhoto,
    checkoutMessage: checkoutMessage
  };
}

function saveAttendanceSettings(payload, actor) {
  if (payload.checkoutMessage !== undefined) {
    setSettingValue_("CHECKOUT_MESSAGE", String(payload.checkoutMessage).trim());
  }
  if (payload.requirePhotoPulang !== undefined) {
    setSettingValue_("REQUIRE_PHOTO_PULANG", payload.requirePhotoPulang ? "YA" : "TIDAK");
  }
  return { success: true, message: "Pengaturan absensi berhasil disimpan!" };
}

// --- SIMPAN & BACA FOTO ABSENSI GOOGLE DRIVE ---
function saveAttendancePhoto_(base64DataUrl, actor, tipe, now) {
  try {
    var parts = String(base64DataUrl).split(",");
    if (parts.length < 2) return { fileId: "", fileUrl: "" };
    var mimeMatch = parts[0].match(/:(.*?);/);
    var mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
    var bytes = Utilities.base64Decode(parts[1]);

    var rootFolderName = "Foto_Absensi_Gravion";
    var rootFolders = DriveApp.getFoldersByName(rootFolderName);
    var rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder(rootFolderName);

    var monthFolderName = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM");
    var subFolders = rootFolder.getFoldersByName(monthFolderName);
    var targetFolder = subFolders.hasNext() ? subFolders.next() : rootFolder.createFolder(monthFolderName);

    var timeStamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
    var cleanName = String(actor.nama || actor.id).replace(/[^a-zA-Z0-9]/g, "_");
    var fileName = timeStamp + "_" + tipe + "_" + cleanName + ".jpg";

    var blob = Utilities.newBlob(bytes, mimeType, fileName);
    var file = targetFolder.createFile(blob);
    return { fileId: file.getId(), fileUrl: file.getUrl() };
  } catch (e) {
    Logger.log("Gagal simpan foto Drive: " + e.toString());
    return { fileId: "", fileUrl: "" };
  }
}

function getAttendancePhoto(absensiId, actor) {
  if (!actor || String(actor.role || "").toLowerCase() !== "owner") {
    return { success: false, message: "Hanya Owner yang dapat melihat foto absensi." };
  }
  var schema = ensureAttendanceSchema_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi");
  if (!sheet) return { success: false, message: "Sheet Absensi tidak ditemukan." };
  var data = sheet.getDataRange().getValues();
  var colFileId = headerCol_(schema.headers, "Drive_File_ID") - 1;
  var colLinkUrl = headerCol_(schema.headers, "Link_Foto_Drive") - 1;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(absensiId).trim()) {
      var rawVal = String(data[i][colFileId] || "").trim() || String(data[i][colLinkUrl] || "").trim();
      // Cari di seluruh kolom baris tersebut jika masih tersimpan di kolom lain
      if (!rawVal) {
        for (var c = 15; c < data[i].length; c++) {
          var cell = String(data[i][c] || "").trim();
          if (cell.indexOf("drive.google.com") !== -1 || /^[a-zA-Z0-9_-]{25,}$/.test(cell)) {
            rawVal = cell;
            break;
          }
        }
      }
      if (!rawVal) return { success: false, message: "Absensi ini tidak memiliki foto." };

      // Ekstrak File ID murni walaupun yang tersimpan berupa URL penuh
      var fileId = rawVal;
      var matchUrl = rawVal.match(/\/d\/([a-zA-Z0-9_-]+)/) || rawVal.match(/[?&]id=([a-zA-Z0-9_-]+)/);
      if (matchUrl && matchUrl[1]) fileId = matchUrl[1];

      try {
        var file = DriveApp.getFileById(fileId);
        var blob = file.getBlob();
        return {
          success: true,
          mimeType: blob.getContentType(),
          data: Utilities.base64Encode(blob.getBytes()),
          fileUrl: file.getUrl()
        };
      } catch (e) {
        return { success: false, message: "Gagal mengambil file dari Drive: " + e.message };
      }
    }
  }
  return { success: false, message: "Data absensi tidak ditemukan." };
}

function overrideAttendanceStatus(payload, sessionOrActor) {
  // Mendukung dua jalur pemanggilan:
  // 1) google.script.run mengirim token string.
  // 2) doPost sudah memvalidasi token dan mengirim objek actor.
  var actor = (sessionOrActor && typeof sessionOrActor === "object" && sessionOrActor.id)
    ? sessionOrActor
    : getSessionUser_(sessionOrActor);
  if (!actor) return { success: false, code: "SESSION_EXPIRED", message: "Sesi berakhir. Silakan login kembali." };
  var actorRole = String(actor.role || "").toLowerCase();
  if (["owner", "admin"].indexOf(actorRole) === -1) {
    return { success: false, message: "Akses ditolak. Hanya Admin atau Owner yang dapat mengubah status ALFA." };
  }
  var reason = String(payload.reason || "").trim();
  if (!reason) return { success: false, message: "Alasan perubahan wajib diisi." };

  var schema = ensureAttendanceSchema_();
  var data = schema.sheet.getDataRange().getValues();
  var colId = headerCol_(schema.headers, "ID_Absensi");
  var colStatus = headerCol_(schema.headers, "Status_Absensi");
  var colAlasan = headerCol_(schema.headers, "Alasan_Status");
  var colStatusAsli = headerCol_(schema.headers, "Status_Asli");
  var colDiubahOleh = headerCol_(schema.headers, "Diubah_Oleh");
  var colWaktuDiubah = headerCol_(schema.headers, "Waktu_Diubah");

  var newStatus = String(payload.status || "ALFA").trim().toUpperCase();
  if (["HADIR", "ALFA"].indexOf(newStatus) === -1) {
    return { success: false, message: "Status tujuan tidak valid." };
  }

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colId - 1]) === String(payload.absensiId)) {
      if (actorRole === "admin" && String(data[i][6]) !== String(actor.cabangId)) {
        return { success: false, message: "Admin hanya dapat mengubah status absensi karyawan di cabangnya." };
      }
      var oldStatus = String(data[i][colStatus - 1] || "HADIR");
      if (!data[i][colStatusAsli - 1]) {
        schema.sheet.getRange(i + 1, colStatusAsli).setValue(oldStatus);
      }
      schema.sheet.getRange(i + 1, colStatus).setValue(newStatus);
      schema.sheet.getRange(i + 1, colAlasan).setValue(reason);
      schema.sheet.getRange(i + 1, colDiubahOleh).setValue(actor.nama + " (" + actor.id + ")");
      schema.sheet.getRange(i + 1, colWaktuDiubah).setValue(new Date());

      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var audit = ss.getSheetByName("Audit_Absensi");
      if (!audit) {
        audit = ss.insertSheet("Audit_Absensi");
        audit.appendRow(["ID_Absensi", "Status_Sebelumnya", "Status_Baru", "Alasan", "Diubah_Oleh", "Waktu"]);
      }
      audit.appendRow([payload.absensiId, oldStatus, newStatus, reason, actor.nama + " (" + actor.id + ")", new Date()]);
      return { success: true, message: "Status absensi berhasil diperbarui menjadi " + newStatus };
    }
  }
  return { success: false, message: "Data absensi tidak ditemukan." };
}
function saveAttendanceNote(payload, actor) {
  var schema = ensureAttendanceSchema_();
  var data = schema.sheet.getDataRange().getValues();
  var colId = headerCol_(schema.headers, "ID_Absensi");
  var colCatatan = headerCol_(schema.headers, "Catatan");
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colId - 1]) === String(payload.absensiId)) {
      if (actor && String(actor.role).toLowerCase() === "admin" &&
          String(data[i][6]) !== String(actor.cabangId)) {
        return { success: false, message: "Admin hanya dapat mengubah catatan absensi cabangnya." };
      }
      schema.sheet.getRange(i + 1, colCatatan).setValue(String(payload.note || "").trim());
      return { success: true, message: "Catatan berhasil disimpan." };
    }
  }
  return { success: false, message: "Data absensi tidak ditemukan." };
}

function testDrivePermission() {
  var folders = DriveApp.getFoldersByName("Foto_Absensi_Gravion");
  var f = folders.hasNext() ? folders.next() : DriveApp.createFolder("Foto_Absensi_Gravion");
  Logger.log("Folder Drive OK: " + f.getUrl());
}