/* ============================================================
   SYNC: "Master Combine" (Master Verifikasi Video LCR)
          ->  "Data Mentah All" ([LIVE] Dashboard AMORE - For AHM)
   ------------------------------------------------------------
   Script BARU & mandiri (tidak bergantung pada otomasi_amore.gs
   atau fixStatusAHASS.gs). Tugasnya: menarik baris baru dari
   sheet "Master Combine" di spreadsheet Master, lalu meng-append
   ke sheet "Data Mentah All" di spreadsheet AHM dengan transformasi
   kolom yang sama seperti data historis.

   Penyebab data berhenti (diagnosa): proses append dari Master
   Combine ke Data Mentah All tidak berjalan lagi sejak ~2 Sep 2025
   (trigger otomasi lama mati / error), sementara Master Combine
   terus bertambah. Script ini menggantikan proses append tsb.

   Pemetaan kolom (Master Combine -> Data Mentah All):
     A Timestamp            <- MC A (Timestamp)
     B Main Dealer          <- lookup "Database MD" dari kode MD
                               yang ada di No. Claim (BU/<KODE>/...)
     C No. Rangka           <- MC B (No. Rangka)
     D Proses Flintkote     <- MC E
     E Proses Regulator     <- MC F
     F Proses Timer         <- MC G
     G Marking garis selang <- MC H
     H Marking Frame Body   <- MC I
     I Catatan Tambahan     <- MC J
     J Status AHASS         <- diturunkan (semua proses OK -> OK, else NG)
     K No Claim             <- MC C
     L No AHASS             <- (dikosongkan, sama seperti data historis)
     M (spacer)             <- kosong
     N Day                  <- tanggal dari Timestamp
     O Month                <- bulan dari Timestamp
   ============================================================ */

// ---- Konfigurasi ----
var MASTER_SS_ID   = "1xVkuqRoLhsP4BpfifurvV4zxeIDXIHCsZ3wdSmxDuig"; // Master Verifikasi Video LCR
var MASTER_SHEET   = "Master Combine";

var AHM_SS_ID      = "1JzPicTYV2iBnVpS-Lal1ZZ4IfaJARj9_fb6nIlEm42I"; // [LIVE] Dashboard AMORE - For AHM
var TARGET_SHEET   = "Data Mentah All";
var DBMD_SHEET     = "Database MD";

// Jumlah kolom yang ditulis ke Data Mentah All (A:O = 15).
var TARGET_COLS = 15;

// Aturan OK per kolom proses (kode angka di depan "NN - ...").
// Sumber kebenaran: OK_CODE_PREFIX pada data-loader.js dashboard.
//   Flintkote=1, Regulator=23, Timer=1, Marking Selang=1, Marking FB=1
// Urutan sesuai kolom di Master Combine: E,F,G,H,I (index 4..8).
var OK_CODES = ["1", "23", "1", "1", "1"];

/**
 * Fungsi utama. Jalankan manual atau lewat trigger.
 */
function syncMasterCombineToDataMentahAll() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log("Eksekusi lain sedang berjalan. Batal.");
    return;
  }

  try {
    var masterSS = SpreadsheetApp.openById(MASTER_SS_ID);
    var masterSheet = masterSS.getSheetByName(MASTER_SHEET);
    if (!masterSheet) throw new Error('Sheet "' + MASTER_SHEET + '" tidak ditemukan di spreadsheet Master.');

    var ahmSS = SpreadsheetApp.openById(AHM_SS_ID);
    var target = ahmSS.getSheetByName(TARGET_SHEET);
    if (!target) throw new Error('Sheet "' + TARGET_SHEET + '" tidak ditemukan di spreadsheet AHM.');

    // 1) Peta kode MD -> nama lengkap Main Dealer
    var mdMap = buildMdMap(ahmSS);

    // 2) Baca Master Combine (pakai display values agar timestamp berupa teks konsisten)
    var mLastRow = masterSheet.getLastRow();
    if (mLastRow < 1) { Logger.log("Master Combine kosong."); return; }
    var mData = masterSheet.getRange(1, 1, mLastRow, 10).getDisplayValues(); // A:J

    // 3) Kumpulkan kunci baris yang SUDAH ada di Data Mentah All (Timestamp||No.Rangka)
    var tLastRow = target.getLastRow();
    var existingKeys = {};
    if (tLastRow >= 2) {
      // Ambil kolom A (timestamp, idx 0) dan C (rangka, idx 2)
      var existing = target.getRange(2, 1, tLastRow - 1, 3).getDisplayValues();
      for (var i = 0; i < existing.length; i++) {
        var k = rowKey(existing[i][0], existing[i][2]);
        if (k) existingKeys[k] = true;
      }
    }

    // 4) Bangun baris baru yang belum ada
    var newRows = [];
    var unknownMd = {};
    for (var r = 0; r < mData.length; r++) {
      var mc = mData[r];
      var ts = (mc[0] || "").toString().trim();
      var rangka = (mc[1] || "").toString().trim();
      if (!ts || !rangka) continue; // lewati baris kosong / tanpa rangka

      var key = rowKey(ts, rangka);
      if (existingKeys[key]) continue; // sudah ada
      existingKeys[key] = true;        // cegah duplikat dalam batch yang sama

      var noClaim = (mc[2] || "").toString().trim();
      var mdCode = extractMdCode(noClaim);
      var mainDealer = mdMap[mdCode] || mdCode; // fallback ke kode mentah bila tak ketemu
      if (mdCode && !mdMap[mdCode]) unknownMd[mdCode] = true;

      var flintkote    = (mc[4] || "").toString();
      var regulator    = (mc[5] || "").toString();
      var timer        = (mc[6] || "").toString();
      var markingSelang= (mc[7] || "").toString();
      var markingFB    = (mc[8] || "").toString();
      var catatan      = (mc[9] || "").toString();

      var status = deriveStatus([flintkote, regulator, timer, markingSelang, markingFB]);
      var dm = parseDayMonth(ts);

      newRows.push([
        ts,            // A Timestamp
        mainDealer,    // B Main Dealer
        rangka,        // C No. Rangka
        flintkote,     // D Proses Aplikasi Flintkote
        regulator,     // E Proses Setting Regulator
        timer,         // F Proses Timer
        markingSelang, // G Marking garis pada selang
        markingFB,     // H Proses Marking Frame Body
        catatan,       // I Catatan Tambahan
        status,        // J Status AHASS
        noClaim,       // K No Claim
        "",            // L No AHASS (dikosongkan, mengikuti data historis)
        "",            // M spacer
        dm.day,        // N Day
        dm.month       // O Month
      ]);
    }

    if (newRows.length === 0) {
      Logger.log("Tidak ada baris baru untuk ditambahkan.");
      return;
    }

    // 5) Pastikan kapasitas baris cukup, lalu tulis sekaligus
    var startRow = target.getLastRow() + 1;
    var needRows = startRow + newRows.length - 1;
    if (needRows > target.getMaxRows()) {
      target.insertRowsAfter(target.getMaxRows(), needRows - target.getMaxRows());
    }
    // Paksa kolom A (Timestamp) sebagai teks agar string tidak di-parse ulang
    // menjadi Date (bisa mengubah format & merusak dedup pada run berikutnya),
    // konsisten dengan data historis yang tersimpan sebagai teks.
    target.getRange(startRow, 1, newRows.length, 1).setNumberFormat("@");
    target.getRange(startRow, 1, newRows.length, TARGET_COLS).setValues(newRows);

    Logger.log(newRows.length + " baris baru ditambahkan ke \"" + TARGET_SHEET + "\" (mulai baris " + startRow + ").");
    var unknownCodes = Object.keys(unknownMd);
    if (unknownCodes.length) {
      Logger.log("Catatan: kode MD tidak ada di Database MD -> " + unknownCodes.join(", "));
    }
  } catch (err) {
    Logger.log("ERROR syncMasterCombineToDataMentahAll: " + err.message);
    throw err; // agar tercatat sebagai gagal di Executions
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------
// Helper
// ------------------------------------------------------------

/** Peta kode MD -> "KODE - Nama Main Dealer" dari sheet Database MD. */
function buildMdMap(ahmSS) {
  var map = {};
  var sheet = ahmSS.getSheetByName(DBMD_SHEET);
  if (!sheet) return map;
  var last = sheet.getLastRow();
  if (last < 2) return map;
  var vals = sheet.getRange(2, 1, last - 1, 2).getValues(); // A=kode, B=nama lengkap
  for (var i = 0; i < vals.length; i++) {
    var code = (vals[i][0] || "").toString().trim().toUpperCase();
    var name = (vals[i][1] || "").toString().trim();
    if (code && name) map[code] = name;
  }
  return map;
}

/** Ambil kode MD dari No. Claim "BU/<KODE>/....". */
function extractMdCode(noClaim) {
  if (!noClaim) return "";
  var parts = noClaim.split("/");
  if (parts.length >= 2) return parts[1].toString().trim().toUpperCase();
  return "";
}

/** Kunci dedup: Timestamp||No.Rangka (dinormalisasi). */
function rowKey(ts, rangka) {
  var t = (ts || "").toString().trim();
  var r = (rangka || "").toString().trim().toUpperCase();
  if (!t && !r) return "";
  return t + "||" + r;
}

/** Status AHASS: OK bila SEMUA proses sesuai kode OK-nya, selain itu NG. */
function deriveStatus(procVals) {
  for (var i = 0; i < OK_CODES.length; i++) {
    var m = (procVals[i] || "").toString().match(/^(\d+)\s*-\s*/);
    var code = m ? m[1] : null;
    if (code !== OK_CODES[i]) return "NG";
  }
  return "OK";
}

/**
 * Pecah Day & Month dari string timestamp.
 * Mendukung "M/D/YYYY ..." (format Master Combine) dan ISO "YYYY-MM-DD".
 */
function parseDayMonth(ts) {
  var s = (ts || "").toString().trim();
  var firstToken = s.split(" ")[0];
  // ISO: YYYY-MM-DD
  var iso = firstToken.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) return { month: Number(iso[2]), day: Number(iso[3]) };
  // M/D/YYYY
  var slash = firstToken.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (slash) return { month: Number(slash[1]), day: Number(slash[2]) };
  // Fallback: coba Date
  var d = new Date(s);
  if (!isNaN(d.getTime())) return { month: d.getMonth() + 1, day: d.getDate() };
  return { month: "", day: "" };
}

// ------------------------------------------------------------
// Trigger: jalankan otomatis tiap 5 menit.
// Jalankan createSyncMasterTrigger() SEKALI untuk aktivasi.
// ------------------------------------------------------------
function createSyncMasterTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "syncMasterCombineToDataMentahAll") {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger("syncMasterCombineToDataMentahAll")
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log("Trigger sync setiap 5 menit berhasil dipasang.");
}
