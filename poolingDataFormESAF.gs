/**
 * ============================================================================
 *  POOLING DATA MAIN DEALER - FORM ESAF (pooling-data-esaf)
 * ============================================================================
 *  Versi untuk Google Form yang SUDAH JADI (tidak membuat form baru).
 *  Semua nama fungsi & variabel diberi akhiran "ESAF" agar TIDAK menimpa
 *  script lama (poolingDataMD.gs) meski berada di project Apps Script yang sama.
 *
 *  Alur:
 *   - File Excel di-upload lewat Google Form (pertanyaan File upload).
 *   - Google menaruh file di folder bawaan: "<Judul Form> (File responses)".
 *   - Saat ada submit, trigger onFormSubmitESAF otomatis:
 *       1. Rename file  -> KODE_YYYYMMDD_HHMMSS(.ext)
 *       2. Pindahkan ke subfolder milik Main Dealer ybs (di dalam folder induk).
 *       3. Catat ke sheet "Log Pooling ESAF" (waktu, MD, email, file, link).
 *
 *  CARA PAKAI (cukup SEKALI):
 *   1. Buka Form target > menu ⋮ > Script editor (atau project standalone).
 *   2. Tempel file ini, Save.
 *   3. Jalankan fungsi  setupPoolingESAF()  lalu beri izin akses.
 *      -> membuat 29 subfolder MD, menyiapkan spreadsheet Log, memasang trigger.
 *      -> lihat URL hasil di View > Logs (Ctrl+Enter).
 *   4. (Opsional) Jika sudah ada file lama yang belum tertata, jalankan
 *      reprocessAllESAF() untuk memproses ulang semua response lama.
 *
 *  Timezone: Asia/Jakarta (WIB).
 * ============================================================================
 */

// ------------------------------- KONFIGURASI --------------------------------

var ESAF_TIMEZONE = "Asia/Jakarta";

// ID Form yang sudah jadi.
var ESAF_FORM_ID = "1tygQP8n0o_byeb_fCs1gReqaiqgmSQT73gwK6gj_rQ0";

// Folder induk = folder bawaan tempat file upload Form mendarat.
// 29 subfolder MD akan dibuat DI DALAM folder ini.
var ESAF_PARENT_FOLDER_NAME = "Submit Form Excel Survey Frame (File responses)";

// Judul pertanyaan dropdown MD (hanya untuk referensi; proses tetap pakai tipe item).
var ESAF_DROPDOWN_TITLE = "Main Dealer";

// Nama sheet log untuk tim MQC (dibuat di spreadsheet Responses form).
var ESAF_LOG_SHEET_NAME = "Log Pooling ESAF";

// Daftar 29 Main Dealer (format "KODE - Nama"), sumber: poolingDataMD.gs
var ESAF_MAIN_DEALERS = [
  "B10 - PT Indako Trading Co.",
  "B3Z - PT Capella Dinamik Nusantara - Aceh",
  "C10 - PT Menara Agung",
  "C3Z - PT Hayati Pratama Mandiri",
  "D2Z - PT Capella Dinamik Nusantara - Riau Daratan",
  "D3Z - PT Capella Dinamik Nusantara - Riau Kepulauan",
  "E20 - PT Sinar Sentosa Primatama",
  "G01 - Astra Motor Sumsel",
  "G02 - Astra Motor Bengkulu",
  "G5Z - PT Asia Surya Perkasa",
  "H2Z - PT Tunas Dwipa Matra",
  "I01 - Astra Motor Jakarta",
  "I3Z - PT Wahana Makmur Sejati",
  "J10 - PT Daya Adicipta Motora",
  "J20 - PT Mitra Sendang Kemakmuran",
  "K0Z - Astra Motor Jateng",
  "L01 - Astra Motor Yogyakarta",
  "M2Z - PT Mitra Pinasthika Mulia - Surabaya",
  "M3Z - PT Mitra Pinasthika Mulia - Malang",
  "N01 - Astra Motor Bali",
  "N02 - Astra Motor NTB",
  "Q01 - Astra Motor Kalbar",
  "R4Z - Astra Motor Kaltim 1",
  "R5Z - Astra Motor Kaltim 2",
  "T10 - PT Trio Motor",
  "U10 - PT Daya Adicipta Wisesa",
  "V2Z - PT Anugerah Perdana",
  "W01 - Astra Motor Sulsel",
  "Z11 - Astra Motor Papua"
];

// Script Properties (agar setup idempotent / aman diulang).
var ESAF_PROP_PARENT_FOLDER_ID = "ESAF_PARENT_FOLDER_ID";
var ESAF_PROP_LOG_SS_ID        = "ESAF_LOG_SS_ID";
var ESAF_PROP_DEALER_MAP       = "ESAF_DEALER_FOLDER_MAP";

// ------------------------------- SETUP UTAMA --------------------------------

/**
 * Jalankan SEKALI. Menyiapkan folder, spreadsheet log, dan trigger.
 * Aman dijalankan ulang (tidak menggandakan folder/trigger).
 */
function setupPoolingESAF() {
  var props = PropertiesService.getScriptProperties();
  var form  = FormApp.openById(ESAF_FORM_ID);

  // 1) Folder induk (folder bawaan "File responses").
  var parentFolder = resolveParentFolderESAF_();
  props.setProperty(ESAF_PROP_PARENT_FOLDER_ID, parentFolder.getId());

  // 2) 29 subfolder MD di dalam folder induk + peta kode -> folderId.
  var dealerMap = {};
  for (var i = 0; i < ESAF_MAIN_DEALERS.length; i++) {
    var full = ESAF_MAIN_DEALERS[i];
    var code = getCodeESAF_(full);
    var folder = getOrCreateChildFolderESAF_(parentFolder, full);
    dealerMap[code] = folder.getId();
  }
  props.setProperty(ESAF_PROP_DEALER_MAP, JSON.stringify(dealerMap));

  // 3) Spreadsheet Responses + sheet Log untuk MQC.
  var ss = getOrCreateResponseSpreadsheetESAF_(form);
  props.setProperty(ESAF_PROP_LOG_SS_ID, ss.getId());
  ensureLogSheetESAF_(ss);

  // 4) Trigger onFormSubmit.
  ensureFormSubmitTriggerESAF_(form);

  // 5) Ringkasan.
  Logger.log("============== SETUP POOLING ESAF SELESAI ==============");
  Logger.log("Form (EDIT)      : " + form.getEditUrl());
  Logger.log("Form (ISI/SHARE) : " + form.getPublishedUrl());
  Logger.log("Folder induk     : " + parentFolder.getName());
  Logger.log("Folder induk URL : " + parentFolder.getUrl());
  Logger.log("Subfolder MD     : " + ESAF_MAIN_DEALERS.length + " folder dibuat/diverifikasi");
  Logger.log("Spreadsheet Log  : " + ss.getUrl());
  Logger.log("Sheet Log        : " + ESAF_LOG_SHEET_NAME);
  Logger.log("Trigger          : onFormSubmitESAF (aktif saat ada submission baru)");
  Logger.log("========================================================");
}

/**
 * Tampilkan konfigurasi & URL yang sudah tersimpan (tanpa mengubah apa pun).
 */
function showConfigESAF() {
  var props = PropertiesService.getScriptProperties();
  var form = FormApp.openById(ESAF_FORM_ID);
  Logger.log("Form (EDIT)     : " + form.getEditUrl());
  Logger.log("Parent folder ID: " + props.getProperty(ESAF_PROP_PARENT_FOLDER_ID));
  Logger.log("Log SS ID       : " + props.getProperty(ESAF_PROP_LOG_SS_ID));
  Logger.log("Dealer map      : " + props.getProperty(ESAF_PROP_DEALER_MAP));
}

// ------------------------------ FOLDER INDUK --------------------------------

/**
 * Temukan folder induk (folder bawaan "File responses") berdasarkan nama.
 * Jika sudah pernah disimpan ID-nya, pakai itu. Jika tidak ketemu, buat baru.
 */
function resolveParentFolderESAF_() {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(ESAF_PROP_PARENT_FOLDER_ID);
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (e) {}
  }

  var it = DriveApp.getFoldersByName(ESAF_PARENT_FOLDER_NAME);
  var found = null;
  var count = 0;
  while (it.hasNext()) { found = it.next(); count++; }
  if (count > 1) {
    Logger.log("PERINGATAN: ada " + count + " folder bernama '" + ESAF_PARENT_FOLDER_NAME +
               "'. Dipakai yang terakhir ditemukan. Sebaiknya set manual ID-nya bila salah.");
  }
  if (found) return found;

  Logger.log("Folder '" + ESAF_PARENT_FOLDER_NAME + "' tidak ditemukan; membuat folder baru.");
  return DriveApp.createFolder(ESAF_PARENT_FOLDER_NAME);
}

// ---------------------------- SPREADSHEET LOG -------------------------------

function getOrCreateResponseSpreadsheetESAF_(form) {
  var destId = null;
  try { destId = form.getDestinationId(); } catch (e) {}
  if (destId) {
    try { return SpreadsheetApp.openById(destId); } catch (e2) {}
  }
  var ss = SpreadsheetApp.create("Respons - Pooling Data ESAF");
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  return SpreadsheetApp.openById(ss.getId());
}

function ensureLogSheetESAF_(ss) {
  var sheet = ss.getSheetByName(ESAF_LOG_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(ESAF_LOG_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "No", "Waktu Kirim (WIB)", "Kode MD", "Nama Main Dealer",
      "Email Pengirim", "Nama File Asli", "Nama File Baru",
      "Folder MD", "Link File", "Status"
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 10).setFontWeight("bold");
  }
  return sheet;
}

function ensureFormSubmitTriggerESAF_(form) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "onFormSubmitESAF") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("onFormSubmitESAF")
    .forForm(form)
    .onFormSubmit()
    .create();
}

// --------------------------- HANDLER SUBMIT FORM ----------------------------

/**
 * Dipanggil otomatis setiap ada submission baru.
 */
function onFormSubmitESAF(e) {
  try {
    var logSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty(ESAF_PROP_LOG_SS_ID));
    var logSheet = ensureLogSheetESAF_(logSS);
    processResponseESAF_(e.response, logSheet, false);
  } catch (err) {
    Logger.log("onFormSubmitESAF error: " + err.message);
  }
}

/**
 * Inti pemrosesan satu response: rename + pindah file + tulis log.
 * @param skipExisting true -> lewati file yang sudah ada di folder MD tujuan
 *                     (dipakai saat reprocessAllESAF agar tidak dobel).
 * @return jumlah file yang diproses pada response ini.
 */
function processResponseESAF_(resp, logSheet, skipExisting) {
  var timestamp = resp.getTimestamp();
  var email = "";
  try { email = resp.getRespondentEmail() || ""; } catch (err) {}

  var dealerFull = "";
  var mdFound = false;
  var fileIds = [];
  var items = resp.getItemResponses();
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    var item = it.getItem();
    var type = item.getType();

    // Dropdown Main Dealer HARUS dicocokkan berdasarkan JUDUL pertanyaan.
    // Form ini punya beberapa dropdown lain (mis. "Type Motor", "Jenis Rangka"),
    // jadi kalau hanya cek tipe LIST, dropdown terakhir ("Jenis Rangka" = eSAF)
    // akan menimpa nilai Main Dealer -> kode MD & folder jadi salah.
    if (type === FormApp.ItemType.LIST &&
        item.getTitle().trim().toLowerCase() === ESAF_DROPDOWN_TITLE.toLowerCase()) {
      dealerFull = String(it.getResponse() || "").trim();
      mdFound = true;
    } else if (type === FormApp.ItemType.FILE_UPLOAD) {
      var r = it.getResponse();
      if (r && r.length) fileIds = fileIds.concat(r);
    }
  }

  if (!mdFound) {
    Logger.log("PERINGATAN: pertanyaan dropdown '" + ESAF_DROPDOWN_TITLE +
      "' tidak ditemukan pada response ini. Periksa judul pertanyaan Main Dealer di form " +
      "(atau sesuaikan ESAF_DROPDOWN_TITLE).");
  }

  var code = getCodeESAF_(dealerFull) || "TANPA_MD";
  var dealerFolder = getDealerFolderESAF_(code, dealerFull);
  var dateStr  = Utilities.formatDate(timestamp, ESAF_TIMEZONE, "yyyyMMdd_HHmmss");
  var waktuStr = Utilities.formatDate(timestamp, ESAF_TIMEZONE, "yyyy-MM-dd HH:mm:ss");

  if (!fileIds.length) {
    if (!skipExisting) {
      appendLogESAF_(logSheet, waktuStr, code, dealerFull, email, "", "",
                     dealerFolder.getName(), "", "Tidak ada file ter-upload");
    }
    return 0;
  }

  var processed = 0;
  for (var f = 0; f < fileIds.length; f++) {
    var status = "OK";
    var newName = "";
    var fileUrl = "";
    var origName = "";
    try {
      var file = DriveApp.getFileById(fileIds[f]);

      if (skipExisting && isFileInFolderESAF_(file, dealerFolder)) {
        continue;
      }

      origName = file.getName();
      var ext = getExtensionESAF_(origName);
      var suffix = (fileIds.length > 1) ? ("_" + pad2ESAF_(f + 1)) : "";
      newName = code + "_" + dateStr + suffix + (ext ? ("." + ext) : "");

      file.setName(newName);
      file.moveTo(dealerFolder);
      fileUrl = file.getUrl();
      processed++;
    } catch (err2) {
      status = "ERROR: " + err2.message;
    }
    appendLogESAF_(logSheet, waktuStr, code, dealerFull, email, origName, newName,
                   dealerFolder.getName(), fileUrl, status);
  }
  return processed;
}

// ------------------------------- BACKFILL -----------------------------------

/**
 * Proses ulang SEMUA response yang sudah ada. Aman: file yang sudah berada di
 * folder MD tujuan akan dilewati (tidak dobel).
 */
function reprocessAllESAF() {
  var props = PropertiesService.getScriptProperties();
  var form = FormApp.openById(ESAF_FORM_ID);
  var logSS = SpreadsheetApp.openById(props.getProperty(ESAF_PROP_LOG_SS_ID));
  var logSheet = ensureLogSheetESAF_(logSS);

  var responses = form.getResponses();
  var total = 0;
  for (var i = 0; i < responses.length; i++) {
    total += processResponseESAF_(responses[i], logSheet, true);
  }
  Logger.log("Reprocess ESAF selesai. File baru diproses: " + total);
}

// -------------------------------- HELPER ------------------------------------

/** Ambil kode MD dari "KODE - Nama" -> "KODE". */
function getCodeESAF_(fullName) {
  if (!fullName) return "";
  return String(fullName).split(" - ")[0].trim();
}

function getExtensionESAF_(name) {
  var idx = name.lastIndexOf(".");
  if (idx <= 0) return "";
  return name.substring(idx + 1);
}

function pad2ESAF_(n) { return (n < 10 ? "0" : "") + n; }

function getOrCreateChildFolderESAF_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

/** Cari folder MD dari peta; fallback buat baru (termasuk MD tak dikenal). */
function getDealerFolderESAF_(code, dealerFull) {
  var props = PropertiesService.getScriptProperties();
  var parent = DriveApp.getFolderById(props.getProperty(ESAF_PROP_PARENT_FOLDER_ID));
  var map = {};
  try { map = JSON.parse(props.getProperty(ESAF_PROP_DEALER_MAP) || "{}"); } catch (e) {}

  if (map[code]) {
    try { return DriveApp.getFolderById(map[code]); } catch (e2) {}
  }

  var name;
  if (code === "TANPA_MD") {
    name = "_TANPA_MD";
  } else if (dealerFull && dealerFull.indexOf(code) === 0) {
    name = dealerFull;            // "KODE - Nama"
  } else {
    name = code;
  }

  var folder = getOrCreateChildFolderESAF_(parent, name);
  map[code] = folder.getId();
  props.setProperty(ESAF_PROP_DEALER_MAP, JSON.stringify(map));
  return folder;
}

function isFileInFolderESAF_(file, folder) {
  var parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === folder.getId()) return true;
  }
  return false;
}

function appendLogESAF_(sheet, waktu, code, dealerFull, email, origName, newName,
                        folderName, url, status) {
  var no = sheet.getLastRow(); // header di baris 1 -> data pertama bernomor 1
  sheet.appendRow([no, waktu, code, dealerFull, email, origName, newName,
                   folderName, url, status]);
}
