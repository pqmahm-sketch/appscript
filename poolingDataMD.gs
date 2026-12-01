/**
 * ============================================================================
 *  POOLING DATA MAIN DEALER  (pooling-data-esaf)
 * ============================================================================
 *  Tujuan:
 *   - Mengumpulkan file Excel dari 29 Main Dealer via Google Form (file upload).
 *   - Saat file masuk ke folder upload bawaan Form, otomatis:
 *       1. Di-rename dengan format standar: KODE_YYYYMMDD_HHMMSS(.ext)
 *       2. Dipindahkan ke folder milik masing-masing Main Dealer.
 *       3. Dicatat ke sheet "Log Pooling" (siapa, kapan, file apa, link)
 *          supaya tim MQC cukup buka satu sheet untuk identifikasi semua.
 *
 *  CARA PAKAI (cukup SEKALI):
 *   1. Jalankan fungsi  setup()
 *        -> membuat Form, folder induk + 29 subfolder MD, spreadsheet respons,
 *           sheet Log, dan trigger onFormSubmit.
 *        -> lihat hasil URL di menu "Execution log" (Ctrl+Enter).
 *   2. Buka Form (URL edit dari log), lalu TAMBAHKAN SATU pertanyaan
 *      bertipe "File upload" secara MANUAL:
 *        - Judul              : "Upload File Excel"
 *        - Wajib diisi        : ON
 *        - Jumlah file maks    : sesuai kebutuhan (mis. 1-5)
 *        - Jenis file (opsional): Spreadsheet / .xlsx
 *      CATATAN: pertanyaan "File upload" TIDAK BISA dibuat lewat Apps Script
 *      (batasan resmi Google) — hanya langkah inilah yang manual.
 *   3. Bagikan link Form (form.getPublishedUrl()) ke 29 Main Dealer. Selesai.
 *
 *  Timezone diset ke Asia/Jakarta (WIB).
 * ============================================================================
 */

// ------------------------------- KONFIGURASI --------------------------------

var TIMEZONE = "Asia/Jakarta";

var ROOT_FOLDER_NAME = "Pooling Data Main Dealer";
var FORM_TITLE       = "Pengumpulan Data Excel - Main Dealer";
var FORM_DESCRIPTION =
  "Form pengumpulan file Excel dari Main Dealer.\n" +
  "1) Pilih nama Main Dealer Anda.\n" +
  "2) Upload file Excel.\n" +
  "Tanggal & jam pengiriman tercatat otomatis oleh sistem.";
var DROPDOWN_TITLE    = "Nama Main Dealer";
var FILE_UPLOAD_TITLE = "Upload File Excel";   // <-- ditambahkan manual di UI
var LOG_SHEET_NAME    = "Log Pooling";

// Daftar 29 Main Dealer (format "KODE - Nama"), diambil dari spreadsheet Rekap.
var MAIN_DEALERS = [
  "B10 - PT Indako Trading Co.",
  "B3Z - PT Capella Dinamik Nusantara - Aceh",
  "C10 - PT Menara Agung",
  "C3Z - PT Hayati Pratama Mandiri",
  "D2Z - PT Capella Dinamik Nusantara - Riau Daratan",
  "D3Z - PT Capella Dinamik Nusantara - Riau Kepulauan",
  "E20 - PT Sinar Sentosa Primatama",
  "G01 - Astra Motor Palembang",
  "G02 - Astra Motor Bengkulu",
  "G5Z - PT Asia Surya Perkasa",
  "H2Z - PT Tunas Dwipa Matra",
  "I01 - Astra Motor Jakarta",
  "I3Z - PT Wahana Makmur Sejati",
  "J10 - PT Daya Adicipta Motora",
  "J20 - PT Mitra Sendang Kemakmuran",
  "K0Z - Astra Motor Semarang",
  "L01 - Astra Motor Yogyakarta",
  "M2Z - PT Mitra Pinasthika Mulia - Surabaya",
  "M3Z - PT Mitra Pinasthika Mulia - Malang",
  "N01 - Astra Motor Denpasar",
  "N02 - Astra Motor Mataram",
  "Q01 - Astra Motor Pontianak",
  "R4Z - Astra Motor Balikpapan",
  "R5Z - Astra Motor Samarinda",
  "T10 - PT Trio Motor",
  "U10 - PT Daya Adicipta Wisesa",
  "V2Z - PT Anugerah Perdana",
  "W01 - Astra Motor Makassar",
  "Z11"
];

// Kunci Script Properties (dipakai agar setup bersifat idempotent / aman diulang)
var PROP_ROOT_FOLDER_ID = "ROOT_FOLDER_ID";
var PROP_FORM_ID        = "FORM_ID";
var PROP_LOG_SS_ID      = "LOG_SS_ID";
var PROP_DEALER_MAP     = "DEALER_FOLDER_MAP";

// ------------------------------- SETUP UTAMA --------------------------------

/**
 * Jalankan SEKALI. Membuat seluruh infrastruktur pooling data.
 * Aman dijalankan ulang (tidak menggandakan folder/form/trigger).
 */
function setup() {
  var props = PropertiesService.getScriptProperties();

  // 1) Folder induk
  var rootFolder = getOrCreateRootFolder_();
  props.setProperty(PROP_ROOT_FOLDER_ID, rootFolder.getId());

  // 2) 29 subfolder MD + peta kode -> folderId
  var dealerMap = {};
  for (var i = 0; i < MAIN_DEALERS.length; i++) {
    var full = MAIN_DEALERS[i];
    var code = getCode_(full);
    var folder = getOrCreateChildFolder_(rootFolder, full);
    dealerMap[code] = folder.getId();
  }
  props.setProperty(PROP_DEALER_MAP, JSON.stringify(dealerMap));

  // 3) Google Form (dropdown MD dibuat otomatis; file upload = manual)
  var form = getOrCreateForm_();
  props.setProperty(PROP_FORM_ID, form.getId());

  // 4) Spreadsheet respons + sheet Log untuk MQC
  var ss = getOrCreateResponseSpreadsheet_(form);
  props.setProperty(PROP_LOG_SS_ID, ss.getId());
  ensureLogSheet_(ss);

  // 5) Trigger onFormSubmit
  ensureFormSubmitTrigger_(form);

  // 6) Ringkasan
  Logger.log("================ SETUP SELESAI ================");
  Logger.log("Folder induk     : " + rootFolder.getUrl());
  Logger.log("Form (EDIT)      : " + form.getEditUrl());
  Logger.log("Form (ISI/SHARE) : " + form.getPublishedUrl());
  Logger.log("Spreadsheet Log  : " + ss.getUrl());
  Logger.log("-----------------------------------------------");
  Logger.log(">> LANGKAH MANUAL TERAKHIR:");
  Logger.log(">> Buka Form (EDIT), tambahkan 1 pertanyaan tipe 'File upload'");
  Logger.log(">> berjudul '" + FILE_UPLOAD_TITLE + "', set Wajib = ON.");
  Logger.log("===============================================");
}

// ------------------------------ PEMBUAT FORM --------------------------------

function getOrCreateForm_() {
  var props = PropertiesService.getScriptProperties();
  var existingId = props.getProperty(PROP_FORM_ID);
  if (existingId) {
    try { return FormApp.openById(existingId); } catch (e) {}
  }

  var form = FormApp.create(FORM_TITLE);
  form.setDescription(FORM_DESCRIPTION)
      .setAllowResponseEdits(false)
      .setShowLinkToRespondAgain(true);

  enableEmailCollection_(form); // agar email pengirim ikut tercatat

  // Dropdown Main Dealer (wajib) -> identitas MD dijamin akurat, bukan ketik bebas
  form.addListItem()
      .setTitle(DROPDOWN_TITLE)
      .setHelpText("Pilih Main Dealer Anda.")
      .setRequired(true)
      .setChoiceValues(MAIN_DEALERS);

  return form;
}

/** Mengaktifkan pengumpulan email, kompatibel API lama & baru. */
function enableEmailCollection_(form) {
  try {
    if (FormApp.EmailCollectionType && form.setEmailCollectionType) {
      form.setEmailCollectionType(FormApp.EmailCollectionType.VERIFIED);
      return;
    }
  } catch (e) {}
  try { form.setCollectEmail(true); } catch (e2) {}
}

function getOrCreateResponseSpreadsheet_(form) {
  var destId = null;
  try { destId = form.getDestinationId(); } catch (e) {}
  if (destId) {
    try { return SpreadsheetApp.openById(destId); } catch (e2) {}
  }
  var ss = SpreadsheetApp.create("Respons - " + FORM_TITLE);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  return SpreadsheetApp.openById(ss.getId());
}

function ensureLogSheet_(ss) {
  var sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(LOG_SHEET_NAME);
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

function ensureFormSubmitTrigger_(form) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "onFormSubmit") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("onFormSubmit")
    .forForm(form)
    .onFormSubmit()
    .create();
}

// --------------------------- HANDLER SUBMIT FORM ----------------------------

/**
 * Dipanggil otomatis setiap ada submission baru.
 * e.response = FormResponse (berisi jawaban dropdown + file upload).
 */
function onFormSubmit(e) {
  try {
    var logSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty(PROP_LOG_SS_ID));
    var logSheet = ensureLogSheet_(logSS);
    processResponse_(e.response, logSheet, false);
  } catch (err) {
    Logger.log("onFormSubmit error: " + err.message);
  }
}

/**
 * Inti pemrosesan satu response: rename + pindah file + tulis log.
 * @param skipExisting true -> lewati file yang sudah berada di folder MD
 *                     (dipakai saat reprocessAll untuk backfill, agar tidak dobel).
 * @return jumlah file yang diproses pada response ini.
 */
function processResponse_(resp, logSheet, skipExisting) {
  var timestamp = resp.getTimestamp();
  var email = "";
  try { email = resp.getRespondentEmail() || ""; } catch (err) {}

  // Ambil jawaban dropdown MD dan daftar fileId dari pertanyaan file upload
  var dealerFull = "";
  var fileIds = [];
  var items = resp.getItemResponses();
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    var type = it.getItem().getType();
    if (type === FormApp.ItemType.LIST) {
      dealerFull = String(it.getResponse() || "").trim();
    } else if (type === FormApp.ItemType.FILE_UPLOAD) {
      var r = it.getResponse();
      if (r && r.length) fileIds = fileIds.concat(r);
    }
  }

  var code = getCode_(dealerFull) || "TANPA_MD";
  var dealerFolder = getDealerFolder_(code, dealerFull);
  var dateStr  = Utilities.formatDate(timestamp, TIMEZONE, "yyyyMMdd_HHmmss");
  var waktuStr = Utilities.formatDate(timestamp, TIMEZONE, "yyyy-MM-dd HH:mm:ss");

  // Tidak ada file (mis. pertanyaan file upload belum ditambahkan) -> tetap catat
  if (!fileIds.length) {
    if (!skipExisting) {
      appendLog_(logSheet, waktuStr, code, dealerFull, email, "", "",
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

      // Backfill: lewati bila file sudah ada di folder MD tujuan
      if (skipExisting && isFileInFolder_(file, dealerFolder)) {
        continue;
      }

      origName = file.getName();
      var ext = getExtension_(origName);
      var suffix = (fileIds.length > 1) ? ("_" + pad2_(f + 1)) : "";
      newName = code + "_" + dateStr + suffix + (ext ? ("." + ext) : "");

      file.setName(newName);
      file.moveTo(dealerFolder);
      fileUrl = file.getUrl();
      processed++;
    } catch (err2) {
      status = "ERROR: " + err2.message;
    }
    appendLog_(logSheet, waktuStr, code, dealerFull, email, origName, newName,
               dealerFolder.getName(), fileUrl, status);
  }
  return processed;
}

// ------------------------------- BACKFILL -----------------------------------

/**
 * Proses ulang SEMUA response yang sudah ada (mis. kalau trigger sempat mati,
 * atau file lama belum sempat dipindah). Aman: file yang sudah di folder MD dilewati.
 */
function reprocessAll() {
  var props = PropertiesService.getScriptProperties();
  var form = FormApp.openById(props.getProperty(PROP_FORM_ID));
  var logSS = SpreadsheetApp.openById(props.getProperty(PROP_LOG_SS_ID));
  var logSheet = ensureLogSheet_(logSS);

  var responses = form.getResponses();
  var total = 0;
  for (var i = 0; i < responses.length; i++) {
    total += processResponse_(responses[i], logSheet, true);
  }
  Logger.log("Reprocess selesai. File baru diproses: " + total);
}

// -------------------------------- HELPER ------------------------------------

/** Ambil kode MD dari "KODE - Nama" -> "KODE". Untuk "Z11" -> "Z11". */
function getCode_(fullName) {
  if (!fullName) return "";
  return String(fullName).split(" - ")[0].trim();
}

function getExtension_(name) {
  var idx = name.lastIndexOf(".");
  if (idx <= 0) return "";
  return name.substring(idx + 1);
}

function pad2_(n) { return (n < 10 ? "0" : "") + n; }

function getOrCreateRootFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_ROOT_FOLDER_ID);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(ROOT_FOLDER_NAME);
}

function getOrCreateChildFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

/** Cari folder MD dari peta; fallback buat baru (termasuk MD tak dikenal). */
function getDealerFolder_(code, dealerFull) {
  var props = PropertiesService.getScriptProperties();
  var root = DriveApp.getFolderById(props.getProperty(PROP_ROOT_FOLDER_ID));
  var map = {};
  try { map = JSON.parse(props.getProperty(PROP_DEALER_MAP) || "{}"); } catch (e) {}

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

  var folder = getOrCreateChildFolder_(root, name);
  map[code] = folder.getId();
  props.setProperty(PROP_DEALER_MAP, JSON.stringify(map));
  return folder;
}

function isFileInFolder_(file, folder) {
  var parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === folder.getId()) return true;
  }
  return false;
}

function appendLog_(sheet, waktu, code, dealerFull, email, origName, newName,
                    folderName, url, status) {
  var no = sheet.getLastRow(); // header di baris 1 -> data pertama bernomor 1
  sheet.appendRow([no, waktu, code, dealerFull, email, origName, newName,
                   folderName, url, status]);
}
