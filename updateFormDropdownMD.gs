/**
 * ============================================================================
 *  UPDATE DROPDOWN "Main Dealer" PADA GOOGLE FORM  (pooling-data-esaf)
 * ============================================================================
 *  Tujuan:
 *   - Menyesuaikan pilihan dropdown "Main Dealer" pada Google Form yang SUDAH
 *     JADI agar sama PERSIS dengan daftar 29 Main Dealer pada poolingDataMD.gs.
 *   - setChoiceValues() mengganti SELURUH pilihan lama dengan daftar baru,
 *     jadi aman dijalankan ulang kapan saja (idempotent).
 *
 *  CARA PAKAI (cukup SEKALI):
 *   1. Buka Form target di editor:
 *        https://docs.google.com/forms/d/1tygQP8n0o_byeb_fCs1gReqaiqgmSQT73gwK6gj_rQ0/edit
 *      lalu menu  ⋮ (titik tiga kanan atas) > Script editor
 *      — ATAU buat project Apps Script standalone baru (script.google.com).
 *   2. Tempelkan isi file ini, simpan, lalu pilih fungsi
 *        updateMainDealerDropdown  dan klik Run.
 *   3. Saat diminta, beri izin akses (authorize).
 *   4. Lihat hasil & ringkasan di  View > Logs (atau Ctrl+Enter).
 *
 *  CATATAN:
 *   - Script mencari pertanyaan dropdown yang judulnya "Main Dealer".
 *     Jika judul di form berbeda, ubah nilai MD_DROPDOWN_TITLE di bawah.
 * ============================================================================
 */

// ------------------------------- KONFIGURASI --------------------------------

var MD_FORM_ID        = "1tygQP8n0o_byeb_fCs1gReqaiqgmSQT73gwK6gj_rQ0";
var MD_DROPDOWN_TITLE = "Main Dealer";   // judul pertanyaan dropdown di Form

// Daftar 29 Main Dealer (format "KODE - Nama"), sumber: poolingDataMD.gs
var MD_CHOICES = [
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

// --------------------------------- FUNGSI -----------------------------------

/**
 * Jalankan fungsi ini. Membuka Form, menemukan dropdown "Main Dealer",
 * lalu mengganti seluruh pilihannya dengan MD_CHOICES (29 Main Dealer).
 */
function updateMainDealerDropdown() {
  var form = FormApp.openById(MD_FORM_ID);

  // Cari pertanyaan berjudul MD_DROPDOWN_TITLE di antara semua item form.
  var items = form.getItems();
  var target = null;
  var daftarItem = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    daftarItem.push(it.getTitle() + " [" + it.getType() + "]");
    if (it.getTitle().trim().toLowerCase() === MD_DROPDOWN_TITLE.toLowerCase()) {
      target = it;
    }
  }

  // Tidak ketemu judulnya -> hentikan & tampilkan daftar item agar mudah dicek.
  if (!target) {
    Logger.log("GAGAL: tidak menemukan pertanyaan berjudul '" + MD_DROPDOWN_TITLE + "'.");
    Logger.log("Item yang ada di form:");
    for (var a = 0; a < daftarItem.length; a++) Logger.log("  - " + daftarItem[a]);
    throw new Error("Pertanyaan '" + MD_DROPDOWN_TITLE +
      "' tidak ditemukan. Sesuaikan MD_DROPDOWN_TITLE dengan judul di form.");
  }

  // Ketemu judulnya tapi bukan tipe dropdown (LIST) -> hentikan dengan info jelas.
  if (target.getType() !== FormApp.ItemType.LIST) {
    throw new Error("Pertanyaan '" + target.getTitle() + "' ditemukan, tetapi tipenya " +
      target.getType() + " (bukan dropdown/LIST). Pastikan pertanyaannya bertipe 'Dropdown'.");
  }

  var listItem = target.asListItem();

  // Catat pilihan lama (untuk perbandingan di log).
  var sebelum = listItem.getChoices().map(function (c) { return c.getValue(); });

  // Ganti seluruh pilihan dengan daftar baru.
  listItem.setChoiceValues(MD_CHOICES);

  // Ringkasan hasil.
  Logger.log("================ UPDATE DROPDOWN SELESAI ================");
  Logger.log("Form (EDIT)     : " + form.getEditUrl());
  Logger.log("Pertanyaan      : " + listItem.getTitle());
  Logger.log("Jumlah sebelum  : " + sebelum.length);
  Logger.log("Jumlah sesudah  : " + MD_CHOICES.length);
  Logger.log("--------------------------------------------------------");
  Logger.log("Pilihan baru (29 Main Dealer):");
  for (var k = 0; k < MD_CHOICES.length; k++) {
    Logger.log("  " + (k + 1) + ". " + MD_CHOICES[k]);
  }
  Logger.log("========================================================");
}

/**
 * Opsional: hanya menampilkan daftar pertanyaan di form (tanpa mengubah apa pun).
 * Berguna untuk mengecek judul & tipe pertanyaan sebelum menjalankan update.
 */
function listFormItems() {
  var form = FormApp.openById(MD_FORM_ID);
  var items = form.getItems();
  Logger.log("Daftar pertanyaan pada form:");
  for (var i = 0; i < items.length; i++) {
    Logger.log("  " + (i + 1) + ". " + items[i].getTitle() + " [" + items[i].getType() + "]");
  }
}
