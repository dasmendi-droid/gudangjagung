// ==========================================================
// SETUP OTOMATIS GUDANG JAGUNG
// Jalankan SEKALI: pilih fungsi setupGudangJagung di editor, klik Run.
// File ini berpasangan dengan GudangJagung.gs (taruh keduanya di project yang sama).
// ==========================================================

var HEADER_ADJ = ["ID", "Tanggal", "Jenis", "ID Lot", "Kg (+/-)", "Alasan", "Dicatat Oleh", "Stok Sebelum (kg)", "Stok Sesudah (kg)"];
var HEADER_PENEMPATAN = ["ID Lot", "Tempat", "Kg (estimasi)", "Waktu Masuk", "Status", "ID Proses", "Catatan", "Asal (Lahan)", "KA Lot (%)"];
var HEADER_VD = ["ID Batch", "Waktu Masuk", "Kg Masuk", "KA Masuk (%)", "KA Target (%)", "Lot Pipil Asal (estimasi FIFO)", "Status", "Waktu Selesai", "KA Hasil (%)", "Kg Hasil (ditimbang)", "Susut (kg)", "ID Lot Hasil", "Catatan"];
var HEADER_DO_TETAP = ["ID DO", "Nama", "No HP", "Lahan / Lokasi", "Tanggal Daftar", "Status", "Terakhir Kirim", "Total Kirim (kg)", "Pengingat Terakhir", "Catatan"];
var HEADER_DO_PMT = HEADER_DO_TETAP.concat(["Jumlah Petani / Lahan", "Total Berat Bayar (kg)", "Nilai Pembelian (Rp)"]);
var HEADER_DO_LAIN = ["ID DO", "Nama", "Lahan / Lokasi", "Tanggal Daftar", "Status", "Terakhir Kirim", "Total Kirim (kg)", "Catatan"];
var HEADER_HARGA = ["Tanggal Berlaku", "Untuk (bentuk / jenis DO)", "Harga (Rp/kg)", "Keterangan", "Dicatat Oleh", "Terkirim", "Selisih (Rp/kg)", "KA Maks (%)", "Batas Jam Terima"];
var NAMA_RESP = { timbang: "Resp Timbang", proses: "Resp Proses", kirim: "Resp Kirim", reg: "Resp DO", pipil: "Resp Timbang Pipil" };

function setupGudangJagung() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone("Asia/Jakarta");
  try { ss.setSpreadsheetLocale("id_ID"); } catch (e) {}   // supaya format tanggal dd/MM/yyyy

  // 1. SHEET DATA
  buatSheet_(ss, "Inbound Tongkol",
    ["ID Lot", "Tanggal", "Asal (Lahan)", "Berat Timbang (kg)", "KA (%)", "Biji Rusak (%)", "Refraksi KA (%)", "Refraksi Rusak (%)", "Berat Bayar (kg)", "Jenis DO", "ID DO", "Harga Beli (Rp/kg)", "Nilai Pembelian (Rp)", "Petani / Lahan", "Kunci PMT (otomatis)", "Urutan PMT (otomatis)"]);
  buatSheet_(ss, "Proses",
    ["ID Proses / Lot Pipil", "Tanggal", "Lot Tongkol (daftar)", "Tongkol (kg)", "KA Tongkol (%)", "KA Pipil (%)",
     "Pipil (kg)", "Bonggol (kg)", "Susut (kg)", "Rendemen", "Diambil dari", "Tongkol Setelah Dryer (kg est.)"]);
  buatSheet_(ss, "Proses Detail", ["ID Proses", "ID Lot Tongkol", "Kg", "KA Lot (%)", "Catatan"]);
  buatSheet_(ss, "Lot Pipil",
    ["ID Lot Pipil", "Tanggal", "Lot Tongkol Asal (estimasi)", "Hasil (kg)", "KA (%)", "Terkirim (kg)", "Sisa (kg)", "Penyesuaian (kg)"]);
  buatSheet_(ss, "Penyesuaian", HEADER_ADJ);
  buatSheet_(ss, "Penempatan", HEADER_PENEMPATAN);
  ss.getSheetByName("Penempatan").getRange("D2:D").setNumberFormat("dd/MM/yyyy HH:mm");
  buatSheet_(ss, "Vertical Dryer", HEADER_VD);
  ss.getSheetByName("Vertical Dryer").getRange("B2:B").setNumberFormat("dd/MM/yyyy HH:mm");
  ss.getSheetByName("Vertical Dryer").getRange("H2:H").setNumberFormat("dd/MM/yyyy HH:mm");
  buatSheetDO_(ss);
  buatTabelRefraksi_(ss);
  buatSheet_(ss, "Outbound DO",
    ["ID DO", "Tanggal", "Customer", "No DO", "No Polisi", "Netto Timbang (kg)", "KA Kirim (%)", "Status",
     "Ditolak (kg)", "Selisih Timbang vs Lot (kg)"]);
  buatSheet_(ss, "Outbound Detail", ["ID DO", "ID Lot Pipil", "Kg", "KA Lot (%)", "Status", "Catatan"]);

  ["Inbound Tongkol", "Proses", "Lot Pipil", "Outbound DO"].forEach(function (n) {
    ss.getSheetByName(n).getRange("B2:B").setNumberFormat("dd/MM/yyyy");
  });
  ss.getSheetByName("Proses").getRange("J2:J").setNumberFormat("0.0%");

  // 2. SETTINGS
  var st = ss.getSheetByName("Settings");
  if (!st) {
    st = ss.insertSheet("Settings");
    var baris = [
      ["Key", "Value", "Keterangan"],
      ["GRUP_WA", "", "ID grup WA tujuan notifikasi (ketik !getid di grup)"],
      ["URL_BOT", "", "Contoh: http://IP-VPS:3000/send-message"],
      ["KA_MAX_TONGKOL", "", "Batas KA tongkol masuk (%). Kosong = tanpa alert"],
      ["KA_MAX_PIPIL", "", "Batas KA pipil hasil proses (%)"],
      ["KA_MAX_KIRIM", "", "Batas KA campuran per truk (%), sesuai kontrak customer"],
      ["RENDEMEN_MIN", "", "Batas bawah rendemen normal (%), dari data historis"],
      ["RENDEMEN_MAX", "", "Batas atas rendemen normal (%)"],
      ["TOLERANSI_TIMBANG_KG", "", "Selisih wajar timbang truk vs total lot (kg)"],
      ["KA_BATAS_REFRAKSI", 23, "KA (%) di atas angka ini kena refraksi"],
      ["METODE_REFRAKSI", "TABEL", "TABEL (sheet Tabel Refraksi), STANDAR, atau FAKTOR. Kosong = belum dihitung"],
      ["FAKTOR_REFRAKSI", "", "Khusus FAKTOR: % potongan berat per 1% KA di atas batas"],
      ["BATAS_RUSAK", 5, "Batas biji rusak (%). Di atas ini kena refraksi"],
      ["FAKTOR_RUSAK", "", "% potongan berat per 1% biji rusak di atas batas. Kosong = belum dihitung"],
      ["DRYER_JUMLAH", 3, "Jumlah bed dryer"],
      ["DRYER_KAPASITAS_KG", 10000, "Kapasitas tiap bed dryer (kg)"],
      ["DRYER_JAM", 8, "Lama pengeringan penuh (jam)"],
      ["DRYER_PENURUNAN_KA", 4, "Penurunan KA setelah pengeringan penuh (poin %)"],
      ["DRYER_SUSUT_BERAT_PERSEN", 6, "Susut berat tongkol selama pengeringan penuh (%). 0 = hitung dari penurunan KA"],
      ["VD_KAPASITAS_KG", 10000, "Kapasitas vertical dryer pipil (kg)"],
      ["VD_JAM", 8, "Lama satu siklus vertical dryer (jam)"],
      ["VD_PENURUNAN_KA", 7, "Penurunan KA maksimal satu siklus vertical dryer (poin %)"],
      ["VD_TARGET_KA", 15, "Target KA pipil setelah vertical dryer (%)"]
    ];
    st.getRange(1, 1, baris.length, 3).setValues(baris);
    st.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#d9ead3");
    st.setFrozenRows(1);
    st.setColumnWidth(1, 200); st.setColumnWidth(2, 260); st.setColumnWidth(3, 420);
  }

  // 3. FORM (dilewati kalau sheet responsnya sudah ada)
  var link = [];
  settingDO_(ss.getSheetByName("Settings"));
  perbaruiRekapPMT_();
  var timbangOk = bangunFormTimbang_();
  var prosesOk = bangunFormProses_();
  var kirimOk = bangunFormKirim_();
  var regOk = bangunFormDO_();
  if (link.length) {
    var r = st.getLastRow() + 1;
    st.getRange(r, 1, link.length, 2).setValues(link);
  }
  tulisLinkForm_();

  // 4. TRIGGER (router form + ringkasan per jam)
  pasangTrigger_();

  // 5. Rapikan urutan sheet: Settings paling kiri
  ss.setActiveSheet(st); ss.moveActiveSheet(1);
  try { perbaruiRingkasan_(); } catch (e) { Logger.log("Ringkasan: " + e.message); }
  var rsh = ss.getSheetByName("Ringkasan Stok");
  if (rsh) { ss.setActiveSheet(rsh); ss.moveActiveSheet(1); }

  Logger.log("SETUP SELESAI. Link form ada di sheet Settings.");
  try { SpreadsheetApp.getUi().alert((kirimOk && prosesOk && timbangOk && regOk) ? "Setup selesai. Link ketiga form ada di sheet Settings. Lanjut isi Settings (GRUP_WA, URL_BOT)." : "Setup hampir selesai, tapi Ada form yang belum lengkap (timeout Google Forms). Jalankan fungsi perbaikiSetup sampai muncul pesan selesai."); } catch (e) {}
}

function buatSheet_(ss, nama, header) {
  var s = ss.getSheetByName(nama) || ss.insertSheet(nama);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, header.length).setValues([header])
      .setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
    s.setFrozenRows(1);
    s.setColumnWidths(1, header.length, 120);
  }
  return s;
}

function buatForm_(ss, judul, namaResp, isiForm) {
  var sebelum = ss.getSheets().map(function (s) { return s.getName(); });
  var form = FormApp.create(judul);
  isiForm(form);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(3000);
  var baru = ss.getSheets().filter(function (s) { return sebelum.indexOf(s.getName()) < 0; })[0];
  if (baru) baru.setName(namaResp);
  return form.getPublishedUrl();
}

// ---------- ROUTER TRIGGER ----------
function onFormSubmitRouter(e) {
  var nama = "";
  try {
    nama = e.range.getSheet().getName();
    if (nama === NAMA_RESP.timbang) onTimbangMasuk(e);
    else if (nama === NAMA_RESP.proses) onProses(e);
    else if (nama === NAMA_RESP.kirim) onKirim(e);
    else if (nama === NAMA_RESP.reg) onRegistrasiDO(e);
    else if (nama === NAMA_RESP.pipil) onTimbangPipil(e);
    else catatError_(nama, new Error('Sheet respons "' + nama + '" tidak dikenali. Nama yang diharapkan: ' +
      [NAMA_RESP.timbang, NAMA_RESP.proses, NAMA_RESP.kirim, NAMA_RESP.reg, NAMA_RESP.pipil].join(", ")));
  } catch (err) {
    console.error("Router error: " + err.message);
    catatError_(nama, err);
    try { wa_("⚠️ Error sistem gudang (" + nama + "): " + err.message); } catch (x) {}
  }
}

// Semua error form dicatat di sheet "Log Error" supaya tidak hilang diam-diam.
function catatError_(sumber, err) {
  try {
    var ss = SpreadsheetApp.getActive();
    var sh = ss.getSheetByName("Log Error") || ss.insertSheet("Log Error");
    if (sh.getLastRow() === 0) sh.appendRow(["Waktu", "Sumber", "Pesan", "Stack"]);
    sh.appendRow([new Date(), sumber, err.message, String(err.stack || "")]);
  } catch (x) {}
}

// ---------- WEBHOOK DARI BOT WA ----------
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var pesan = (data.message || "").toLowerCase().trim();

    if (pesan === "!menu") {
      return json_("🌽 *MENU GUDANG JAGUNG*\n━━━━━━━━━━━━━━━━\n" +
        "`!pmt` / `!pmt [nama DO]` total kg tiap DO PMT dan rincian per petani\n`!nilai [tgl-tgl]` (admin) nilai pembelian per DO, bawaan bulan ini\n`!harga` harga pembelian terakhir | `!harga [bentuk] [harga]` (admin), contoh: !harga 4400 ka 27 jam 16.30 mulai 12/11/2026\n`!do` ringkasan DO terdaftar\n`!stok` total stok gudang\n`!dryer` status dryer & lantai\n`!vd` status vertical dryer | `!vd masuk [kg]` | `!vd selesai [kg hasil] [KA hasil]`\n`!pindah [asal] [tujuan] [kg]` contoh: !pindah lantai dryer1 5000\n`!cek tongkol` stok tongkol\n`!cek pipil` stok pipil per lot\n" +
        "`!kirim [kg]` saran muatan FIFO\n`!status [ID DO]`\n" +
        "`!rekap dd/mm/yyyy-dd/mm/yyyy`\n\nAdmin: `!acc [ID DO]`, `!undo [ID DO]`, `!tolak [ID DO] [kg]`\n`!opname tongkol [kg fisik]`, `!opname pipil [kg fisik]`\n`!sesuai tongkol [+/-kg] [alasan]`, `!sesuai pipil [+/-kg] [alasan]`\n_Pipil satu lot: tambahkan ID lot sebelum angka._");
    }
    var hasil = handlePerintahJagung_(pesan, data.sender);
    return hasil || json_("Perintah tidak dikenal. Ketik !menu");
  } catch (err) {
    return json_("⚠️ Error: " + err.message);
  }
}

// ---------- KIRIM WA VIA BOT ----------
function kirimPesanLog(pesan, tujuan) {
  var url = setting_("URL_BOT", "");
  if (!url || !tujuan) { Logger.log("URL_BOT atau tujuan kosong"); return; }
  try {
    UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ number: String(tujuan).trim(), message: pesan }),
      muteHttpExceptions: true
    });
  } catch (err) {
    Logger.log("Gagal kirim WA: " + err.message);
  }
}

// Tes cepat: kirim pesan uji ke grup
function tesKirimWA() { wa_("✅ Tes bot gudang jagung berhasil."); }


// ==========================================================
// FORM PENGIRIMAN: tahan timeout, aman dijalankan berulang
// ==========================================================
var JUDUL_FORM_KIRIM = "Pengiriman Pipil (DO)";

function coba_(fn) {
  for (var i = 0; i < 3; i++) {
    try { fn(); return true; }
    catch (e) { Logger.log("Coba " + (i + 1) + " gagal: " + e.message); Utilities.sleep(4000); }
  }
  return false;
}

var URUTAN_FORM_KIRIM = ["Tanggal", "Customer", "No DO", "No Polisi", "Netto timbang truk (kg)", "KA pipil (%)"];

// Menambah hanya pertanyaan yang belum ada. true = semua lengkap.
function isiFormKirim_(f) {
  var angka = "Angka saja, tanpa titik ribuan (contoh: 25000 atau 14,5)";
  var specs = [
    ["Tanggal", function () { f.addDateItem().setTitle("Tanggal").setRequired(true); }],
    ["Customer", function () {
      f.addListItem().setTitle("Customer").setChoiceValues(["Pokphand", "Japfa", "Lainnya"]).setRequired(true);
    }],
    ["No DO", function () { f.addTextItem().setTitle("No DO").setRequired(true); }],
    ["No Polisi", function () { f.addTextItem().setTitle("No Polisi").setRequired(true); }],
    ["Netto timbang truk (kg)", function () {
      f.addTextItem().setTitle("Netto timbang truk (kg)").setHelpText("Berat muatan hasil timbang. " + angka).setRequired(true);
    }],
    ["KA pipil (%)", function () {
      f.addTextItem().setTitle("KA pipil (%)").setHelpText("Kosongkan jika tidak diukur (sistem memakai estimasi). " + angka).setRequired(false);
    }]
  ];
  for (var k = 0; k < specs.length; k++) {
    var spec = specs[k];
    var ok = coba_(function () {
      var ada = f.getItems().map(function (i) { return i.getTitle(); });
      if (ada.indexOf(spec[0]) < 0) spec[1]();
    });
    if (!ok) return false;
    Utilities.sleep(300);
  }
  return true;
}

// Membuat form Pengiriman baru, atau menyederhanakan form lama (Lot 1-5 / Kg 1-5 dihapus).
function bangunFormKirim_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(NAMA_RESP.kirim);
  var form = null, formAda = !!(sh && sh.getFormUrl());

  if (formAda) {
    form = FormApp.openByUrl(sh.getFormUrl());
    var buang = [];
    for (var n = 1; n <= 5; n++) { buang.push("Lot " + n); buang.push("Kg " + n); }
    buang.forEach(function (t) {
      form.getItems().filter(function (i) { return i.getTitle() === t; }).forEach(function (i) {
        coba_(function () { form.deleteItem(i); });
      });
    });
  } else {
    var it = DriveApp.getFilesByName(JUDUL_FORM_KIRIM);
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() === "application/vnd.google-apps.form") { form = FormApp.openById(f.getId()); break; }
    }
    if (!form) form = FormApp.create(JUDUL_FORM_KIRIM);
  }

  if (!isiFormKirim_(form)) {
    Logger.log("Form Pengiriman belum lengkap. Jalankan lagi.");
    return false;
  }

  if (formAda) {
    URUTAN_FORM_KIRIM.forEach(function (t) {
      coba_(function () {
        var item = form.getItems().filter(function (i) { return i.getTitle() === t; })[0];
        if (item) form.moveItem(item, form.getItems().length - 1);
      });
    });
  } else {
    var sebelum = ss.getSheets().map(function (x) { return x.getName(); });
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(3000);
    var baru = ss.getSheets().filter(function (x) { return sebelum.indexOf(x.getName()) < 0; })[0];
    if (baru) baru.setName(NAMA_RESP.kirim);
  }
  return true;
}

function tulisLinkForm_() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  [["LINK_FORM_TIMBANG", NAMA_RESP.timbang], ["LINK_FORM_PROSES", NAMA_RESP.proses],
   ["LINK_FORM_KIRIM", NAMA_RESP.kirim], ["LINK_FORM_DO", NAMA_RESP.reg], ["LINK_FORM_PIPIL", NAMA_RESP.pipil]].forEach(function (p) {
    var sh = ss.getSheetByName(p[1]);
    if (!sh || !sh.getFormUrl()) return;
    var url = FormApp.openByUrl(sh.getFormUrl()).getPublishedUrl();
    var d = st.getDataRange().getValues(), baris = -1;
    for (var i = 0; i < d.length; i++) if (d[i][0] === p[0]) { baris = i + 1; break; }
    if (baris < 0) baris = st.getLastRow() + 1;
    st.getRange(baris, 1, 1, 2).setValues([[p[0], url]]);
  });
}

function pasangTrigger_() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === "onFormSubmitRouter" || h === "perbaruiRingkasanStok" || h === "jalankanPengingat" || h === "onEditHarga") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("onFormSubmitRouter").forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger("jalankanPengingat").timeBased().everyHours(1).create();        // pengingat DO & harga + susulan notifikasi harga
  ScriptApp.newTrigger("onEditHarga").forSpreadsheet(ss).onEdit().create();            // harga yang diketik manual langsung dikirim
}

// Jalankan bila setup terhenti. Ulangi sampai muncul pesan "selesai".
function perbaikiSetup() {
  gantiNamaSheet_();   // pastikan nama sheet sudah versi baru (aman diulang)
  var ok1 = bangunFormKirim_();
  var ok2 = bangunFormProses_();
  var ok3 = bangunFormTimbang_();
  var ok4 = bangunFormDO_();
  var ok = ok1 && ok2 && ok3 && ok4;
  tulisLinkForm_();
  pasangTrigger_();
  var msg = ok ? "Perbaikan selesai. Semua form lengkap, link ada di sheet Settings."
               : "Ada form yang belum lengkap (timeout). Jalankan perbaikiSetup sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// FORM PROSES (tongkol tercampur) + MIGRASI
// ==========================================================
var JUDUL_FORM_PROSES = "Proses Tongkol ke Pipil";
var URUTAN_FORM_PROSES = ["Tanggal", "Diambil dari", "Kg dari Lantai", "KA tongkol (%)", "KA pipil (%)", "Pipil hasil (kg)", "Bonggol (kg)"];

function isiFormProses_(f) {
  var angka = "Angka saja, tanpa titik ribuan (contoh: 3500 atau 12,5)";
  var specs = [
    ["Tanggal", function () { f.addDateItem().setTitle("Tanggal").setRequired(true); }],
    ["Diambil dari", function () {
      f.addCheckboxItem().setTitle("Diambil dari").setChoiceValues(namaTempat_())
        .setHelpText("Pilih dryer / lantai yang diambil mesin pipil. Seluruh isi dryer terpilih ikut diproses.").setRequired(true);
    }],
    ["Kg dari Lantai", function () {
      f.addTextItem().setTitle("Kg dari Lantai")
        .setHelpText("Isi hanya jika Lantai dipilih dan yang diambil sebagian. Kosongkan = semua isi lantai. " + angka).setRequired(false);
    }],
    ["KA tongkol (%)", function () {
      f.addTextItem().setTitle("KA tongkol (%)").setHelpText("Kosongkan jika tidak diukur (sistem memakai estimasi dryer). " + angka).setRequired(false);
    }],
    ["KA pipil (%)", function () { f.addTextItem().setTitle("KA pipil (%)").setHelpText(angka).setRequired(true); }],
    ["Pipil hasil (kg)", function () {
      f.addTextItem().setTitle("Pipil hasil (kg)").setHelpText("Berat hasil timbang setelah pipil. " + angka).setRequired(true);
    }],
    ["Bonggol (kg)", function () {
      f.addTextItem().setTitle("Bonggol (kg)").setHelpText("Isi 0 jika tidak ditimbang. " + angka).setRequired(true);
    }]
  ];
  for (var k = 0; k < specs.length; k++) {
    var spec = specs[k];
    var ok = coba_(function () {
      var ada = f.getItems().map(function (i) { return i.getTitle(); });
      if (ada.indexOf(spec[0]) < 0) spec[1]();
    });
    if (!ok) return false;
    Utilities.sleep(300);
  }
  return true;
}

// Membuat form Proses baru, atau menyederhanakan form lama (satu-lot / multi-lot).
function bangunFormProses_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(NAMA_RESP.proses);
  var form = null, formAda = !!(sh && sh.getFormUrl());

  if (formAda) {
    form = FormApp.openByUrl(sh.getFormUrl());
    // hapus pertanyaan yang tidak dipakai lagi
    var buang = ["ID Lot Tongkol", "Tongkol diproses (kg)"];
    for (var n = 1; n <= 5; n++) { buang.push("Lot " + n); buang.push("Kg " + n); }
    buang.forEach(function (t) {
      form.getItems().filter(function (i) { return i.getTitle() === t; }).forEach(function (i) {
        coba_(function () { form.deleteItem(i); });
      });
    });
  } else {
    var it = DriveApp.getFilesByName(JUDUL_FORM_PROSES);
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() === "application/vnd.google-apps.form") { form = FormApp.openById(f.getId()); break; }
    }
    if (!form) form = FormApp.create(JUDUL_FORM_PROSES);
  }

  if (!isiFormProses_(form)) {
    Logger.log("Form Proses belum lengkap. Jalankan perbaikiSetup / migrasiProsesCampuran lagi.");
    return false;
  }

  // Urutkan sesuai URUTAN_FORM_PROSES (pindahkan satu per satu ke bawah)
  if (formAda) {
    URUTAN_FORM_PROSES.forEach(function (t) {
      coba_(function () {
        var item = form.getItems().filter(function (i) { return i.getTitle() === t; })[0];
        if (item) form.moveItem(item, form.getItems().length - 1);
      });
    });
  }

  if (!formAda) {
    var sebelum = ss.getSheets().map(function (x) { return x.getName(); });
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(3000);
    var baru = ss.getSheets().filter(function (x) { return sebelum.indexOf(x.getName()) < 0; })[0];
    if (baru) baru.setName(NAMA_RESP.proses);
  }
  return true;
}

// Jalankan pada spreadsheet yang sudah dibuat dengan versi sebelumnya (aman diulang).
function migrasiProsesCampuran() {
  gantiNamaSheet_();   // pastikan nama sheet versi baru
  var ss = SpreadsheetApp.getActive();

  // 1. Sheet Proses Detail + header
  buatSheet_(ss, "Proses Detail", ["ID Proses", "ID Lot Tongkol", "Kg", "KA Lot (%)", "Catatan"]);
  var sd = ss.getSheetByName("Proses Detail"), sp = ss.getSheetByName("Proses"), sl = ss.getSheetByName("Lot Pipil");
  sd.getRange("E1").setValue("Catatan").setFontWeight("bold").setBackground("#d9ead3");
  sp.getRange("C1:E1").setValues([["Lot Tongkol (estimasi FIFO)", "Tongkol (kg)", "KA Tongkol (%)"]]);
  if (sl) sl.getRange("C1").setValue("Lot Tongkol Asal (estimasi)");

  // 2. Pindahkan data proses lama (satu lot) ke Proses Detail bila belum ada
  var sudah = {};
  sd.getDataRange().getValues().slice(1).forEach(function (r) { sudah[r[0]] = true; });
  var pd = sp.getDataRange().getValues();
  for (var i = 1; i < pd.length; i++) {
    var id = pd[i][0], lot = String(pd[i][2]).trim();
    if (!id || sudah[id] || lot.indexOf(",") > -1) continue;
    sd.appendRow([id, lot, pd[i][3], pd[i][4], "Data awal"]);
  }

  SpreadsheetApp.flush();

  // 4. Form Proses disederhanakan
  var ok = bangunFormProses_();
  tulisLinkForm_();
  pasangTrigger_();

  var msg = ok ? "Migrasi selesai. Form Proses sekarang: tongkol tercampur, asal lot diestimasi FIFO."
               : "Form Proses belum lengkap (timeout). Jalankan migrasiProsesCampuran sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// GANTI NAMA SHEET LAMA (pakai garis bawah) -> NAMA BARU (pakai spasi)
// Dipanggil otomatis oleh migrasiProsesCampuran dan perbaikiSetup.
// Boleh juga dijalankan manual (aman diulang).
// ==========================================================
function gantiNamaSheet_() {
  var ss = SpreadsheetApp.getActive();
  var peta = {
    "Inbound_Tongkol": "Inbound Tongkol", "Proses_Detail": "Proses Detail", "Lot_Pipil": "Lot Pipil",
    "Outbound_DO": "Outbound DO", "Outbound_Detail": "Outbound Detail",
    "Resp_Timbang": "Resp Timbang", "Resp_Proses": "Resp Proses", "Resp_Kirim": "Resp Kirim"
  };
  var diganti = [], konflik = [];

  Object.keys(peta).forEach(function (lama) {
    var sh = ss.getSheetByName(lama);
    if (!sh) return;
    var baru = ss.getSheetByName(peta[lama]);
    if (baru) {
      // sheet bernama baru yang masih kosong (hasil pembuatan otomatis) boleh dibuang,
      // kecuali sheet respons form
      if (baru.getLastRow() <= 1 && lama.indexOf("Resp_") !== 0) ss.deleteSheet(baru);
      else { konflik.push(lama + " dan " + peta[lama] + " sama-sama ada"); return; }
    }
    sh.setName(peta[lama]);
    diganti.push(lama + " -> " + peta[lama]);
  });
  SpreadsheetApp.flush();

  // Tulis ulang rumus lintas-sheet supaya pasti memakai nama baru
  var sl = ss.getSheetByName("Lot Pipil");
  if (sl && sl.getLastRow() > 1 && ss.getSheetByName("Outbound Detail")) {
    var g = [];
    for (var q = 2; q <= sl.getLastRow(); q++)
      g.push([rumus_("=SUMIFS('Outbound Detail'!C:C,'Outbound Detail'!B:B,A" + q + ",'Outbound Detail'!E:E,\"<>Batal\")")]);
    sl.getRange(2, 6, sl.getLastRow() - 1, 1).setFormulas(g);
  }
  SpreadsheetApp.flush();

  var msg = (diganti.length ? "Sheet diganti namanya:\n" + diganti.join("\n") : "Tidak ada sheet yang perlu diganti.") +
            (konflik.length ? "\n\nPERLU DICEK MANUAL:\n" + konflik.join("\n") : "");
  Logger.log(msg);
  return msg;
}

function gantiNamaSheet() {
  var msg = gantiNamaSheet_();
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// FORM TIMBANG (tanpa tara, per lahan) + MIGRASI REFRAKSI
// ==========================================================
var JUDUL_FORM_TIMBANG = "Timbang Tongkol Masuk";
var URUTAN_FORM_TIMBANG = ["Tanggal", "Jenis DO", "Asal", "Petani / Lahan", "Berat timbang (kg)", "KA (%)", "Biji rusak (%)", "Ditaruh di"];

function isiFormTimbang_(f) {
  var angka = "Angka saja, tanpa titik ribuan (contoh: 5000 atau 23,5)";
  var specs = [
    ["Tanggal", function () { f.addDateItem().setTitle("Tanggal").setRequired(true); }],
    ["Jenis DO", function () {
      f.addListItem().setTitle("Jenis DO").setChoiceValues(["DO Tetap", "DO PMT", "DO Umum"])
        .setHelpText("Menentukan awalan ID lot (TKT / TKP / TKU).").setRequired(true);
    }],
    ["Asal", function () { f.addTextItem().setTitle("Asal").setHelpText("Nama DO sesuai registrasi (atau nama lahan)").setRequired(true); }],
    ["Petani / Lahan", function () {
      f.addTextItem().setTitle("Petani / Lahan")
        .setHelpText("Asal jagung. Untuk DO PMT: nama petani atau lahan yang dikumpulkan DO tersebut (Asal diisi nama DO, mis. Si A).").setRequired(false);
    }],
    ["Berat timbang (kg)", function () {
      f.addTextItem().setTitle("Berat timbang (kg)").setHelpText("Berat hasil timbang, sebelum refraksi. " + angka).setRequired(true);
    }],
    ["KA (%)", function () { f.addTextItem().setTitle("KA (%)").setHelpText(angka).setRequired(true); }],
    ["Biji rusak (%)", function () {
      f.addTextItem().setTitle("Biji rusak (%)").setHelpText("Isi 0 jika tidak ada. " + angka).setRequired(true);
    }],
    ["Ditaruh di", function () {
      var pilihan = namaTempat_();
      f.addCheckboxItem().setTitle("Ditaruh di").setChoiceValues(pilihan)
        .setHelpText("Boleh pilih lebih dari satu. Jika dryer pertama penuh, sisanya otomatis ke pilihan berikutnya, lalu Lantai.")
        .setRequired(true);
    }]
  ];
  for (var k = 0; k < specs.length; k++) {
    var spec = specs[k];
    var ok = coba_(function () {
      var ada = f.getItems().map(function (i) { return i.getTitle(); });
      if (ada.indexOf(spec[0]) < 0) spec[1]();
    });
    if (!ok) return false;
    Utilities.sleep(300);
  }
  return true;
}

function bangunFormTimbang_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(NAMA_RESP.timbang);
  var form = null, formAda = !!(sh && sh.getFormUrl());

  if (formAda) {
    form = FormApp.openByUrl(sh.getFormUrl());
    ["Bruto (kg)", "Tara (kg)"].forEach(function (t) {
      form.getItems().filter(function (i) { return i.getTitle() === t; }).forEach(function (i) {
        coba_(function () { form.deleteItem(i); });
      });
    });
  } else {
    var it = DriveApp.getFilesByName(JUDUL_FORM_TIMBANG);
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() === "application/vnd.google-apps.form") { form = FormApp.openById(f.getId()); break; }
    }
    if (!form) form = FormApp.create(JUDUL_FORM_TIMBANG);
  }

  if (!isiFormTimbang_(form)) { Logger.log("Form Timbang belum lengkap. Jalankan lagi."); return false; }

  if (formAda) {
    URUTAN_FORM_TIMBANG.forEach(function (t) {
      coba_(function () {
        var item = form.getItems().filter(function (i) { return i.getTitle() === t; })[0];
        if (item) form.moveItem(item, form.getItems().length - 1);
      });
    });
  } else {
    var sebelum = ss.getSheets().map(function (x) { return x.getName(); });
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(3000);
    var baru = ss.getSheets().filter(function (x) { return sebelum.indexOf(x.getName()) < 0; })[0];
    if (baru) baru.setName(NAMA_RESP.timbang);
  }
  return true;
}

function tambahSetting_(st, key, nilai, ket) {
  var d = st.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) if (d[i][0] === key) return;
  st.appendRow([key, nilai, ket]);
}

// Memperbaiki rumus (pemisah sesuai lokal) pada semua sheet. Aman diulang.
function perbaikiRumus() {
  buatSheet_(SpreadsheetApp.getActive(), "Penyesuaian", HEADER_ADJ);     // rumus Lot Pipil merujuk sheet ini
  terapkanRumusSemua_();
}

// Jalankan SEKALI (aman diulang): Inbound Tongkol -> 9 kolom (biji rusak + refraksi KA/rusak), form, rumus.
// Bisa dijalankan dari layout 11 kolom (versi awal) maupun 7 kolom (versi sebelumnya).
function migrasiRefraksi() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive();
  var si = ss.getSheetByName("Inbound Tongkol"), st = ss.getSheetByName("Settings");
  if (!si || !st) throw new Error("Sheet Inbound Tongkol / Settings tidak ditemukan.");
  var lebar = function () { return si.getRange(1, 1, 1, si.getLastColumn()).getValues()[0]; };

  // A. Layout 11 kolom -> 7 kolom
  var header = lebar();
  if (header.indexOf("Tara (kg)") > -1) {
    var last0 = si.getLastRow();
    if (last0 > 1) {
      var netto = si.getRange(2, 6, last0 - 1, 1).getValues();      // Berat Timbang baru = Netto lama
      si.getRange(2, 4, last0 - 1, 1).setValues(netto);
    }
    si.deleteColumns(8, 2);   // Diproses, Sisa
    si.deleteColumns(5, 2);   // Tara, Netto
  }

  // B. Layout 7 kolom -> 9 kolom
  header = lebar();
  if (header[5] === "Refraksi (%)") {
    si.insertColumnBefore(6);   // F: Biji Rusak (%)
    si.insertColumnBefore(8);   // H: Refraksi Rusak (%)
    var last1 = si.getLastRow();
    if (last1 > 1) {
      si.getRange(2, 6, last1 - 1, 1).setValue(0);
      si.getRange(2, 8, last1 - 1, 1).setValue(0);
    }
  }

  si.getRange(1, 1, 1, 9).setValues([["ID Lot", "Tanggal", "Asal (Lahan)", "Berat Timbang (kg)", "KA (%)",
      "Biji Rusak (%)", "Refraksi KA (%)", "Refraksi Rusak (%)", "Berat Bayar (kg)"]])
    .setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  si.getRange("B2:B").setNumberFormat("dd/MM/yyyy");
  if (si.getMaxColumns() > 13) si.deleteColumns(14, si.getMaxColumns() - 13);

  // Settings
  tambahSetting_(st, "KA_BATAS_REFRAKSI", 23, "KA (%) di atas angka ini kena refraksi");
  tambahSetting_(st, "METODE_REFRAKSI", "", "STANDAR atau FAKTOR. Kosong = refraksi KA belum dihitung");
  tambahSetting_(st, "FAKTOR_REFRAKSI", "", "Khusus FAKTOR: % potongan berat per 1% KA di atas batas");
  tambahSetting_(st, "BATAS_RUSAK", 5, "Batas biji rusak (%). Di atas ini kena refraksi");
  tambahSetting_(st, "FAKTOR_RUSAK", "", "% potongan berat per 1% biji rusak di atas batas. Kosong = belum dihitung");

  perbaikiRumus();

  var ok = bangunFormTimbang_();
  tulisLinkForm_();
  pasangTrigger_();
  var msg = ok ? "Migrasi selesai. Isi METODE_REFRAKSI dan FAKTOR_RUSAK di Settings, lalu jalankan hitungUlangRefraksi."
               : "Form Timbang belum lengkap (timeout). Jalankan migrasiRefraksi sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Refraksi KA dan Refraksi Rusak sekarang RUMUS (mengikuti sheet Tabel Refraksi dan pengaturan di Settings).
// Fungsi ini hanya memasang ulang rumusnya pada semua lot; tidak lagi menimpa dengan angka.
function hitungUlangRefraksi() {
  var si = SpreadsheetApp.getActive().getSheetByName("Inbound Tongkol");
  if (!si) throw new Error('Sheet "Inbound Tongkol" tidak ditemukan.');
  var last = si.getLastRow();
  if (last >= 2) terapkanRumus_("Inbound Tongkol", 2, last);
  SpreadsheetApp.flush();
  try { SpreadsheetApp.getUi().alert("Rumus refraksi dipasang pada " + Math.max(last - 1, 0) + " lot."); } catch (e) {}
}

// ==========================================================
// DIAGNOSA: cari tahu kenapa data form tidak masuk
// ==========================================================
function diagnosaSistem() {
  var ss = SpreadsheetApp.getActive(), L = [];
  ["Inbound Tongkol", "Proses", "Proses Detail", "Lot Pipil", "Outbound DO", "Outbound Detail",
   "Settings", "Penyesuaian", "Penempatan", "Vertical Dryer", "DO Tetap", "DO PMT", "DO Umum", "Harga Pabrik", "Ringkasan Stok", "Resp Timbang", "Resp Proses", "Resp Kirim"].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    L.push(sh ? "OK    " + n + " (" + Math.max(sh.getLastRow() - 1, 0) + " baris data)" : "TIDAK ADA: " + n);
  });

  var tr = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction() + " [" + t.getEventType() + "]"; });
  var adaRouter = tr.some(function (t) { return t.indexOf("onFormSubmitRouter") === 0; });
  L.push("");
  L.push(adaRouter ? "OK    Trigger onFormSubmitRouter terpasang" : "TIDAK ADA: trigger onFormSubmitRouter (jalankan perbaikiSetup)");
  L.push("Semua trigger: " + (tr.join(", ") || "(kosong)"));

  L.push("Locale spreadsheet: " + ss.getSpreadsheetLocale() + " (pemisah rumus: " + rumus_("a,b").charAt(1) + ")");
  var shR = ss.getSheetByName("Resp Proses");
  if (shR && shR.getLastColumn() > 0) {
    L.push("");
    L.push("Kolom Resp Proses: " + shR.getRange(1, 1, 1, shR.getLastColumn()).getValues()[0].join(" | "));
  }
  L.push("");
  L.push("URL_BOT: " + (setting_("URL_BOT", "") ? "terisi" : "KOSONG") + " | GRUP_WA: " + (setting_("GRUP_WA", "") ? "terisi" : "KOSONG"));

  var lg = ss.getSheetByName("Log Error");
  if (lg && lg.getLastRow() > 1) {
    L.push(""); L.push("Error terakhir (sheet Log Error):");
    lg.getRange(Math.max(2, lg.getLastRow() - 2), 1, Math.min(3, lg.getLastRow() - 1), 3).getValues()
      .forEach(function (r) { L.push("- " + r[0] + " | " + r[1] + " | " + r[2]); });
  }
  var teks = L.join("\n");
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert(teks); } catch (e) {}
  return teks;
}

// Memproses ulang respons form TERAKHIR secara langsung. Error tampil apa adanya.
// Pakai hanya jika data dari respons itu memang belum masuk (supaya tidak ganda).
function ujiUlangRespons_(kunci, fn) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(NAMA_RESP[kunci]);
  if (!sh || sh.getLastRow() < 2) throw new Error("Belum ada respons di sheet " + NAMA_RESP[kunci]);
  var baris = sh.getLastRow(), n = sh.getLastColumn();
  var head = sh.getRange(1, 1, 1, n).getValues()[0], val = sh.getRange(baris, 1, 1, n).getValues()[0];
  var nv = {};
  head.forEach(function (h, i) {
    if (!h) return;
    var v = val[i];
    if (v instanceof Date) v = Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), "dd/MM/yyyy");
    (nv[h] = nv[h] || []).push(String(v));
  });
  fn({ namedValues: nv, range: sh.getRange(baris, 1), values: val.map(String) });
  Logger.log("Selesai tanpa error. Cek sheet data dan WA.");
}
function ujiUlangResponsTimbang() { ujiUlangRespons_("timbang", onTimbangMasuk); }
function ujiUlangResponsProses() { ujiUlangRespons_("proses", onProses); }
function ujiUlangResponsKirim() { ujiUlangRespons_("kirim", onKirim); }

// ==========================================================
// MIGRASI PENYESUAIAN STOK + RINGKASAN STOK
// Jalankan SEKALI pada spreadsheet yang sudah jalan (aman diulang).
// ==========================================================
function migrasiStok() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive();

  buatSheet_(ss, "Penyesuaian", HEADER_ADJ);
  ss.getSheetByName("Penyesuaian").getRange("B2:B").setNumberFormat("dd/MM/yyyy HH:mm");

  var sl = ss.getSheetByName("Lot Pipil");
  if (!sl) throw new Error('Sheet "Lot Pipil" tidak ditemukan.');
  if (sl.getMaxColumns() < 8) sl.insertColumnsAfter(sl.getMaxColumns(), 8 - sl.getMaxColumns());
  sl.getRange("H1").setValue("Penyesuaian (kg)").setFontWeight("bold").setBackground("#d9ead3");

  perbaikiRumus();          // Lot Pipil: Sisa = Hasil - Terkirim + Penyesuaian
  perbaruiRingkasan_();     // buat sheet Ringkasan Stok
  var rs = ss.getSheetByName("Ringkasan Stok");
  if (rs) { ss.setActiveSheet(rs); ss.moveActiveSheet(1); }
  pasangTrigger_();         // + pembaruan ringkasan tiap jam

  var msg = "Migrasi stok selesai. Sheet Penyesuaian dan Ringkasan Stok sudah dibuat.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Menu di spreadsheet
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu("Gudang Jagung")
      .addItem("Update Denah", "updateDenah")
      .addItem("Cek templat pesan harga", "cekTemplatHarga")
      .addItem("Periksa data tongkol", "periksaDataTongkol")
      .addItem("Sinkronkan rumus semua sheet", "sinkronkanRumus")
      .addItem("Bangun ulang Ringkasan Stok", "perbaruiRingkasanStok")
      .addItem("Kirim pengingat DO Tetap sekarang", "kirimPengingatDOSekarang")
      .addItem("Kirim pengingat harga sekarang", "kirimPengingatHargaSekarang")
      .addItem("Kirim notifikasi harga tertunda", "kirimNotifHargaSekarang")
      .addItem("Diagnosa sistem", "diagnosaSistem")
      .addToUi();
  } catch (e) {}
}

// ==========================================================
// MIGRASI PIPIL TERCAMPUR (Form Kirim tanpa lot; lot dialokasikan FIFO otomatis)
// Jalankan SEKALI pada spreadsheet yang sudah jalan (aman diulang).
// ==========================================================
function migrasiPipilCampur() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive();
  var sd = ss.getSheetByName("Outbound Detail");
  if (!sd) throw new Error('Sheet "Outbound Detail" tidak ditemukan.');
  if (sd.getMaxColumns() < 6) sd.insertColumnsAfter(sd.getMaxColumns(), 6 - sd.getMaxColumns());
  sd.getRange("F1").setValue("Catatan").setFontWeight("bold").setBackground("#d9ead3");

  var ok = bangunFormKirim_();
  tulisLinkForm_();
  pasangTrigger_();
  perbaruiRingkasanStok();

  var msg = ok ? "Migrasi selesai. Form Pengiriman sekarang tanpa lot; lot dialokasikan FIFO otomatis (estimasi)."
               : "Form Pengiriman belum lengkap (timeout). Jalankan migrasiPipilCampur sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// TABEL REFRAKSI KA
// ==========================================================
function buatTabelRefraksi_(ss) {
  var s = ss.getSheetByName("Tabel Refraksi");
  if (s) return s;
  s = ss.insertSheet("Tabel Refraksi");
  s.getRange(1, 1, 1, 3).setValues([["KA sampai (%)", "Refraksi / Potongan Berat (%)", "Keterangan"]])
    .setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  s.getRange(2, 1, 6, 3).setValues([
    [23, 0, "KA 20 - 23"],
    [25, 3, "KA 23,1 - 25"],
    [28, 5, "KA 25,1 - 28"],
    [30, 7, "KA 28,1 - 30"],
    [35, 10, "KA 30,1 - 35"],
    ["", 15, "KA di atas 35 (kolom KA sampai sengaja dikosongkan)"]
  ]);
  s.getRange("E1").setValue("Cara baca: KA yang kurang dari atau sama dengan angka di kolom A (baris paling atas yang cocok) " +
    "dikenai potongan di kolom B. Baris dengan kolom A kosong berlaku untuk KA di atas batas tertinggi. " +
    "Isi persen sebagai angka biasa (3, bukan 3%).");
  s.setFrozenRows(1);
  s.setColumnWidth(1, 120); s.setColumnWidth(2, 200); s.setColumnWidth(3, 330);
  return s;
}

function aturSetting_(st, key, nilai, ket) {
  var d = st.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) {
    if (d[i][0] === key) { st.getRange(i + 1, 2).setValue(nilai); return; }
  }
  st.appendRow([key, nilai, ket || ""]);
}

// Jalankan SEKALI: buat sheet Tabel Refraksi dan pakai metode TABEL.
function migrasiTabelRefraksi() {
  var ss = SpreadsheetApp.getActive();
  buatTabelRefraksi_(ss);
  var st = ss.getSheetByName("Settings");
  aturSetting_(st, "METODE_REFRAKSI", "TABEL", "TABEL (sheet Tabel Refraksi), STANDAR, atau FAKTOR. Kosong = belum dihitung");
  var msg = "Tabel Refraksi dibuat dan METODE_REFRAKSI = TABEL. Jalankan hitungUlangRefraksi untuk lot yang sudah ada.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// MIGRASI BED DRYER: pelacakan lokasi tongkol (Dryer 1-3 + Lantai)
// Jalankan SEKALI pada spreadsheet yang sudah jalan (aman diulang).
// ==========================================================
function migrasiDryer() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  if (!st) throw new Error('Sheet "Settings" tidak ditemukan.');

  buatSheet_(ss, "Penempatan", HEADER_PENEMPATAN);
  var spn = ss.getSheetByName("Penempatan");
  spn.getRange("D2:D").setNumberFormat("dd/MM/yyyy HH:mm");

  tambahSetting_(st, "DRYER_JUMLAH", 3, "Jumlah bed dryer");
  tambahSetting_(st, "DRYER_KAPASITAS_KG", 10000, "Kapasitas tiap bed dryer (kg)");
  tambahSetting_(st, "DRYER_JAM", 8, "Lama pengeringan penuh (jam)");
  tambahSetting_(st, "DRYER_PENURUNAN_KA", 4, "Penurunan KA setelah pengeringan penuh (poin %)");
  tambahSetting_(st, "DRYER_SUSUT_BERAT_PERSEN", 6, "Susut berat tongkol selama pengeringan penuh (%). 0 = hitung dari penurunan KA");

  var sp = ss.getSheetByName("Proses");
  if (!sp) throw new Error('Sheet "Proses" tidak ditemukan.');
  if (sp.getMaxColumns() < 12) sp.insertColumnsAfter(sp.getMaxColumns(), 12 - sp.getMaxColumns());
  sp.getRange("C1").setValue("Lot Tongkol (daftar)");
  sp.getRange("K1:L1").setValues([["Diambil dari", "Tongkol Setelah Dryer (kg est.)"]])
    .setFontWeight("bold").setBackground("#d9ead3").setWrap(true);

  // Stok tongkol yang sudah ada dicatat sebagai "di Lantai" (hanya bila Penempatan masih kosong)
  var tersalin = 0;
  if (spn.getLastRow() <= 1) {
    daftarSisaTongkol_().forEach(function (x) {
      if (x.sisa > 0.001) {
        spn.appendRow([x.lot, "Lantai", x.sisa, x.tgl || new Date(), "Di Tempat", "", "Saldo awal saat migrasi (dianggap di Lantai)"]);
        tersalin++;
      }
    });
  }

  var ok1 = bangunFormTimbang_();
  var ok2 = bangunFormProses_();
  tulisLinkForm_();
  pasangTrigger_();
  perbaruiRingkasanStok();

  var msg = (ok1 && ok2)
    ? "Migrasi dryer selesai. " + tersalin + " lot yang sudah ada dicatat di Lantai. Pindahkan ke dryer dengan: !pindah lantai dryer1 [kg]"
    : "Form belum lengkap (timeout). Jalankan migrasiDryer sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Menambah pengaturan susut berat dryer (6%) ke sheet Settings. Aman diulang.
// Catatan: bila baris ini tidak ada, kode otomatis memakai 6.
function migrasiSusutDryer() {
  var st = SpreadsheetApp.getActive().getSheetByName("Settings");
  tambahSetting_(st, "DRYER_SUSUT_BERAT_PERSEN", 6, "Susut berat tongkol selama pengeringan penuh (%). 0 = hitung dari penurunan KA");
  perbaruiRingkasanStok();
  try { SpreadsheetApp.getUi().alert("Pengaturan DRYER_SUSUT_BERAT_PERSEN = 6 sudah ada di Settings."); } catch (e) {}
}

// Membuat sheet Denah Dryer dan menaruhnya setelah Ringkasan Stok. Aman diulang.
function migrasiDenah() {
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName("Penempatan")) throw new Error('Sheet "Penempatan" belum ada. Jalankan migrasiDryer dulu.');
  perbaruiDenahDryer_();
  var d = ss.getSheetByName("Denah Dryer");
  if (d) { ss.setActiveSheet(d); ss.moveActiveSheet(2); }
  var msg = "Sheet Denah Dryer sudah dibuat. Denah diperbarui otomatis bersama Ringkasan Stok.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// MIGRASI VERTICAL DRYER (pengeringan ulang pipil)
// Jalankan SEKALI pada spreadsheet yang sudah jalan (aman diulang).
// ==========================================================
function migrasiVerticalDryer() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  if (!st) throw new Error('Sheet "Settings" tidak ditemukan.');
  buatSheet_(ss, "Vertical Dryer", HEADER_VD);
  var sv = ss.getSheetByName("Vertical Dryer");
  sv.getRange("B2:B").setNumberFormat("dd/MM/yyyy HH:mm");
  sv.getRange("H2:H").setNumberFormat("dd/MM/yyyy HH:mm");
  tambahSetting_(st, "VD_KAPASITAS_KG", 10000, "Kapasitas vertical dryer pipil (kg)");
  tambahSetting_(st, "VD_JAM", 8, "Lama satu siklus vertical dryer (jam)");
  tambahSetting_(st, "VD_PENURUNAN_KA", 7, "Penurunan KA maksimal satu siklus vertical dryer (poin %)");
  tambahSetting_(st, "VD_TARGET_KA", 15, "Target KA pipil setelah vertical dryer (%)");
  perbaikiRumus();
  perbaruiRingkasanStok();
  var msg = "Vertical dryer siap. Perintah: !vd, !vd masuk [kg], !vd selesai [kg hasil] [KA hasil].";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// REGISTRASI DO, HARGA PABRIK, PENGINGAT
// ==========================================================
function formatSheetDOHP_(x) {
  x.getRange("C2:C").setNumberFormat("@");                     // No HP disimpan sebagai teks
  x.getRange("E2:E").setNumberFormat("dd/MM/yyyy");
  x.getRange("G2:G").setNumberFormat("dd/MM/yyyy");
  x.getRange("H2:H").setNumberFormat("#,##0");
  x.getRange("I2:I").setNumberFormat("dd/MM/yyyy HH:mm");
}

function buatSheetDO_(ss) {
  var defs = [["DO Tetap", HEADER_DO_TETAP], ["DO PMT", HEADER_DO_PMT], ["DO Umum", HEADER_DO_LAIN], ["Harga Pabrik", HEADER_HARGA]];
  defs.forEach(function (d) { buatSheet_(ss, d[0], d[1]); });

  formatSheetDOHP_(ss.getSheetByName("DO Tetap"));
  formatSheetDOHP_(ss.getSheetByName("DO PMT"));
  ss.getSheetByName("DO PMT").getRange("L2:M").setNumberFormat("#,##0");
  var u = ss.getSheetByName("DO Umum");
  u.getRange("D2:D").setNumberFormat("dd/MM/yyyy");
  u.getRange("F2:F").setNumberFormat("dd/MM/yyyy");
  u.getRange("G2:G").setNumberFormat("#,##0");
  var h = ss.getSheetByName("Harga Pabrik");
  h.getRange("A2:A").setNumberFormat("dd/MM/yyyy");
  h.getRange("C2:C").setNumberFormat("#,##0");
  h.getRange("G2:G").setNumberFormat("#,##0");
  h.getRange("I2:I").setNumberFormat("@");                       // jam penerimaan disimpan sebagai teks (16.30)

  try {   // daftar pilihan Status
    var aturan = SpreadsheetApp.newDataValidation().requireValueInList(["Aktif", "Nonaktif"], true).build();
    ss.getSheetByName("DO Tetap").getRange("F2:F").setDataValidation(aturan);
    ss.getSheetByName("DO PMT").getRange("F2:F").setDataValidation(aturan);
    u.getRange("E2:E").setDataValidation(aturan);
  } catch (e) {}
}

function settingDO_(st) {
  var s = function (k, v, ket) { tambahSetting_(st, k, v, ket); };
  s("PREFIX_LOT_TETAP", "TKT", "Awalan ID lot tongkol dari DO Tetap");
  s("PREFIX_LOT_PMT", "TKP", "Awalan ID lot tongkol dari DO PMT");
  s("PREFIX_LOT_UMUM", "TKU", "Awalan ID lot tongkol dari DO Umum");

  s("PENGINGAT_DO_AKTIF", "YA", "Pengingat mingguan ke DO Tetap: YA / TIDAK");
  s("PENGINGAT_DO_HARI", "Senin", "Hari pengiriman pengingat DO Tetap (Senin sampai Minggu)");
  s("PENGINGAT_DO_JAM", 8, "Jam mulai pengiriman (0-23, zona waktu spreadsheet)");
  s("PENGINGAT_DO_INTERVAL_MINGGU", 1, "Frekuensi: 1 = tiap minggu, 2 = tiap 2 minggu, dst");
  s("PENGINGAT_DO_LEWATI_YANG_SUDAH_KIRIM", "TIDAK", "YA = lewati DO Tetap yang sudah kirim jagung dalam 7 hari terakhir");
  s("PENGINGAT_DO_PESAN", DEF_PESAN.doIngat, "Isi pesan pengingat. {nama} diganti nama DO");

  s("PENGINGAT_HARGA_AKTIF", "YA", "Pengingat update harga pabrik (ke grup): YA / TIDAK");
  s("PENGINGAT_HARGA_HARI", "Senin", "Hari pengiriman pengingat harga");
  s("PENGINGAT_HARGA_JAM", 8, "Jam mulai pengiriman (0-23)");
  s("PENGINGAT_HARGA_INTERVAL_MINGGU", 1, "Frekuensi: 1 = tiap minggu, 2 = tiap 2 minggu, dst");
  s("PENGINGAT_HARGA_LEWATI_JIKA_SUDAH_UPDATE", "YA", "YA = tidak mengingatkan bila harga sudah diperbarui dalam periode ini");
  s("PENGINGAT_HARGA_PESAN", DEF_PESAN.hargaIngat, "Isi pengingat. {daftar} diganti harga terakhir; {tanggal} dan {hari} juga tersedia");

  s("PEMBULATAN_BERAT_BAYAR", "TERDEKAT", "Pembulatan berat bayar ke kg bulat: TERDEKAT (1.491,5 jadi 1.492) atau ATAS (selalu ke atas)");
  s("HARGA_LABEL_PEMBELIAN", "Tongkol", "Label harga di sheet Harga Pabrik yang dipakai menghitung nilai pembelian lot (satu harga untuk semua DO)");
  s("HARGA_KIRIM_KE", "GRUP,DO_TETAP,DO_PMT", "Tujuan notifikasi harga baru, pisahkan dengan koma: GRUP, DO_TETAP, DO_PMT");
  s("HARGA_KIRIM_MODE", "SEGERA", "SEGERA = kirim begitu harga ditulis di sheet; PER_JAM = digabung dan dikirim tiap jam");
  s("HARGA_KA_MAKS", 27, "KA maksimal yang diterima (%), tampil di pesan harga. Bisa ditimpa per pengumuman: !harga 4400 ka 28");
  tambahSettingTeks_(st, "HARGA_JAM_TERIMA", "16.30", "Batas jam penerimaan (WIB), tampil di pesan harga. Ketik sebagai teks, mis. 16.30");
  s("HARGA_PESAN_BARU", DEF_PESAN.hargaBaru, "Isi pesan harga baru. Tersedia: {hari} {tanggal} {harga} {harga_rp} {ka} {jam} {selisih} {daftar} {keterangan}");
}

var JUDUL_FORM_DO = "Registrasi DO";

function isiFormDO_(f) {
  var specs = [
    ["Jenis DO", function () {
      f.addListItem().setTitle("Jenis DO").setChoiceValues(["DO Tetap", "DO PMT", "DO Umum"]).setRequired(true);
    }],
    ["Nama DO", function () { f.addTextItem().setTitle("Nama DO").setRequired(true); }],
    ["No HP", function () {
      f.addTextItem().setTitle("No HP").setHelpText("Wajib untuk DO Tetap dan DO PMT (pengingat dan info harga). Contoh: 081234567890").setRequired(false);
    }],
    ["Lahan / Lokasi", function () { f.addTextItem().setTitle("Lahan / Lokasi").setRequired(false); }],
    ["Catatan", function () { f.addParagraphTextItem().setTitle("Catatan").setRequired(false); }]
  ];
  for (var k = 0; k < specs.length; k++) {
    var spec = specs[k];
    var ok = coba_(function () {
      var ada = f.getItems().map(function (i) { return i.getTitle(); });
      if (ada.indexOf(spec[0]) < 0) spec[1]();
    });
    if (!ok) return false;
    Utilities.sleep(300);
  }
  return true;
}

function bangunFormDO_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(NAMA_RESP.reg);
  var form = null, formAda = !!(sh && sh.getFormUrl());
  if (formAda) {
    form = FormApp.openByUrl(sh.getFormUrl());
  } else {
    var it = DriveApp.getFilesByName(JUDUL_FORM_DO);
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() === "application/vnd.google-apps.form") { form = FormApp.openById(f.getId()); break; }
    }
    if (!form) form = FormApp.create(JUDUL_FORM_DO);
  }
  if (!isiFormDO_(form)) { Logger.log("Form Registrasi DO belum lengkap. Jalankan lagi."); return false; }
  if (!formAda) {
    var sebelum = ss.getSheets().map(function (x) { return x.getName(); });
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(3000);
    var baru = ss.getSheets().filter(function (x) { return sebelum.indexOf(x.getName()) < 0; })[0];
    if (baru) baru.setName(NAMA_RESP.reg);
  }
  return true;
}

// Jalankan SEKALI pada spreadsheet yang sudah jalan (aman diulang).
function migrasiDO() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  if (!st) throw new Error('Sheet "Settings" tidak ditemukan.');
  buatSheetDO_(ss);

  var si = ss.getSheetByName("Inbound Tongkol");
  if (!si) throw new Error('Sheet "Inbound Tongkol" tidak ditemukan.');
  if (si.getMaxColumns() < 11) si.insertColumnsAfter(si.getMaxColumns(), 11 - si.getMaxColumns());
  si.getRange("J1:K1").setValues([["Jenis DO", "ID DO"]]).setFontWeight("bold").setBackground("#d9ead3");

  settingDO_(st);
  var ok1 = bangunFormTimbang_();
  var ok2 = bangunFormDO_();
  tulisLinkForm_();
  pasangTrigger_();

  var msg = (ok1 && ok2)
    ? "Migrasi DO selesai. Sheet DO Tetap, DO PMT, DO Umum, dan Harga Pabrik dibuat; Form Timbang punya pertanyaan Jenis DO; link Form Registrasi DO ada di Settings."
    : "Form belum lengkap (timeout). Jalankan migrasiDO sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

function ubahSetting_(st, key, nilai, ket) {
  var d = st.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) {
    if (d[i][0] === key) {
      st.getRange(i + 1, 2).setValue(nilai);
      if (ket) st.getRange(i + 1, 3).setValue(ket);
      return;
    }
  }
  st.appendRow([key, nilai, ket || ""]);
}

// Menambah kolom No HP (dan Pengingat Terakhir) ke sheet DO PMT yang sudah ada, lalu
// menjadikan DO PMT penerima notifikasi harga. Jalankan SEKALI (aman diulang).
function migrasiDOPMT() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings"), sh = ss.getSheetByName("DO PMT");
  if (!sh || !st) throw new Error('Sheet "DO PMT" atau "Settings" belum ada. Jalankan migrasiDO dulu.');

  var header = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  if (header[2] === "Lahan / Lokasi") {              // tata letak lama (tanpa No HP)
    sh.insertColumnBefore(3);                         // C: No HP
    sh.insertColumnBefore(9);                         // I: Pengingat Terakhir (Catatan jadi kolom J)
    var last = sh.getLastRow();
    if (last > 1) {                                   // pindahkan "No HP: ..." dari Catatan ke kolom No HP
      var cat = sh.getRange(2, 10, last - 1, 1).getValues(), hp = [], cat2 = [];
      cat.forEach(function (r) {
        var t = String(r[0] || ""), m = t.match(/No HP:\s*(\d+)/);
        hp.push([m ? m[1] : ""]);
        cat2.push([t.replace(/\s*\|?\s*No HP:\s*\d+/, "").replace(/^\s*\|\s*/, "").trim()]);
      });
      sh.getRange(2, 3, last - 1, 1).setValues(hp);
      sh.getRange(2, 10, last - 1, 1).setValues(cat2);
    }
  }
  sh.getRange(1, 1, 1, 10).setValues([HEADER_DO_TETAP]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  formatSheetDOHP_(sh);

  ubahSetting_(st, "HARGA_KIRIM_KE", "GRUP,DO_TETAP,DO_PMT", "Tujuan notifikasi harga baru, pisahkan dengan koma: GRUP, DO_TETAP, DO_PMT");

  try {   // perbarui petunjuk pada form Registrasi DO
    var rs = ss.getSheetByName(NAMA_RESP.reg);
    if (rs && rs.getFormUrl()) {
      FormApp.openByUrl(rs.getFormUrl()).getItems().forEach(function (i) {
        if (i.getTitle() === "No HP") i.asTextItem().setHelpText("Wajib untuk DO Tetap dan DO PMT (pengingat dan info harga). Contoh: 081234567890");
      });
    }
  } catch (e) { Logger.log("Petunjuk form belum diperbarui: " + e.message); }

  var msg = "DO PMT sekarang punya kolom No HP dan menerima notifikasi harga. Isi No HP DO PMT di sheet DO PMT.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Mengubah sheet "Harga Pabrik" menjadi harga PEMBELIAN dari DO (kolom B: bentuk / jenis DO, bukan nama pabrik).
// Jalankan SEKALI (aman diulang). Baris lama yang berisi nama pabrik (mis. Pokphand) sebaiknya dihapus manual.
function migrasiHargaPembelian() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings"), sh = ss.getSheetByName("Harga Pabrik");
  if (!sh || !st) throw new Error('Sheet "Harga Pabrik" atau "Settings" belum ada. Jalankan migrasiDO dulu.');
  sh.getRange("B1").setValue(HEADER_HARGA[1]);

  // perbarui templat pengingat hanya jika masih berupa teks bawaan lama (tidak menimpa teks yang sudah kamu ubah)
  var lama = [
    "⏰ *Pengingat update harga pembelian pabrik*\nHarga terakhir diperbarui {tanggal} ({hari} hari lalu):\n{daftar}\nUpdate dengan: !harga [pabrik] [harga]",
    "⏰ *Pengingat update harga pembelian pabrik*\nHarga terakhir yang tercatat:\n{daftar}\nUpdate dengan: !harga [pabrik] [harga]"
  ];
  var d = st.getDataRange().getValues(), diganti = false;
  for (var i = 0; i < d.length; i++) {
    if (d[i][0] === "PENGINGAT_HARGA_PESAN" && lama.indexOf(String(d[i][1])) > -1) {
      ubahSetting_(st, "PENGINGAT_HARGA_PESAN", DEF_PESAN.hargaIngat);
      diganti = true;
    }
  }
  var msg = "Sheet Harga Pabrik sekarang untuk harga pembelian dari DO." + (diganti ? " Templat pengingat diperbarui." : "") +
            " Catat dengan: !harga tongkol 4400. Hapus baris uji lama yang berisi nama pabrik, bila ada.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Menambah kolom Harga Beli dan Nilai Pembelian ke Inbound Tongkol, lalu menghitung lot yang sudah ada.
// Jalankan SEKALI (aman diulang). Pastikan harga sudah dicatat: !harga tongkol 4400
function migrasiNilaiPembelian() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings"), si = ss.getSheetByName("Inbound Tongkol");
  if (!si || !st) throw new Error('Sheet "Inbound Tongkol" atau "Settings" tidak ditemukan.');
  if (si.getMaxColumns() < 13) si.insertColumnsAfter(si.getMaxColumns(), 13 - si.getMaxColumns());
  si.getRange("L1:M1").setValues([["Harga Beli (Rp/kg)", "Nilai Pembelian (Rp)"]]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  si.getRange("L2:M").setNumberFormat("#,##0");
  tambahSetting_(st, "HARGA_LABEL_PEMBELIAN", "Tongkol", "Label harga di sheet Harga Pabrik yang dipakai menghitung nilai pembelian lot (satu harga untuk semua DO)");
  hitungUlangNilaiPembelian();
}

// ==========================================================
// MIGRASI RUMUS HIDUP: ganti angka mati menjadi rumus di semua sheet. Jalankan SEKALI (aman diulang).
// Sesudahnya, memperbaiki data secara manual (nama, berat, KA, harga) menjalar ke sheet lain secara otomatis.
// ==========================================================
function migrasiRumusHidup() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive();
  buatSheet_(ss, "Penyesuaian", HEADER_ADJ);
  var si = ss.getSheetByName("Inbound Tongkol");
  if (si) {
    if (si.getMaxColumns() < 13) si.insertColumnsAfter(si.getMaxColumns(), 13 - si.getMaxColumns());
    si.getRange("J1:M1").setValues([["Jenis DO", "ID DO", "Harga Beli (Rp/kg)", "Nilai Pembelian (Rp)"]]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  }
  var pn = ss.getSheetByName("Penempatan");
  if (pn && pn.getMaxColumns() < 9) pn.insertColumnsAfter(pn.getMaxColumns(), 9 - pn.getMaxColumns());

  terapkanRumusSemua_();
  perbaruiRingkasan_();
  pasangTrigger_();           // pembaruan ringkasan per jam tidak diperlukan lagi

  var msg = "Rumus sudah dipasang di semua sheet dan Ringkasan Stok berisi rumus. " +
            "Denah diperbarui manual lewat menu Gudang Jagung > Update Denah.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ==========================================================
// REKAP DO PMT: kolom Petani / Lahan, rekap per DO PMT dan per petani. Jalankan SEKALI (aman diulang).
// ==========================================================
function migrasiRekapPMT() {
  gantiNamaSheet_();
  var ss = SpreadsheetApp.getActive();
  var si = ss.getSheetByName("Inbound Tongkol"), sp = ss.getSheetByName("DO PMT");
  if (!si) throw new Error('Sheet "Inbound Tongkol" tidak ditemukan.');
  if (!sp) throw new Error('Sheet "DO PMT" belum ada. Jalankan migrasiDO dulu.');

  if (si.getMaxColumns() < 16) si.insertColumnsAfter(si.getMaxColumns(), 16 - si.getMaxColumns());
  si.getRange("N1:P1").setValues([["Petani / Lahan", "Kunci PMT (otomatis)", "Urutan PMT (otomatis)"]]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  si.getRange("O1:P1").setBackground("#eeeeee");

  if (sp.getMaxColumns() < 13) sp.insertColumnsAfter(sp.getMaxColumns(), 13 - sp.getMaxColumns());
  sp.getRange("K1:M1").setValues([["Jumlah Petani / Lahan", "Total Berat Bayar (kg)", "Nilai Pembelian (Rp)"]]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  sp.getRange("L2:M").setNumberFormat("#,##0");

  terapkanRumusSemua_();
  perbaruiRekapPMT_();
  var ok = bangunFormTimbang_();
  tulisLinkForm_();

  var msg = ok ? "Rekap DO PMT siap. Form Timbang kini punya isian Petani / Lahan. Pada lot DO PMT: Asal = nama DO (mis. Si A), Petani / Lahan = asal jagungnya."
               : "Form Timbang belum lengkap (timeout). Jalankan migrasiRekapPMT sekali lagi.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Seperti tambahSetting_, tetapi nilai disimpan sebagai TEKS (supaya "16.30" tidak berubah jadi angka 16,3).
function tambahSettingTeks_(st, key, nilai, ket) {
  var d = st.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) if (d[i][0] === key) return;
  st.appendRow([key, "", ket || ""]);
  st.getRange(st.getLastRow(), 2).setNumberFormat("@").setValue(nilai);
}

// Format pesan harga PMT: kolom KA Maks dan Batas Jam di Harga Pabrik, pengaturan baru, dan templat pesan.
// Templat hanya diganti bila masih berupa teks bawaan lama (teks yang sudah Anda ubah tidak ditimpa).
function migrasiPesanHarga() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings"), sh = ss.getSheetByName("Harga Pabrik");
  if (!sh || !st) throw new Error('Sheet "Harga Pabrik" atau "Settings" belum ada. Jalankan migrasiDO dulu.');
  if (sh.getMaxColumns() < 9) sh.insertColumnsAfter(sh.getMaxColumns(), 9 - sh.getMaxColumns());
  sh.getRange("H1:I1").setValues([["KA Maks (%)", "Batas Jam Terima"]]).setFontWeight("bold").setBackground("#d9ead3").setWrap(true);
  sh.getRange("I2:I").setNumberFormat("@");

  tambahSetting_(st, "HARGA_KA_MAKS", 27, "KA maksimal yang diterima (%), tampil di pesan harga. Bisa ditimpa per pengumuman: !harga 4400 ka 28");
  tambahSettingTeks_(st, "HARGA_JAM_TERIMA", "16.30", "Batas jam penerimaan (WIB), tampil di pesan harga. Ketik sebagai teks, mis. 16.30");

  var lama = "📢 *UPDATE HARGA PEMBELIAN PABRIK*\nBerlaku: {tanggal}\n{daftar}\n{keterangan}";
  var d = st.getDataRange().getValues(), diganti = false, ada = false;
  for (var i = 0; i < d.length; i++) {
    if (d[i][0] !== "HARGA_PESAN_BARU") continue;
    ada = true;
    var v = String(d[i][1]).replace(/\r/g, "");
    if (v === "" || v === lama) {
      ubahSetting_(st, "HARGA_PESAN_BARU", DEF_PESAN.hargaBaru, "Isi pesan harga baru. Tersedia: {hari} {tanggal} {harga} {harga_rp} {ka} {jam} {selisih} {daftar} {keterangan}");
      diganti = true;
    }
  }
  if (!ada) { tambahSetting_(st, "HARGA_PESAN_BARU", DEF_PESAN.hargaBaru, "Isi pesan harga baru. Tersedia: {hari} {tanggal} {harga} {harga_rp} {ka} {jam} {selisih} {daftar} {keterangan}"); diganti = true; }
  var msg = diganti ? "Format pesan harga PMT sudah dipasang. Coba: !harga 4400 ka 27 jam 16.30 mulai 12/11/2026"
                    : "Kolom dan pengaturan baru sudah ditambah. Templat HARGA_PESAN_BARU Anda tidak diubah karena sudah Anda ganti sendiri; kosongkan sel itu lalu jalankan migrasiPesanHarga lagi bila ingin memakai format PMT.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// Berat bayar dibulatkan ke kg bulat (nilai = berat bayar x harga). Memasang ulang rumus pada semua lot. Jalankan SEKALI (aman diulang).
function migrasiPembulatan() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings"), si = ss.getSheetByName("Inbound Tongkol");
  if (!st || !si) throw new Error('Sheet "Settings" atau "Inbound Tongkol" tidak ditemukan.');
  tambahSetting_(st, "PEMBULATAN_BERAT_BAYAR", "TERDEKAT", "Pembulatan berat bayar ke kg bulat: TERDEKAT (1.491,5 jadi 1.492) atau ATAS (selalu ke atas)");
  var last = si.getLastRow();
  if (last >= 2) terapkanRumus_("Inbound Tongkol", 2, last);
  SpreadsheetApp.flush();
  var msg = "Berat bayar kini bilangan bulat dan nilai pembelian dihitung dari berat bayar itu, pada " + Math.max(last - 1, 0) + " lot.";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}
