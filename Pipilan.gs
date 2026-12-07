// ==========================================================
// PEMBELIAN JAGUNG PIPILAN
// Pabrik juga menerima jagung pipilan dari DO. Pipil yang dibeli:
//  - dicatat di sheet "Inbound Pipil" (lewat form "Timbang Pipil Masuk"), tidak lewat dryer/proses
//  - langsung menjadi lot di "Lot Pipil" (awalan PB), jadi ikut stok pipil, FIFO pengiriman, dan vertical dryer
//  - refraksi memakai sheet "Tabel Refraksi Pipil" (tabel resmi PMT), harga memakai baris "Pipil" di "Harga Pabrik"
// ==========================================================

var JUDUL_FORM_PIPIL = "Timbang Pipil Masuk";
var HEADER_PIPIL = ["ID Lot", "Tanggal", "Asal (Nama DO)", "Berat Timbang (kg)", "KA (%)", "Refraksi KA (%)", "Berat Bayar (kg)",
                    "Jenis DO", "ID DO", "Harga Beli (Rp/kg)", "Nilai Pembelian (Rp)", "Petani / Lahan"];

// Tabel refraksi pipil (dokumen "Tabel Refraksi Harga" PMT): [KA sampai (%), potongan (%), keterangan]
// KA sampai 17,00 tidak dipotong. Baris terakhir (KA sampai kosong) berlaku untuk KA di atas 30%;
// tabel resmi berhenti di 30%, jadi nilainya (20%) adalah dugaan konservatif: UBAH sesuai kebijakan.
var DATA_TABEL_PIPIL = [
  [16, 0, "KA 0,10 - 16,00"], [16.5, 0, "KA 16,01 - 16,50"], [17, 0, "KA 16,51 - 17,00"],
  [17.5, 0.6, "KA 17,01 - 17,50"], [18, 1.2, "KA 17,51 - 18,00"], [18.5, 1.8, "KA 18,01 - 18,50"], [19, 2.4, "KA 18,51 - 19,00"],
  [19.5, 3.0, "KA 19,01 - 19,50"], [20, 3.6, "KA 19,51 - 20,00"], [20.5, 4.2, "KA 20,01 - 20,50"], [21, 4.8, "KA 20,51 - 21,00"],
  [21.5, 5.4, "KA 21,01 - 21,50"], [22, 6.0, "KA 21,51 - 22,00"], [22.5, 6.6, "KA 22,01 - 22,50"], [23, 7.2, "KA 22,51 - 23,00"],
  [23.5, 7.8, "KA 23,01 - 23,50"], [24, 8.4, "KA 23,51 - 24,00"], [24.5, 9.0, "KA 24,01 - 24,50"], [25, 9.6, "KA 24,51 - 25,00"],
  [25.5, 11.2, "KA 25,01 - 25,50"], [26, 12.2, "KA 25,51 - 26,00"], [26.5, 13.2, "KA 26,01 - 26,50"], [27, 14.2, "KA 26,51 - 27,00"],
  [27.5, 15.2, "KA 27,01 - 27,50"], [28, 16.2, "KA 27,51 - 28,00"], [28.5, 17.6, "KA 28,01 - 28,50"], [29, 18.4, "KA 28,51 - 29,00"],
  [29.5, 19.2, "KA 29,01 - 29,50"], [30, 20.0, "KA 29,51 - 30,00"],
  ["", 20.0, "KA di atas 30 (tidak ada di tabel resmi; dipakai potongan tertinggi, ubah sesuai kebijakan)"]
];

function refraksiPipil_(ka) { return refraksiDariTabel_(ka, "Tabel Refraksi Pipil"); }

// ---------- FORM: TIMBANG PIPIL MASUK ----------
function onTimbangPipil(e) {
  var s = sh_("Inbound Pipil");
  if (!s) throw new Error('Sheet "Inbound Pipil" belum ada. Jalankan migrasiPipilan.');
  var tgl = tgl_(fv_(e, "Tanggal")), asal = fv_(e, "Asal"), petani = fv_(e, "Petani / Lahan");
  var jenisDO = jenisDO_(fv_(e, "Jenis DO"));
  var berat = num_(fv_(e, "Berat timbang (kg)")), ka = num_(fv_(e, "KA (%)"));
  if (!(berat > 0)) return wa_("❌ Pipil ditolak: berat timbang harus lebih dari 0.");

  var id = genId_(s, String(setting_("PREFIX_LOT_PIPIL", "PB")));
  var r = s.getLastRow() + 1;
  s.getRange(r, 1, 1, 5).setValues([[id, tgl, asal, berat, ka]]);
  if (s.getMaxColumns() < 12) s.insertColumnsAfter(s.getMaxColumns(), 12 - s.getMaxColumns());
  s.getRange(r, 8).setValue(jenisDO ? DO_JENIS[jenisDO].nama : "");
  s.getRange(r, 12).setValue(petani);
  terapkanRumus_("Inbound Pipil", r, r);               // refraksi, bayar, ID DO, harga, nilai = rumus
  var reg = catatKirimDO_(jenisDO, asal, tgl, berat);

  var sl = sh_("Lot Pipil"), rl = sl.getLastRow() + 1;  // lot pipil dibeli: langsung masuk stok pipil
  sl.getRange(rl, 1).setValue(id);
  terapkanRumus_("Lot Pipil", rl, rl);                 // tanggal, asal, hasil, KA, terkirim, sisa = rumus
  SpreadsheetApp.flush();

  var ref = refraksiPipil_(ka);
  var bayar = hitungBayar_(berat, ref.persen), potong = berat - bayar;
  var hb = cariHarga_(daftarHargaBeli_("HARGA_LABEL_PIPIL", "Pipil"), tgl);
  var nilai = hb ? Math.round(bayar * hb.harga) : "";
  var hargaTeks = hb ? "💵 Harga beli Rp " + rb_(hb.harga) + "/kg → *Rp " + rb_(nilai) + "*\n"
                     : "ℹ️ Harga beli pipil belum diatur untuk tanggal ini (catat: !harga pipil 5800)\n";
  var pesan = "🌾 *PIPIL MASUK (PEMBELIAN)*\n━━━━━━━━━━━━━━━━\n" +
    "🆔 Lot: *" + id + "*\n📍 Asal: " + asal + (jenisDO ? " (" + DO_JENIS[jenisDO].nama + ")" : "") + "\n" +
    (petani ? "🌱 Petani/Lahan: " + petani + "\n" : "") +
    "📦 Berat timbang (stok fisik): *" + fmt_(berat, 0) + " kg* (" + fmt_(berat / 1000, 2) + " ton)\n" +
    "💧 KA: *" + fmt_(ka) + "%*" + (ref.persen > 0 ? " → refraksi " + fmt_(ref.persen, 2) + "%" : "") + "\n" +
    "✂️ Total refraksi: *" + fmt_(ref.persen, 2) + "%*" + (potong > 0 ? " (-" + fmt_(potong, 0) + " kg)" : "") + "\n" +
    "💰 *Dasar bayar: " + fmt_(bayar, 0) + " kg*\n" + hargaTeks + reg.teks +
    "✅ Masuk stok pipil, siap dikirim (FIFO).\n━━━━━━━━━━━━━━━━";
  if (!ref.ok) pesan += "\n⚠️ Sheet \"Tabel Refraksi Pipil\" belum ada atau kosong. Jalankan migrasiPipilan. Dasar bayar sementara tanpa potongan.";
  if (ref.luar) pesan += "\n⚠️ KA di atas batas tabel refraksi pipil: dipakai potongan " + fmt_(ref.persen, 2) + "%. Mohon konfirmasi apakah pipil ini diterima.";
  var tempatTeks = String(fv_(e, "Ditaruh di") || ""), mDryer = tempatTeks.match(/dryer\s*(\d+)/i), batas = Number(setting_("BDP_BATAS_KA", 17));
  if (mDryer && sh_("Bed Dryer Pipil")) {
    var hasilBd = bdpMasuk_(id, "Dryer " + mDryer[1], "form");
    pesan += /^❌/.test(hasilBd) ? "\n⚠️ Tidak masuk bed dryer, pipil tetap di stok siap kirim:\n" + hasilBd : "\n\n" + hasilBd;
  } else if (ka > batas && sh_("Bed Dryer Pipil")) {
    pesan += "\n💡 KA di atas " + batas + "%: bila perlu dikeringkan, catat dengan: !bdp masuk " + id + " dryer [N]";
  }
  var kaMax = Number(setting_("HARGA_KA_MAKS_PIPIL", 30));
  if (kaMax && ka > kaMax) pesan += "\n⚠️ *KA di atas batas penerimaan (" + kaMax + "%)*";
  if (jenisDO === "pmt" && !petani) pesan += "\n⚠️ Petani/Lahan belum diisi.";
  wa_(pesan);
}

// ---------- FORM & SHEET ----------
function isiFormPipil_(f) {
  var angka = "Angka saja, tanpa titik ribuan (contoh: 5000 atau 17,5)";
  var specs = [
    ["Tanggal", function () { f.addDateItem().setTitle("Tanggal").setRequired(true); }],
    ["Jenis DO", function () {
      f.addListItem().setTitle("Jenis DO").setChoiceValues(["DO Tetap", "DO PMT", "DO Umum"]).setRequired(true);
    }],
    ["Asal", function () { f.addTextItem().setTitle("Asal").setHelpText("Nama DO sesuai registrasi").setRequired(true); }],
    ["Petani / Lahan", function () {
      f.addTextItem().setTitle("Petani / Lahan").setHelpText("Untuk DO PMT: nama petani atau lahan yang dikumpulkan.").setRequired(false);
    }],
    ["Berat timbang (kg)", function () {
      f.addTextItem().setTitle("Berat timbang (kg)").setHelpText("Berat pipil hasil timbang, sebelum refraksi. " + angka).setRequired(true);
    }],
    ["KA (%)", function () { f.addTextItem().setTitle("KA (%)").setHelpText(angka).setRequired(true); }],
    ["Ditaruh di", function () {
      var pil = ["Gudang / Lantai"], n = Number(setting_("DRYER_JUMLAH", 3)) || 3;
      for (var i = 1; i <= n; i++) pil.push("Dryer " + i);
      f.addListItem().setTitle("Ditaruh di").setHelpText("Pipil KA tinggi bisa dikeringkan di bed dryer. Pilih Gudang / Lantai bila tidak dikeringkan.").setChoiceValues(pil).setRequired(false);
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

function bangunFormPipil_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(NAMA_RESP.pipil);
  var form = null, formAda = !!(sh && sh.getFormUrl());
  if (formAda) {
    form = FormApp.openByUrl(sh.getFormUrl());
  } else {
    var it = DriveApp.getFilesByName(JUDUL_FORM_PIPIL);
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() === "application/vnd.google-apps.form") { form = FormApp.openById(f.getId()); break; }
    }
    if (!form) form = FormApp.create(JUDUL_FORM_PIPIL);
  }
  if (!isiFormPipil_(form)) { Logger.log("Form Timbang Pipil belum lengkap. Jalankan lagi."); return false; }
  if (!formAda) {
    var sebelum = ss.getSheets().map(function (x) { return x.getName(); });
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(3000);
    var baru = ss.getSheets().filter(function (x) { return sebelum.indexOf(x.getName()) < 0; })[0];
    if (baru) baru.setName(NAMA_RESP.pipil);
  }
  return true;
}

function isiTabelRefraksiPipil_(sh) {
  if (sh.getLastRow() > 1) return false;                 // sudah berisi: jangan timpa perubahan manual
  var baris = DATA_TABEL_PIPIL.map(function (x) { return [x[0], x[1], x[2]]; });
  sh.getRange(2, 1, baris.length, 3).setValues(baris);
  return true;
}

function settingPipil_(st) {
  var s = function (k, v, ket) { tambahSetting_(st, k, v, ket); };
  s("PEMBULATAN_BERAT_BAYAR", "TERDEKAT", "Pembulatan berat bayar ke kg bulat: TERDEKAT (1.491,5 jadi 1.492) atau ATAS (selalu ke atas)");
  s("PREFIX_LOT_PIPIL", "PB", "Awalan ID lot pipil yang dibeli dari DO");
  s("HARGA_LABEL_PIPIL", "Pipil", "Label harga di sheet Harga Pabrik untuk pipil (mis. !harga pipil 5800)");
  s("HARGA_KA_DASAR_PIPIL", 17, "KA dasar harga pipil (%), tampil di pesan harga pipil. KA di atas ini dikenakan refraksi. Bisa ditimpa per pengumuman: !harga pipil 6400 ka 17");
  s("HARGA_KA_MAKS_PIPIL", 30, "KA maksimal pipil yang diterima (%), sesuai ujung Tabel Refraksi Pipil. Jadi batas peringatan di pesan lot dan tampil di pesan harga ({ka_maks})");
  var ketTpl = "Isi notifikasi harga pipil. {hari} {tanggal} {harga} {harga_rp} {ka} {ka_maks} {jam} {selisih} {daftar} {keterangan}";
  s("HARGA_PESAN_PIPIL", DEF_PESAN.hargaPipil, ketTpl);
  var d = st.getDataRange().getValues();                                   // templat bawaan versi lama diganti; templat buatan sendiri tidak disentuh
  for (var i = 0; i < d.length; i++)
    if (d[i][0] === "HARGA_PESAN_PIPIL" && String(d[i][1]).replace(/\r/g, "") === DEF_PESAN.hargaPipilLama) ubahSetting_(st, "HARGA_PESAN_PIPIL", DEF_PESAN.hargaPipil, ketTpl);
}

// Jalankan SEKALI (aman diulang): menyiapkan pembelian pipilan.
function migrasiPipilan() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  if (!st) throw new Error('Sheet "Settings" tidak ditemukan.');
  ["Lot Pipil", "Harga Pabrik", "DO Tetap", "DO PMT", "DO Umum"].forEach(function (n) {
    if (!ss.getSheetByName(n)) throw new Error('Sheet "' + n + '" belum ada. Jalankan migrasi sebelumnya dulu.');
  });
  var tr = buatSheet_(ss, "Tabel Refraksi Pipil", ["KA sampai (%)", "Refraksi / Potongan Berat (%)", "Keterangan"]);
  var diisi = isiTabelRefraksiPipil_(tr);
  buatSheet_(ss, "Inbound Pipil", HEADER_PIPIL);
  settingPipil_(st);
  siapkanBedDryerPipil_(ss, st);

  var judulBaru = function (nama, kol, teks) {
    ss.getSheetByName(nama).getRange(1, kol).setValue(teks).setFontWeight("bold").setBackground("#d9ead3");
  };
  judulBaru("DO Tetap", 11, "Pipil Dibeli (kg)");
  judulBaru("DO PMT", 14, "Pipil Dibeli (kg)"); judulBaru("DO PMT", 15, "Nilai Pipil (Rp)");
  judulBaru("DO Umum", 9, "Pipil Dibeli (kg)");

  var ok = bangunFormPipil_();
  tulisLinkForm_();
  pasangTrigger_();
  terapkanRumusSemua_();                                   // Lot Pipil dan sheet DO ikut membaca Inbound Pipil
  try { perbaruiRingkasan_(); } catch (e) { Logger.log("Ringkasan: " + e.message); }

  var msg = (ok ? "Pembelian pipilan siap. " : "Form Timbang Pipil belum lengkap (timeout), jalankan migrasiPipilan sekali lagi. ") +
    (diisi ? "Tabel Refraksi Pipil diisi dari tabel resmi (KA di atas 30% memakai dugaan 20%, silakan cek). " : "Tabel Refraksi Pipil yang sudah ada tidak diubah. ") +
    "Link form ada di Settings (LINK_FORM_PIPIL). Umumkan harga dengan: !harga pipil [harga] ka 17 jam 16.30 (KA 17 = KA dasar harga, di atasnya kena refraksi).";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}
