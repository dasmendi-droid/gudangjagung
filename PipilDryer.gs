// ==========================================================
// PIPIL BELI DI BED DRYER
// Pipil yang dibeli dengan KA tinggi (di atas ~17%) bisa dikeringkan di bed dryer. Selama di dryer:
//  - pipil TIDAK ikut stok siap kirim dan tidak dialokasikan FIFO (stok lot dikurangi lewat sheet Penyesuaian,
//    sama seperti vertical dryer)
//  - memakai kapasitas dryer yang sama dengan tongkol; satu dryer hanya berisi satu jenis (pipil atau tongkol)
// Saat selesai (!bdp selesai), muncul lot hasil (awalan BD) di Lot Pipil dengan kg dan KA ESTIMASI. Tidak ada timbang
// ulang; berat sebenarnya ditimbang saat kirim. Estimasi: KA turun BDP_PENURUNAN_KA poin per siklus (tidak di bawah
// BDP_TARGET_KA), berat hasil = berat masuk x (100 - KA masuk) / (100 - KA hasil).
// ==========================================================

var HEADER_BDP = ["ID Batch", "Waktu Masuk", "Dryer", "Lot Pipil Asal", "Kg Masuk", "KA Masuk (%)", "Status",
                  "Waktu Selesai", "KA Hasil (est. %)", "Kg Hasil (est.)", "Susut (kg)", "Catatan"];

function bdpCfg_() {
  var d = dryerCfg_();
  return {
    kapasitas: d.kapasitas,
    jam: Number(setting_("BDP_JAM", d.jam)) || d.jam,
    turunKa: Number(setting_("BDP_PENURUNAN_KA", d.turunKa)) || d.turunKa,
    target: Number(setting_("BDP_TARGET_KA", 15)) || 15
  };
}

function bdpBatchAktif_() {
  var sb = sh_("Bed Dryer Pipil"), out = [];
  if (!sb) return out;
  var d = sb.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0] || String(d[i][6]).trim() !== "Mengeringkan") continue;
    out.push({ row: i + 1, id: String(d[i][0]), waktu: d[i][1], dryer: String(d[i][2]), lot: String(d[i][3]),
               kg: Number(d[i][4]) || 0, ka: Number(d[i][5]) || 0 });
  }
  return out;
}

function bdpTerisi_() {                                  // {"Dryer 1": kg pipil yang sedang dikeringkan}
  var m = {};
  bdpBatchAktif_().forEach(function (b) { m[b.dryer] = (m[b.dryer] || 0) + b.kg; });
  return m;
}

function bdpEstimasi_(kg, kaMasuk, cfg, kaManual) {
  var ka = (kaManual !== null && kaManual !== undefined) ? kaManual
         : (kaMasuk <= cfg.target ? kaMasuk : Math.max(cfg.target, kaMasuk - cfg.turunKa));
  var berat = (ka >= 100) ? kg : kg * (100 - kaMasuk) / (100 - ka);
  return { ka: ka, kg: berat };
}

// Masukkan lot pipil (seluruh sisanya) ke bed dryer.
function bdpMasuk_(idLot, dryerTeks, pengirim) {
  var cfg = bdpCfg_(), tempat = normTempat_(dryerTeks), valid = namaTempat_();
  if (!/^Dryer \d+$/.test(tempat) || valid.indexOf(tempat) < 0)
    return "❌ Dryer tidak dikenal. Pilihan: " + valid.filter(function (t) { return t !== "Lantai"; }).join(", ") + ".";
  var sb = sh_("Bed Dryer Pipil"), sp = sh_("Penyesuaian");
  if (!sb || !sp) return '❌ Sheet "Bed Dryer Pipil" belum ada. Jalankan migrasiPipilan.';
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var kunci = String(idLot).trim().toUpperCase();
    var x = daftarSisaPipil_().filter(function (l) { return l.lot.toUpperCase() === kunci; })[0];
    if (!x) return "❌ Lot pipil " + idLot + " tidak ditemukan.";
    if (x.sisa <= 0.001) return "❌ Lot " + x.lot + " tidak punya sisa stok (mungkin sudah dikirim atau sedang di dryer).";

    var tongkol = 0;
    if (sh_("Penempatan")) bacaPenempatan_().forEach(function (s) { if (s.status === "Di Tempat" && s.tempat === tempat) tongkol += s.kg; });
    if (tongkol > 0.001)
      return "❌ " + tempat + " berisi tongkol (" + fmt_(tongkol, 0) + " kg). Pipil dan tongkol tidak boleh bercampur dalam satu dryer.";
    var terisi = bdpTerisi_()[tempat] || 0;
    if (x.sisa + terisi > cfg.kapasitas + 0.001)
      return "❌ Kapasitas " + tempat + " tidak cukup: terisi pipil " + fmt_(terisi, 0) + " kg, lot " + x.lot + " " + fmt_(x.sisa, 0) +
             " kg, kapasitas " + fmt_(cfg.kapasitas, 0) + " kg.";

    var now = new Date(), id = genId_(sb, "BD"), kg = x.sisa, ka = x.ka;
    sp.appendRow([genId_(sp, "AJ"), now, "Pipil", x.lot, -kg, "Masuk bed dryer " + id, pengirim, x.sisa, 0]);
    sb.appendRow([id, now, tempat, x.lot, kg, ka, "Mengeringkan", "", "", "", "", "Dicatat oleh " + pengirim]);
    terapkanRumus_("Bed Dryer Pipil", sb.getLastRow(), sb.getLastRow());
    SpreadsheetApp.flush();

    var est = bdpEstimasi_(kg, ka, cfg, null);
    return "🔥 *PIPIL MASUK BED DRYER*\n━━━━━━━━━━━━━━━━\n🆔 Batch: *" + id + "* · " + tempat + "\n" +
      "📦 Lot " + x.lot + ": *" + fmt_(kg, 0) + " kg*\n" +
      "💧 KA " + fmt_(ka) + "% → perkiraan ~" + fmt_(est.ka) + "% (~" + fmt_(est.kg, 0) + " kg)\n" +
      "⏱️ Perkiraan selesai: " + fmtWaktu_(new Date(now.getTime() + cfg.jam * 3600000)) + " (" + cfg.jam + " jam)\n" +
      "ℹ️ Tidak ikut stok siap kirim sampai selesai.\n━━━━━━━━━━━━━━━━\n" +
      (ka <= cfg.target ? "⚠️ KA sudah di bawah target (" + fmt_(cfg.target) + "%), pengeringan mungkin tidak diperlukan.\n" : "") +
      "Setelah selesai: !bdp selesai " + tempat.toLowerCase().replace(" ", "") + " [KA hasil, opsional]";
  } finally { lock.releaseLock(); }
}

// ref = "dryer 2" (semua batch di dryer itu) atau ID batch (BDxxxx)
function bdpSelesai_(ref, kaManual, pengirim) {
  var cfg = bdpCfg_(), sb = sh_("Bed Dryer Pipil"), sl = sh_("Lot Pipil");
  if (!sb || !sl) return '❌ Sheet "Bed Dryer Pipil" belum ada. Jalankan migrasiPipilan.';
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var r = String(ref).trim(), mid = r.match(/^bd[a-z0-9]+$/i);
    var daftar = bdpBatchAktif_().filter(function (b) {
      return mid ? b.id.toUpperCase() === r.toUpperCase() : b.dryer === normTempat_(r);
    });
    if (!daftar.length) return "❌ Tidak ada pipil yang sedang dikeringkan di " + (mid ? "batch " + r.toUpperCase() : normTempat_(r)) + ".";
    var now = new Date(), baris = [];
    daftar.forEach(function (b) {
      var est = bdpEstimasi_(b.kg, b.ka, cfg, kaManual);
      sb.getRange(b.row, 7, 1, 4).setValues([["Selesai", now, Math.round(est.ka * 100) / 100, Math.round(est.kg)]]);
      var rl = sl.getLastRow() + 1;
      sl.getRange(rl, 1).setValue(b.id);
      terapkanRumus_("Lot Pipil", rl, rl);
      baris.push("• " + b.id + " (dari " + b.lot + ", " + b.dryer + "): " + fmt_(b.kg, 0) + " kg → ~" + fmt_(est.kg, 0) + " kg, KA " + fmt_(b.ka) + "% → ~" + fmt_(est.ka) + "%");
    });
    SpreadsheetApp.flush();
    return "✅ *BED DRYER PIPIL SELESAI*\n━━━━━━━━━━━━━━━━\n" + baris.join("\n") + "\n━━━━━━━━━━━━━━━━\n" +
      "Lot hasil masuk stok siap kirim (estimasi " + (kaManual !== null ? "kg; KA diisi manual" : "kg dan KA") + "). Berat sebenarnya ditimbang saat kirim.";
  } finally { lock.releaseLock(); }
}

function bdpBatal_(id, pengirim) {
  var sb = sh_("Bed Dryer Pipil"), sp = sh_("Penyesuaian");
  if (!sb || !sp) return '❌ Sheet "Bed Dryer Pipil" belum ada. Jalankan migrasiPipilan.';
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var b = bdpBatchAktif_().filter(function (x) { return x.id.toUpperCase() === String(id).toUpperCase(); })[0];
    if (!b) return "❌ Batch " + String(id).toUpperCase() + " tidak ditemukan atau sudah selesai.";
    sp.appendRow([genId_(sp, "AJ"), new Date(), "Pipil", b.lot, b.kg, "Batal bed dryer " + b.id, pengirim, 0, b.kg]);
    sb.getRange(b.row, 7).setValue("Batal");
    SpreadsheetApp.flush();
    return "↩️ Batch *" + b.id + "* dibatalkan. Lot " + b.lot + " (" + fmt_(b.kg, 0) + " kg) kembali ke stok siap kirim.";
  } finally { lock.releaseLock(); }
}

// Ringkasan isi satu dryer yang berisi pipil, bentuknya sama dengan elemen statusTempat_() (dipakai Denah Dryer)
function bdpInfoDryer_(nama) {
  var lst = bdpBatchAktif_().filter(function (x) { return x.dryer === nama; });
  if (!lst.length) return null;
  var cfg = dryerCfg_(), b = bdpCfg_(), now = new Date().getTime();
  var kg = 0, kaW = 0, kaAkhirW = 0, beratAkhir = 0, terakhir = 0, lots = {};
  lst.forEach(function (x) {
    var est = bdpEstimasi_(x.kg, x.ka, b, null);
    kg += x.kg; kaW += x.kg * x.ka; kaAkhirW += x.kg * est.ka; beratAkhir += est.kg; lots[x.id] = x.kg;
    var w = new Date(x.waktu).getTime();
    if (!isNaN(w) && w > terakhir) terakhir = w;
  });
  var jam = terakhir ? (now - terakhir) / 3600000 : null;
  return { tempat: nama, kg: kg, lots: lots, items: lst, kaMasuk: kg ? kaW / kg : 0, kaAkhir: kg ? kaAkhirW / kg : 0, beratAkhir: beratAkhir,
           kapasitas: cfg.kapasitas, bebas: Math.max(0, cfg.kapasitas - kg), terakhir: terakhir ? new Date(terakhir) : null,
           selesai: terakhir ? new Date(terakhir + b.jam * 3600000) : null, jam: jam,
           siap: !!(kg > 0 && jam !== null && jam >= b.jam), pipil: true };
}

function teksBDP_() {
  var cfg = bdpCfg_(), now = new Date().getTime(), akt = bdpBatchAktif_();
  var t = "🔥 *PIPIL DI BED DRYER*\n━━━━━━━━━━━━━━━━\n";
  if (!akt.length) return t + "Tidak ada pipil di bed dryer.\n━━━━━━━━━━━━━━━━";
  akt.forEach(function (b) {
    var selesai = new Date(new Date(b.waktu).getTime() + cfg.jam * 3600000), est = bdpEstimasi_(b.kg, b.ka, cfg, null);
    t += "• " + b.dryer + " · " + b.id + " (" + b.lot + "): " + fmt_(b.kg, 0) + " kg, KA " + fmt_(b.ka) + "% → ~" + fmt_(est.ka) + "% (~" + fmt_(est.kg, 0) + " kg)\n   " +
         (now >= selesai.getTime() ? "✅ siap diambil" : "selesai ±" + fmtWaktu_(selesai)) + "\n";
  });
  return t + "━━━━━━━━━━━━━━━━\nSelesai: !bdp selesai [dryer N] [KA hasil, opsional]";
}

// Dipanggil dari migrasiPipilan (aman diulang)
function siapkanBedDryerPipil_(ss, st) {
  buatSheet_(ss, "Bed Dryer Pipil", HEADER_BDP);
  var s = function (k, v, ket) { tambahSetting_(st, k, v, ket); };
  var d = dryerCfg_();
  s("BDP_JAM", d.jam, "Lama satu siklus bed dryer untuk pipil (jam)");
  s("BDP_PENURUNAN_KA", d.turunKa, "Perkiraan penurunan KA pipil satu siklus bed dryer (poin %)");
  s("BDP_TARGET_KA", 15, "Target KA pipil setelah bed dryer (%); estimasi KA hasil tidak turun di bawah ini");
  s("BDP_BATAS_KA", 17, "KA pipil beli di atas angka ini disarankan masuk bed dryer (hanya pengingat di pesan lot)");
}

// Jalankan bila hanya ingin menambah fitur bed dryer pipil (migrasiPipilan sudah mencakup ini)
function migrasiPipilDryer() {
  var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName("Settings");
  if (!st || !ss.getSheetByName("Inbound Pipil")) throw new Error("Jalankan migrasiPipilan lebih dulu.");
  siapkanBedDryerPipil_(ss, st);
  var ok = bangunFormPipil_();                 // menambah pertanyaan "Ditaruh di" bila belum ada
  terapkanRumusSemua_();
  try { perbaruiRingkasan_(); } catch (e) { Logger.log("Ringkasan: " + e.message); }
  var msg = (ok ? "Bed dryer pipil siap. " : "Form belum lengkap (timeout), jalankan lagi. ") +
    "Perintah: !bdp, !bdp masuk [lot] [dryer N], !bdp selesai [dryer N], !bdp batal [ID batch].";
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}
