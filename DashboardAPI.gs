// ==========================================================
// DASHBOARD WEB APP + DATA API
// Berkas ini menggantikan seluruh isi DashboardAPI.gs (doGet, getDashboardData, getLaporan, dst.).
// Sudah memuat pembelian pipil: kartu di tab Stok Jagung, pipil di bed dryer, dan bagian di Laporan.
// ==========================================================
var ID_JAGUNG  = "1-rkclZDtmNPvEQFV7gqaHvcc8LOqPbgnZlwN7IlWj_0";
var ID_SAPRODI = "1ha7XjANPWj1t6RxuP_Grk1tzOUOKamDQAMqIBMccNdw";   // kosongkan jika sheet "Data Stok Barang" ada di spreadsheet yang sama

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Dashboard Gudang PMT & Stok')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function bukaSS_(id) {
  if (id) { try { return SpreadsheetApp.openById(id); } catch (err) {} }
  return SpreadsheetApp.getActiveSpreadsheet();
}

// Membaca angka dari sheet Settings (kolom A = kunci, B = nilai); def bila tidak ada atau kosong
function settingAngka_(ss, kunci, def) {
  var st = ss.getSheetByName("Settings");
  if (!st) return def;
  var d = st.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) {
    if (String(d[i][0]).trim() === kunci) {
      var mentah = String(d[i][1]).trim(), v = Number(mentah.replace(",", "."));
      return (mentah === "" || isNaN(v)) ? def : v;
    }
  }
  return def;
}

function getDashboardData() {
  try {
    var ss = bukaSS_(ID_JAGUNG);
    if (!ss) return { error: "Spreadsheet jagung tidak ditemukan. Cek ID_JAGUNG." };
    var tz = ss.getSpreadsheetTimeZone() || "Asia/Jakarta";
    var fTgl = function (v) {
      return v instanceof Date ? Utilities.formatDate(v, tz, "dd/MM/yyyy") : String(v || "");
    };

    // 1. Inbound Tongkol (A-N)
    var masuk = [], harianMap = {}, harianUrut = [];
    var shIn = ss.getSheetByName("Inbound Tongkol");
    if (shIn && shIn.getLastRow() > 1) {
      shIn.getDataRange().getValues().slice(1).forEach(function (r) {
        if (!r[0]) return;
        var tgl = fTgl(r[1]), kg = Number(r[3]) || 0;
        if (tgl) {
          if (!(tgl in harianMap)) { harianMap[tgl] = 0; harianUrut.push(tgl); }
          harianMap[tgl] += kg;
        }
        masuk.push({
          lot: String(r[0]), tgl: tgl, pemasok: String(r[2] || ""), kg: kg,
          ka: Number(r[4]) || 0, rusak: Number(r[5]) || 0,
          rKA: Number(r[6]) || 0, rRusak: Number(r[7]) || 0,
          bayar: Number(r[8]) || 0, jenis: String(r[9] || ""), idDO: String(r[10] || ""),
          harga: Number(r[11]) || 0, pet: String(r[13] || r[2] || "")
        });
      });
    }
    var tglKe = function (s) { var p = String(s).split("/"); return new Date(p[2], p[1] - 1, p[0]).getTime() || 0; };
    var harian = harianUrut.slice().sort(function (a, b) { return tglKe(a) - tglKe(b); })
    .slice(-7).map(function (t) { return [t.slice(0, 5), harianMap[t]]; });

    // 2. Dryer & Lantai (Penempatan: B tempat, C kg, E status) = TONGKOL
    var dm = { "Bed Dryer 1": 0, "Bed Dryer 2": 0, "Bed Dryer 3": 0, "Lantai": 0 };
    var shPen = ss.getSheetByName("Penempatan");
    if (shPen && shPen.getLastRow() > 1) {
      shPen.getDataRange().getValues().slice(1).forEach(function (r) {
        if (String(r[4] || "").trim().toLowerCase() !== "di tempat") return;
        var t = String(r[1] || ""), kg = Number(r[2]) || 0, m = t.match(/dryer\s*(\d+)/i);
        if (m && dm["Bed Dryer " + m[1]] !== undefined) dm["Bed Dryer " + m[1]] += kg;
        else if (/lantai/i.test(t)) dm["Lantai"] += kg;
      });
    }
    var dryer = Object.keys(dm).map(function (k) { return { n: k, kg: dm[k], pipil: 0 }; });

    // 2b. PIPIL beli yang sedang dikeringkan di bed dryer (sheet "Bed Dryer Pipil"), dengan estimasi KA dan berat hasil
    var pipilDryer = [], shBD = ss.getSheetByName("Bed Dryer Pipil");
    if (shBD && shBD.getLastRow() > 1) {
      var jamBD = settingAngka_(ss, "BDP_JAM", settingAngka_(ss, "DRYER_JAM", 8));
      var turunBD = settingAngka_(ss, "BDP_PENURUNAN_KA", settingAngka_(ss, "DRYER_PENURUNAN_KA", 4));
      var targetBD = settingAngka_(ss, "BDP_TARGET_KA", 15);
      shBD.getDataRange().getValues().slice(1).forEach(function (r) {
        if (!r[0] || String(r[6] || "").trim() !== "Mengeringkan") return;
        var m = String(r[2] || "").match(/dryer\s*(\d+)/i), kg = Number(r[4]) || 0, ka = Number(r[5]) || 0;
        var w = r[1] instanceof Date ? r[1] : new Date(r[1]);
        var kaE = ka <= targetBD ? ka : Math.max(targetBD, ka - turunBD);
        var kgE = kaE >= 100 ? kg : kg * (100 - ka) / (100 - kaE);
        var selesai = isNaN(w.getTime()) ? null : new Date(w.getTime() + jamBD * 3600000);
        var nama = m ? "Bed Dryer " + m[1] : String(r[2] || "");
        pipilDryer.push({ id: String(r[0]), dryer: nama, lot: String(r[3] || ""), kg: kg, ka: ka, kaEst: kaE, kgEst: Math.round(kgE),
                          selesai: selesai ? Utilities.formatDate(selesai, tz, "dd/MM HH:mm") : "", siap: !!(selesai && new Date() >= selesai) });
        dryer.forEach(function (d) { if (d.n === nama) d.pipil += kg; });
      });
    }

    // 3. Stok pipil siap kirim = jumlah kolom G (Sisa) di Lot Pipil (sudah termasuk pipil yang dibeli)
    var pipilStok = 0, shP = ss.getSheetByName("Lot Pipil");
    if (shP && shP.getLastRow() > 1) {
      shP.getDataRange().getValues().slice(1).forEach(function (r) {
        if (r[0]) pipilStok += Number(r[6]) || 0;
      });
    }

    // 4. Pengiriman per customer (hanya status Dikirim)
    var km = {}, shDO = ss.getSheetByName("Outbound DO");
    if (shDO && shDO.getLastRow() > 1) {
      shDO.getDataRange().getValues().slice(1).forEach(function (r) {
        if (String(r[7] || "").trim().toLowerCase() !== "dikirim") return;
        var c = String(r[2] || "Lainnya").trim();
        km[c] = (km[c] || 0) + (Number(r[5]) || 0);
      });
    }
    var kirim = Object.keys(km).map(function (c) { return { t: c, kg: km[c] }; });

    // 5. Saprodi
    var sap = getSaprodi_(bukaSS_(ID_SAPRODI || ID_JAGUNG), tz);

    return {
      updated: Utilities.formatDate(new Date(), tz, "dd MMM yyyy HH:mm"),
      dryer: dryer, pipilDryer: pipilDryer, pipilStok: pipilStok, kirim: kirim, harian: harian,
      masuk: masuk.reverse(), stok: sap.stok, trans: sap.trans, keluar: sap.keluar, harga: getHarga_(ss, tz),
      pipilBeli: getLaporanPipil_(0, 8.64e15, tz)
    };
  } catch (err) {
    return { error: err.message };
  }
}

function getSaprodi_(ss, tz) {
  var out = { stok: [], trans: [], keluar: [] };
  if (!ss) return out;
  var shS = ss.getSheetByName("Data Stok Barang");
  if (shS && shS.getLastRow() > 1) {
    shS.getDataRange().getValues().slice(1).forEach(function (r) {
      if (!r[0]) return;
      out.stok.push({ n: String(r[0]), stok: Number(r[9]) || 0, sat: String(r[10] || ""),
                      kemasan: String(r[11] || ""), status: String(r[12] || "") });
    });
  }
  var shT = ss.getSheetByName("Inbound&Outbond");
  if (shT && shT.getLastRow() > 1) {
    var kel = {}, tr = [];
    shT.getDataRange().getValues().slice(1).forEach(function (r) {
      if (!r[0]) return;
      var jenis = String(r[2]), brg = String(jenis === "Masuk" ? r[3] : r[4]);
      tr.push({ id: String(r[0]),
                tgl: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, "dd/MM") : String(r[1]),
                jenis: jenis, brg: brg, jml: r[5] + " " + r[6], pic: String(r[9] || ""),
                st: String(r[10]).replace(" ✅", "") });
      if (jenis === "Keluar" && String(r[10]) === "Diterima ✅") kel[brg] = (kel[brg] || 0) + (Number(r[5]) || 0);
    });
    out.trans = tr.slice(-20).reverse();
    out.keluar = Object.keys(kel).map(function (k) { return [k, kel[k]]; })
      .sort(function (a, b) { return b[1] - a[1]; }).slice(0, 5);
  }
  return out;
}

// Jalankan sekali dari editor untuk memeriksa hasilnya di Execution log
function testDashboard() {
  var d = getDashboardData();
  if (d.error) return Logger.log("ERROR: " + d.error);
  Logger.log("masuk=" + d.masuk.length + " pipil=" + d.pipilStok + " dryer=" + JSON.stringify(d.dryer) +
             " pipilDryer=" + d.pipilDryer.length + " pipilBeli=" + (d.pipilBeli ? d.pipilBeli.n + " lot" : "tidak ada sheet") +
             " kirim=" + d.kirim.length + " stok=" + d.stok.length + " trans=" + d.trans.length);
}

function getHarga_(ss, tz) {
  var out = { label: "Tongkol", terbaru: [], riwayat: [] };
  var st = ss.getSheetByName("Settings");
  if (st) st.getDataRange().getValues().forEach(function (r) {
    if (String(r[0]).trim() === "HARGA_LABEL_PEMBELIAN" && String(r[1]).trim() !== "") out.label = String(r[1]).trim();
  });
  var sh = ss.getSheetByName("Harga Pabrik");
  if (!sh || sh.getLastRow() < 2) return out;
  var angka = function (v) { return typeof v === "number" ? v : (Number(String(v).replace(/[^0-9,]/g, "").replace(",", ".")) || 0); };
  var data = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r, i) {
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    var pabrik = String(r[1] || "").trim(), h = angka(r[2]);
    if (isNaN(d.getTime()) || !pabrik || h <= 0) return;
    data.push({ d: d, pabrik: pabrik, harga: h, i: i });
  });
  data.sort(function (a, b) { return (a.d - b.d) || (a.i - b.i); });
  var prev = {}, terakhir = {}, riw = [], fT = function (d) { return Utilities.formatDate(d, tz, "dd/MM/yyyy"); };
  data.forEach(function (x) {
    var k = x.pabrik.toLowerCase();
    x.selisih = prev[k] !== undefined ? x.harga - prev[k] : null;
    prev[k] = x.harga;
    terakhir[k] = x;
    if (k === out.label.toLowerCase()) riw.push(x);
  });
  out.terbaru = Object.keys(terakhir).map(function (k) {
    var x = terakhir[k];
    return { pabrik: x.pabrik, harga: x.harga, selisih: x.selisih, tgl: fT(x.d) };
  });
  out.riwayat = riw.slice(-6).reverse().map(function (x) {
    return { tgl: fT(x.d), harga: x.harga, selisih: x.selisih };
  });
  return out;
}

// ==========================================================
// LAPORAN PERIODE (pembelian tongkol + pembelian pipil + DO keluar, lengkap dengan rupiah)
// Nilai keluar dibaca dari kolom K "Nilai Penjualan (Rp)" di sheet Outbound DO (diisi manual).
// ==========================================================
function siapkanKolomNilaiDO() {
  var sh = bukaSS_(ID_JAGUNG).getSheetByName("Outbound DO");
  if (!sh) throw new Error('Sheet "Outbound DO" tidak ditemukan.');
  if (sh.getMaxColumns() < 11) sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
  var h = sh.getRange(1, 11);
  if (String(h.getValue()).trim() === "") {
    h.setValue("Nilai Penjualan (Rp)");
    sh.getRange(1, 10).copyTo(h, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }
  sh.getRange(2, 11, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat("#,##0");
  try { SpreadsheetApp.getUi().alert('Kolom K "Nilai Penjualan (Rp)" di sheet Outbound DO siap diisi manual.'); } catch (e) {}
}

function tglMs_(v) {
  if (v instanceof Date) return v.getTime();
  var p = String(v || "").split("/");
  if (p.length === 3) return new Date(p[2], p[1] - 1, p[0]).getTime();
  var d = new Date(v);
  return d.getTime();
}

function angkaRp_(v) {
  if (typeof v === "number") return v;
  var t = String(v == null ? "" : v).replace(/[^0-9,\-]/g, "").replace(",", ".");
  return t === "" ? NaN : Number(t);
}

function getLaporan(dari, sampai) {
  try {
    var ss = bukaSS_(ID_JAGUNG), tz = ss.getSpreadsheetTimeZone() || "Asia/Jakarta";
    var a = Utilities.parseDate(dari, tz, "yyyy-MM-dd").getTime();
    var b = Utilities.parseDate(sampai, tz, "yyyy-MM-dd").getTime() + 86400000;   // batas atas eksklusif
    var fHari = function (ms) { return Utilities.formatDate(new Date(ms), tz, "yyyy-MM-dd"); };
    var urutNilai = function (x, y) { return y.nilai - x.nilai; };

    // ---- PEMBELIAN (Inbound Tongkol) ----
    var M = { n: 0, kg: 0, bayar: 0, nilai: 0, tanpa: 0 }, jenis = {}, pemasok = {}, hari = {};
    var shIn = ss.getSheetByName("Inbound Tongkol");
    if (shIn && shIn.getLastRow() > 1) {
      shIn.getDataRange().getValues().slice(1).forEach(function (r) {
        if (!r[0]) return;
        var t = tglMs_(r[1]);
        if (isNaN(t) || t < a || t >= b) return;
        var kg = Number(r[3]) || 0, bayar = Number(r[8]) || 0, nl = angkaRp_(r[12]), ada = !isNaN(nl);
        var jn = String(r[9] || "").trim() || "(tanpa jenis)", pm = String(r[2] || "").trim() || "(tanpa nama)";
        M.n++; M.kg += kg; M.bayar += bayar; if (ada) M.nilai += nl; else M.tanpa++;
        var J = jenis[jn] = jenis[jn] || { n: jn, kiriman: 0, kg: 0, bayar: 0, nilai: 0 };
        J.kiriman++; J.kg += kg; J.bayar += bayar; if (ada) J.nilai += nl;
        var kp = jn + "|" + pm.toLowerCase();
        var P = pemasok[kp] = pemasok[kp] || { n: pm, jenis: jn, kiriman: 0, bayar: 0, nilai: 0 };
        P.kiriman++; P.bayar += bayar; if (ada) P.nilai += nl;
        var kh = fHari(t);
        hari[kh] = (hari[kh] || 0) + kg;
      });
    }
    M.jenis = Object.keys(jenis).map(function (k) { return jenis[k]; }).sort(urutNilai);
    M.pemasok = Object.keys(pemasok).map(function (k) { return pemasok[k]; }).sort(urutNilai).slice(0, 10);
    M.hari = Object.keys(hari).sort().map(function (k) { return [k.slice(8, 10) + "/" + k.slice(5, 7), hari[k]]; });

    // ---- KELUAR (Outbound DO, status Dikirim) ----
    var K = { n: 0, kg: 0, ditolak: 0, nilai: 0, kgBernilai: 0, tanpaNilai: 0, pending: 0 }, cust = {}, daftar = [];
    var shDO = ss.getSheetByName("Outbound DO");
    if (shDO && shDO.getLastRow() > 1) {
      shDO.getDataRange().getValues().slice(1).forEach(function (r) {
        if (!r[0]) return;
        var t = tglMs_(r[1]);
        if (isNaN(t) || t < a || t >= b) return;
        var st = String(r[7] || "").trim();
        if (st.toLowerCase() === "batal") return;
        var kg = Number(r[5]) || 0, tolak = Number(r[8]) || 0, nl = angkaRp_(r[10]), ada = !isNaN(nl) && nl > 0;
        var c = String(r[2] || "Lainnya").trim();
        daftar.push({ ms: t, tgl: Utilities.formatDate(new Date(t), tz, "dd/MM/yyyy"), id: String(r[0]), customer: c,
                      noDO: String(r[3] || ""), kg: kg, ditolak: tolak, nilai: ada ? nl : 0, adaNilai: ada, status: st });
        if (st.toLowerCase() !== "dikirim") { K.pending++; return; }
        K.n++; K.kg += kg; K.ditolak += tolak;
        if (ada) { K.nilai += nl; K.kgBernilai += kg; } else K.tanpaNilai++;
        var C = cust[c.toLowerCase()] = cust[c.toLowerCase()] || { n: c, jml: 0, kg: 0, nilai: 0 };
        C.jml++; C.kg += kg; if (ada) C.nilai += nl;
      });
    }
    K.customer = Object.keys(cust).map(function (k) { return cust[k]; }).sort(urutNilai);
    K.daftar = daftar.sort(function (x, y) { return y.ms - x.ms; });

    return { dari: dari, sampai: sampai, hari: Math.round((b - a) / 86400000), masuk: M, keluar: K,
             saprodi: getLaporanSaprodi_(dari, sampai, tz),
             pipil: getLaporanPipil_(a, b, tz) };
  } catch (err) {
    return { error: err.message };
  }
}

// ==========================================================
// LAPORAN PEMBELIAN PIPIL (dari sheet "Inbound Pipil")
// Kolom Inbound Pipil: A ID Lot | B Tanggal | C Asal | D Berat Timbang | E KA | F Refraksi KA (%) | G Berat Bayar |
//                      H Jenis DO | I ID DO | J Harga Beli | K Nilai Pembelian | L Petani / Lahan
// a, b = batas periode dalam ms (b eksklusif). Hasil null bila sheet Inbound Pipil belum ada
// (bagian pipil di dashboard otomatis disembunyikan).
// ==========================================================
function getLaporanPipil_(a, b, tz) {
  var sh = bukaSS_(ID_JAGUNG).getSheetByName("Inbound Pipil");
  if (!sh) return null;
  var fHari = function (ms) { return Utilities.formatDate(new Date(ms), tz, "yyyy-MM-dd"); };
  var urutNilai = function (x, y) { return y.nilai - x.nilai; };
  var P = { n: 0, kg: 0, bayar: 0, nilai: 0, tanpa: 0 }, kaKg = 0, jenis = {}, pemasok = {}, hari = {}, daftar = [];
  if (sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(function (r) {
      if (!r[0]) return;
      var t = tglMs_(r[1]);
      if (isNaN(t) || t < a || t >= b) return;
      var kg = Number(r[3]) || 0, ka = Number(r[4]) || 0, bayar = Number(r[6]) || 0, nl = angkaRp_(r[10]), ada = !isNaN(nl);
      var jn = String(r[7] || "").trim() || "(tanpa jenis)", pm = String(r[2] || "").trim() || "(tanpa nama)";
      P.n++; P.kg += kg; P.bayar += bayar; kaKg += ka * kg; if (ada) P.nilai += nl; else P.tanpa++;
      var J = jenis[jn] = jenis[jn] || { n: jn, kiriman: 0, kg: 0, bayar: 0, nilai: 0 };
      J.kiriman++; J.kg += kg; J.bayar += bayar; if (ada) J.nilai += nl;
      var kp = jn + "|" + pm.toLowerCase();
      var S = pemasok[kp] = pemasok[kp] || { n: pm, jenis: jn, kiriman: 0, kg: 0, kaKg: 0, bayar: 0, nilai: 0 };
      S.kiriman++; S.kg += kg; S.kaKg += ka * kg; S.bayar += bayar; if (ada) S.nilai += nl;
      var kh = fHari(t);
      hari[kh] = (hari[kh] || 0) + kg;
      daftar.push({ ms: t, tgl: Utilities.formatDate(new Date(t), tz, "dd/MM/yyyy"), lot: String(r[0]), pemasok: pm, jenis: jn,
                    pet: String(r[11] || ""), kg: kg, ka: ka, ref: Number(r[5]) || 0, bayar: bayar,
                    harga: Number(r[9]) || 0, nilai: ada ? nl : 0, adaNilai: ada });
    });
  }
  P.ka = P.kg ? kaKg / P.kg : 0;                      // KA rata-rata tertimbang berat
  P.jenis = Object.keys(jenis).map(function (k) { return jenis[k]; }).sort(urutNilai);
  P.pemasok = Object.keys(pemasok).map(function (k) { var s = pemasok[k]; s.ka = s.kg ? s.kaKg / s.kg : 0; return s; }).sort(urutNilai).slice(0, 10);
  P.hari = Object.keys(hari).sort().map(function (k) { return [k.slice(8, 10) + "/" + k.slice(5, 7), hari[k]]; });
  P.nDaftar = daftar.length;
  P.daftar = daftar.sort(function (x, y) { return y.ms - x.ms; }).slice(0, 30);      // 30 lot terbaru pada periode
  return P;
}


// ==========================================================
// LAPORAN SAPRODI (nilai masuk, keluar, modal, dan MARGIN per minggu Jumat-Kamis)
// Sumber harga: sheet "Data Stok Barang"
//   D = harga pembelian per kemasan  -> nilai MASUK, dan modal (HPP) barang keluar
//   E = harga penjualan per kemasan  -> nilai KELUAR
//   F = isi per kemasan, angka dalam satuan transaksi (mis. 1 = 1 kg, 100 = 100 ml).
//       Nilai = jumlah / isi kemasan x harga. Jika F berisi teks (mis. "kg"), harga dianggap per satuan itu
//       dan harus sama dengan satuan transaksi.
// MARGIN = nilai penjualan (E) - modal pembelian (D), untuk barang yang KELUAR. Margin % = margin / modal x 100.
// Hanya transaksi berstatus Diterima yang dihitung.
// ==========================================================
var KOL_HARGA_BELI   = 4;        // D
var KOL_HARGA_JUAL   = 5;        // E
var KOL_SATUAN_HARGA = 6;        // F: isi per kemasan

function getLaporanSaprodi_(dari, sampai, tz) {
  try {
    var ss = bukaSS_(ID_SAPRODI || ID_JAGUNG);
    var shS = ss.getSheetByName("Data Stok Barang"), shT = ss.getSheetByName("Inbound&Outbond");
    if (!shS || !shT) return { error: 'Sheet "Data Stok Barang" atau "Inbound&Outbond" tidak ditemukan.' };
    var a = Utilities.parseDate(dari, tz, "yyyy-MM-dd").getTime();
    var b = Utilities.parseDate(sampai, tz, "yyyy-MM-dd").getTime() + 86400000;
    var DAY = 86400000;

    // --- harga master per barang ---
    // nama dibandingkan tanpa peduli huruf besar/kecil, spasi ganda, dan spasi tak terlihat (NBSP)
    var norm = function (x) { return String(x == null ? "" : x).replace(/[\s\u00a0]+/g, " ").trim().toLowerCase(); };
    var harga = {};
    shS.getDataRange().getValues().slice(1).forEach(function (r) {
      var n = norm(r[0]);
      if (!n) return;
      var fRaw = r[KOL_SATUAN_HARGA - 1], isi = angkaRp_(fRaw), satAsli = String(fRaw == null ? "" : fRaw).trim();
      var angkaIsi = !isNaN(isi) && isi > 0;
      var rec = { nama: String(r[0]).trim(), beli: angkaRp_(r[KOL_HARGA_BELI - 1]), jual: angkaRp_(r[KOL_HARGA_JUAL - 1]),
                  isi: angkaIsi ? isi : 0, sat: angkaIsi ? "" : satAsli.toLowerCase(), satAsli: satAsli,
                  rawD: String(r[KOL_HARGA_BELI - 1]).trim(), rawE: String(r[KOL_HARGA_JUAL - 1]).trim() };
      var ada = harga[n];
      if (!ada) harga[n] = rec;
      else {   // nama ganda di sheet: lengkapi bagian yang kosong dari baris berikutnya
        if (!(ada.beli > 0) && rec.beli > 0) { ada.beli = rec.beli; ada.rawD = rec.rawD; }
        if (!(ada.jual > 0) && rec.jual > 0) { ada.jual = rec.jual; ada.rawE = rec.rawE; }
        if (!ada.isi && !ada.sat && (rec.isi || rec.sat)) { ada.isi = rec.isi; ada.sat = rec.sat; ada.satAsli = rec.satAsli; }
      }
    });
    // alasan kenapa harga sebuah barang tidak terbaca (untuk pesan peringatan)
    var alasan = function (H, nama, kol) {
      if (!H) {
        var kn = norm(nama), mirip = "";
        Object.keys(harga).some(function (k) {
          if (k.length >= 3 && (k.indexOf(kn) > -1 || kn.indexOf(k) > -1)) { mirip = harga[k].nama; return true; }
          return false;
        });
        return "nama tidak ditemukan di Data Stok Barang" + (mirip ? " (mirip: " + mirip + ")" : "");
      }
      var raw = kol === "D" ? H.rawD : H.rawE;
      return "kolom " + kol + (raw ? ' berisi "' + raw.slice(0, 15) + '", bukan angka lebih dari 0' : " kosong");
    };

    // --- transaksi diterima dalam rentang ---
    var T = { masuk: { n: 0, nilai: 0 }, keluar: { n: 0, nilai: 0, jualM: 0, modal: 0 } };
    var barang = {}, minggu = {}, tanpa = {}, tanpaModal = {}, beda = {};
    shT.getDataRange().getValues().slice(1).forEach(function (r) {
      if (!r[0] || !/diterima/i.test(String(r[10]))) return;
      var t = tglMs_(r[1]);
      if (isNaN(t) || t < a || t >= b) return;
      var jenis = String(r[2]).trim() === "Masuk" ? "masuk" : "keluar";
      var nama = String(jenis === "masuk" ? (r[3] || r[4]) : (r[4] || r[3])).trim();
      var jml = Number(String(r[5]).replace(",", ".")) || 0, key = norm(nama);
      var satT = String(r[6] || "").trim(), H = harga[key];
      var B = barang[key] = barang[key] || { n: nama, sat: satT, mJml: 0, mNilai: 0, kJml: 0, kNilai: 0, jualM: 0, modal: 0 };
      var u = Number(Utilities.formatDate(new Date(t), tz, "u"));        // 1 = Senin ... 7 = Minggu
      var ws = t - ((u - 5 + 7) % 7) * DAY;                                // awal minggu = Jumat
      var W = minggu[ws] = minggu[ws] || { ws: ws, masuk: 0, keluar: 0, jualM: 0, modal: 0 };

      var cocok = !(H && H.sat && satT && H.sat !== satT.toLowerCase());
      if (!cocok) beda[nama] = satT + " (transaksi) vs " + H.satAsli + " (kolom F)";
      var kemasan = H ? jml / (H.isi || 1) : 0;
      var beli = (H && cocok && H.beli > 0) ? kemasan * H.beli : 0;
      var jual = (H && cocok && H.jual > 0) ? kemasan * H.jual : 0;

      if (jenis === "masuk") {
        T.masuk.n++; T.masuk.nilai += beli; B.mJml += jml; B.mNilai += beli; W.masuk += beli;
      } else {
        T.keluar.n++; T.keluar.nilai += jual; B.kJml += jml; B.kNilai += jual; W.keluar += jual;
        if (cocok && !(jual > 0)) tanpa[nama] = alasan(H, nama, "E");
        else if (cocok && !(beli > 0)) tanpaModal[nama] = alasan(H, nama, "D");       // ada harga jual, tapi harga beli kosong: margin tidak dihitung
        if (jual > 0 && beli > 0) {
          T.keluar.jualM += jual; T.keluar.modal += beli;
          B.jualM += jual; B.modal += beli; W.jualM += jual; W.modal += beli;
        }
      }
    });

    var pct = function (m, modal) { return modal > 0 ? m / modal * 100 : 0; };   // margin % dihitung dari MODAL
    var f = function (ms) { return Utilities.formatDate(new Date(ms), tz, "dd/MM"); };
    var daftarMinggu = Object.keys(minggu).map(function (k) { return minggu[k]; })
      .sort(function (x, y) { return x.ws - y.ws; })
      .map(function (w) {
        return { label: f(Math.max(w.ws, a)) + " – " + f(Math.min(w.ws + 6 * DAY, b - DAY)),
                 masuk: w.masuk, keluar: w.keluar, modal: w.modal, margin: w.jualM - w.modal, pct: pct(w.jualM - w.modal, w.modal) };
      });
    var daftarBarang = Object.keys(barang).map(function (k) {
        var x = barang[k]; x.margin = x.jualM - x.modal; return x; })
      .filter(function (x) { return x.kJml > 0; })
      .sort(function (x, y) { return y.kNilai - x.kNilai; }).slice(0, 15);
    var K = T.keluar; K.margin = K.jualM - K.modal; K.pct = pct(K.margin, K.modal);
    var nT = Object.keys(tanpa), nM = Object.keys(tanpaModal), nB = Object.keys(beda);
    return { masuk: T.masuk, keluar: K, minggu: daftarMinggu, barang: daftarBarang,
             tanpaHarga: nT.slice(0, 10).map(function (k) { return k + " (" + tanpa[k] + ")"; }), nTanpa: nT.length,
             tanpaModal: nM.slice(0, 10).map(function (k) { return k + " (" + tanpaModal[k] + ")"; }), nTanpaModal: nM.length,
             beda: nB.slice(0, 5).map(function (k) { return k + ": " + beda[k]; }), nBeda: nB.length };
  } catch (err) {
    return { error: err.message };
  }
}

// Jalankan dari editor untuk memeriksa hasilnya (lihat Execution log)
function testHargaSaprodi() {
  var tz = bukaSS_(ID_JAGUNG).getSpreadsheetTimeZone() || "Asia/Jakarta";
  var x = new Date(), mulai = new Date(x.getTime() - 30 * 86400000);
  var s = getLaporanSaprodi_(Utilities.formatDate(mulai, tz, "yyyy-MM-dd"), Utilities.formatDate(x, tz, "yyyy-MM-dd"), tz);
  Logger.log(s.error ? "ERROR: " + s.error : "masuk=" + Math.round(s.masuk.nilai) + " keluar=" + Math.round(s.keluar.nilai) +
             " modal=" + Math.round(s.keluar.modal) + " margin=" + Math.round(s.keluar.margin) + " (" + s.keluar.pct.toFixed(1) + "%)" +
             " | tanpa harga=" + s.nTanpa + " " + s.tanpaHarga.join("; ") +
             " | tanpa harga beli=" + s.nTanpaModal + " " + s.tanpaModal.join("; ") +
             " | beda satuan=" + s.nBeda + " " + s.beda.join("; "));
}
