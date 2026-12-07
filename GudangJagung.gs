// ==========================================================
// GUDANG JAGUNG: Tongkol -> Proses -> Lot Pipil -> DO (campur di truk)
// ----------------------------------------------------------
// SHEET (buat manual, baris 1 = header):
//  Inbound Tongkol : A ID | B Tanggal | C Asal (Lahan) | D Berat Timbang | E KA | F Biji Rusak % | G Refraksi KA % | H Refraksi Rusak % | I Berat Bayar
//  Proses          : A ID proses(=ID lot pipil) | B Tanggal | C ID lot tongkol | D Tongkol kg | E KA tongkol
//                    F KA pipil | G Pipil kg | H Bonggol kg | I Susut | J Rendemen
//  Lot Pipil       : A ID | B Tanggal | C Lot tongkol | D Hasil kg | E KA | F Terkirim | G Sisa
//  Outbound DO     : A ID DO | B Tanggal | C Customer | D No DO | E No Polisi | F Netto timbang | G KA kirim
//                    H Status | I Ditolak kg | J Selisih timbang vs total lot
//  Outbound Detail : A ID DO | B ID lot pipil | C kg | D KA lot | E Status (Diajukan/Dikirim/Batal/Retur)
//  Settings        : A key | B value. Key yang dipakai:
//                    KA_MAX_TONGKOL, KA_MAX_PIPIL, KA_MAX_KIRIM, RENDEMEN_MIN, RENDEMEN_MAX,
//                    TOLERANSI_TIMBANG_KG, GRUP_WA
//
// FORM (satu form per handler, pasang trigger "On form submit" masing-masing):
//  Form Timbang -> onTimbangMasuk   : Tanggal, Asal, Berat timbang (kg), KA (%), Biji rusak (%), Ditaruh di (Dryer 1/2/3/Lantai)
//  Penempatan      : A ID lot | B Tempat | C Kg (estimasi) | D Waktu masuk | E Status (Di Tempat/Diambil) | F ID proses | G Catatan
//  Form Proses  -> onProses         : Tanggal, Diambil dari (Dryer/Lantai), Kg dari Lantai (opsional), KA tongkol (%) (opsional),
//                                     KA pipil (%), Pipil hasil (kg), Bonggol (kg). Sebelum pipil TIDAK ada penimbangan.
//  Proses Detail   : A ID proses | B lot tongkol (estimasi FIFO) | C kg | D KA lot | E Catatan
//  Form Kirim   -> onKirim         : Tanggal, Customer, No DO, No Polisi, Netto timbang truk (kg),
//                                     KA pipil (%) (opsional). Lot pipil dialokasikan FIFO otomatis (estimasi).
//  Ketiga handler membaca e.namedValues, jadi judul pertanyaan form harus sama persis dengan di atas.
// ==========================================================

var ADMIN_LIST = ["6281270728084@s.whatsapp.net", "251260016062625@lid", "215671799570680@lid"];

// ---------- HELPER ----------
function sh_(nama) { return SpreadsheetApp.getActive().getSheetByName(nama); }

function setting_(key, def) {
  var d = sh_("Settings").getDataRange().getValues();
  for (var i = 0; i < d.length; i++)
    if (d[i][0] == key && d[i][1] !== "") return d[i][1];
  return def;
}

function num_(v) {
  if (typeof v === "number") return v;
  var n = Number(String(v || "").replace(/\./g, function (m, off, s) {
    return s.indexOf(",") > -1 ? "" : m;   // "1.250,5" -> "1250,5"
  }).replace(",", "."));
  return isNaN(n) ? 0 : n;
}

function tgl_(v) {
  var d;
  if (v instanceof Date) d = v;
  else {
    var p = String(v).split("/");
    d = (p.length === 3) ? new Date(p[2], p[1] - 1, p[0]) : new Date(v);
  }
  return isNaN(d.getTime()) ? new Date() : d;   // tanggal tak terbaca -> hari ini
}

function fv_(e, k) {
  var a = e.namedValues[k];
  if (!a) return "";
  for (var i = 0; i < a.length; i++) if (String(a[i]).trim() !== "") return String(a[i]).trim();
  return "";
}

function genId_(sheet, prefix) {
  var chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  var last = sheet.getLastRow();
  var ada = last > 1 ? sheet.getRange(2, 1, last - 1, 1).getValues().flat() : [];
  var id;
  do {
    var r = "";
    for (var i = 0; i < 4; i++) r += chars.charAt(Math.floor(Math.random() * chars.length));
    id = prefix + r;
  } while (ada.indexOf(id) > -1);
  return id;
}

function wa_(pesan, tujuan) { kirimPesanLog(pesan, tujuan || setting_("GRUP_WA")); }

function fmt_(n, d) { return Number(n).toFixed(d === undefined ? 1 : d).replace(".", ","); }

function json_(reply) {
  return ContentService.createTextOutput(JSON.stringify({ reply: reply }))
    .setMimeType(ContentService.MimeType.JSON);
}

function cariBaris_(sheet, id, kolom) {   // return {row, data} baris pertama yang cocok
  var d = sheet.getDataRange().getValues();
  for (var i = 1; i < d.length; i++)
    if (String(d[i][kolom || 0]).trim().toUpperCase() === String(id).trim().toUpperCase())
      return { row: i + 1, data: d[i] };
  return null;
}

// ---------- RUMUS & STOK TONGKOL ----------
// Spreadsheet berlokal Indonesia (dan banyak lokal Eropa) memakai ";" sebagai pemisah argumen rumus.
// Semua rumus bawaan kode ditulis dengan koma lalu disesuaikan di sini.
function rumus_(f) {
  var loc = "en_US";
  try { loc = String(SpreadsheetApp.getActive().getSpreadsheetLocale() || "en_US"); } catch (e) {}
  var bahasa = loc.split(/[_-]/)[0].toLowerCase();
  if (["en", "ja", "ko", "zh", "he", "th", "hi"].indexOf(bahasa) > -1) return f;
  var out = "", dalam = false;                  // koma di dalam tanda kutip (teks) dibiarkan apa adanya
  for (var i = 0; i < f.length; i++) {
    var c = f.charAt(i);
    if (c === '"') dalam = !dalam;
    out += (c === "," && !dalam) ? ";" : c;
  }
  return out;
}

// ==========================================================
// RUMUS HIDUP: kolom turunan di tiap sheet berupa rumus, jadi perubahan manual (mis. memperbaiki nama) menjalar otomatis.
// Skrip hanya menulis data dasar; rumus dipasang oleh terapkanRumus_ (baris baru) dan sinkronkanRumus (semua baris).
//   syarat   : rumus dipasang hanya bila nilai kolom ini ada di sheet sumber (data lama tanpa sumber dibiarkan)
//   pertahankan: nilai tetap yang tidak boleh ditimpa rumus (mis. status "Retur")
// ==========================================================
var BATAS_BARIS_ = 5000;
function rg_(sheet, kol) { return "'" + sheet + "'!$" + kol + "$2:$" + kol + "$" + BATAS_BARIS_; }
function pg_(kunci, def) { return 'IFERROR(VLOOKUP("' + kunci + '",Settings!$A:$B,2,FALSE),' + def + ')'; }

function rumusIdDO_(r) { return rumusIdDOKol_(r, "J"); }
function rumusIdDOKol_(r, J) {
  var cari = function (sheet) { return "INDEX(" + rg_(sheet, "A") + ",MATCH(TRIM(C" + r + ")," + rg_(sheet, "B") + ",0))"; };
  return '=IFERROR(IF(' + J + r + '="DO Tetap",' + cari("DO Tetap") + ',IF(' + J + r + '="DO PMT",' + cari("DO PMT") +
         ',IF(' + J + r + '="DO Umum",' + cari("DO Umum") + ',"-"))),"-")';
}

function rumusHargaBeli_(r) { return rumusHargaLabel_(r, "HARGA_LABEL_PEMBELIAN", '"Tongkol"'); }
function rumusHargaPipil_(r) { return rumusHargaLabel_(r, "HARGA_LABEL_PIPIL", '"Pipil"'); }
function rumusHargaLabel_(r, kunci, def) {
  var lab = pg_(kunci, def);
  var HP = function (k) { return rg_("Harga Pabrik", k); };
  return '=IFERROR(AVERAGEIFS(' + HP("C") + ',' + HP("B") + ',' + lab + ',' + HP("A") + ',MAXIFS(' + HP("A") + ',' + HP("B") + ',' + lab +
         ',' + HP("A") + ',"<="&(B' + r + '+1-1/86400))),"")';
}

function adaInboundPipil_() { return !!sh_("Inbound Pipil"); }
function rumusPipilDO_(jenisNama, kolHasil) {     // jumlah kolom Inbound Pipil (D = berat timbang, K = nilai) untuk satu DO
  var IP = function (k) { return rg_("Inbound Pipil", k); };
  return function (r) { return '=SUMIFS(' + IP(kolHasil) + ',' + IP("C") + ',B' + r + ',' + IP("H") + ',"' + jenisNama + '")'; };
}
function rumusDOTotal_(jenisNama, kolKirim, kolTotal) {
  var IN = function (k) { return rg_("Inbound Tongkol", k); }, IP = function (k) { return rg_("Inbound Pipil", k); };
  return [
    { kol: kolKirim, f: function (r) {
      var tk = 'COUNTIFS(' + IN("C") + ',B' + r + ',' + IN("J") + ',"' + jenisNama + '")', mx = 'MAXIFS(' + IN("B") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"' + jenisNama + '")';
      if (adaInboundPipil_()) {                       // pengiriman pipil ikut menentukan "terakhir kirim"
        tk += '+COUNTIFS(' + IP("C") + ',B' + r + ',' + IP("H") + ',"' + jenisNama + '")';
        mx = 'MAX(' + mx + ',MAXIFS(' + IP("B") + ',' + IP("C") + ',B' + r + ',' + IP("H") + ',"' + jenisNama + '"))';
      }
      return '=IF(' + tk + '=0,"",' + mx + ')'; } },
    { kol: kolTotal, f: function (r) {
      return '=SUMIFS(' + IN("D") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"' + jenisNama + '")'; } }
  ];
}

var RUMUS_ = {
  "Inbound Tongkol": [
    { kol: 7, f: function (r) { return "=IFERROR(INDEX('Tabel Refraksi'!$B$2:$B$30,COUNTIF('Tabel Refraksi'!$A$2:$A$30,\"<\"&E" + r + ")+1),0)"; } },
    { kol: 8, f: function (r) { return "=IFERROR(MAX(0,F" + r + "-" + pg_("BATAS_RUSAK", 5) + ")*" + pg_("FAKTOR_RUSAK", 0) + ",0)"; } },
    { kol: 9, f: function (r) {
      var x = "ROUND(D" + r + "*(100-MIN(100,G" + r + "+H" + r + "))/100,6)";
      return "=IF(" + pg_("PEMBULATAN_BERAT_BAYAR", '"TERDEKAT"') + '="ATAS",ROUNDUP(' + x + ",0),ROUND(" + x + ",0))"; } },
    { kol: 11, f: rumusIdDO_ },
    { kol: 12, f: rumusHargaBeli_ },
    { kol: 13, f: function (r) { return '=IF(L' + r + '="","",ROUND(I' + r + '*L' + r + ',0))'; } },
    { kol: 15, f: function (r) { return '=IF(J' + r + '="DO PMT",TRIM(C' + r + ')&"|"&IF(TRIM(N' + r + ')="","(tanpa petani)",TRIM(N' + r + ')),"")'; } },
    { kol: 16, f: function (r) { return '=IF(O' + r + '="","",IF(COUNTIF($O$2:O' + r + ',O' + r + ')=1,MATCH(C' + r + ',$C$2:$C$5000,0)*100000+ROW(),""))'; } }
  ],
  "DO Tetap": rumusDOTotal_("DO Tetap", 7, 8).concat([
    { kol: 11, aktif: adaInboundPipil_, f: rumusPipilDO_("DO Tetap", "D") }
  ]),
  "DO PMT": rumusDOTotal_("DO PMT", 7, 8).concat([
    { kol: 14, aktif: adaInboundPipil_, f: rumusPipilDO_("DO PMT", "D") },
    { kol: 15, aktif: adaInboundPipil_, f: rumusPipilDO_("DO PMT", "K") },
    { kol: 11, f: function (r) { return '=COUNTIFS(' + rg_("Inbound Tongkol", "C") + ',B' + r + ',' + rg_("Inbound Tongkol", "P") + ',">0")'; } },
    { kol: 12, f: function (r) { return '=SUMIFS(' + rg_("Inbound Tongkol", "I") + ',' + rg_("Inbound Tongkol", "C") + ',B' + r + ',' + rg_("Inbound Tongkol", "J") + ',"DO PMT")'; } },
    { kol: 13, f: function (r) { return '=SUMIFS(' + rg_("Inbound Tongkol", "M") + ',' + rg_("Inbound Tongkol", "C") + ',B' + r + ',' + rg_("Inbound Tongkol", "J") + ',"DO PMT")'; } }
  ]),
  "DO Umum": rumusDOTotal_("DO Umum", 6, 7).concat([
    { kol: 9, aktif: adaInboundPipil_, f: rumusPipilDO_("DO Umum", "D") }
  ]),
  "Bed Dryer Pipil": [
    { kol: 11, f: function (r) { return '=IF(G' + r + '="Selesai",E' + r + '-J' + r + ',"")'; } }
  ],
  "Inbound Pipil": [
    { kol: 6, f: function (r) { return "=IFERROR(INDEX('Tabel Refraksi Pipil'!$B$2:$B$40,COUNTIF('Tabel Refraksi Pipil'!$A$2:$A$40,\"<\"&E" + r + ")+1),0)"; } },
    { kol: 7, f: function (r) {
      var x = "ROUND(D" + r + "*(100-MIN(100,F" + r + "))/100,6)";
      return "=IF(" + pg_("PEMBULATAN_BERAT_BAYAR", '"TERDEKAT"') + '="ATAS",ROUNDUP(' + x + ",0),ROUND(" + x + ",0))"; } },
    { kol: 9, f: function (r) { return rumusIdDOKol_(r, "H"); } },
    { kol: 10, f: rumusHargaPipil_ },
    { kol: 11, f: function (r) { return '=IF(J' + r + '="","",ROUND(G' + r + '*J' + r + ',0))'; } }
  ],
  "Proses": [
    { kol: 3, syarat: [{ sheet: "Proses Detail", kol: "A", rujuk: "A" }], f: function (r) {
      return '=ARRAYFORMULA(TEXTJOIN(", ",TRUE,IF(' + rg_("Proses Detail", "A") + '=A' + r + ',' + rg_("Proses Detail", "B") + ',"")))'; } },
    { kol: 4, syarat: [{ sheet: "Proses Detail", kol: "A", rujuk: "A" }], f: function (r) {
      return '=SUMIFS(' + rg_("Proses Detail", "C") + ',' + rg_("Proses Detail", "A") + ',A' + r + ')'; } },
    { kol: 9, f: function (r) { return "=D" + r + "-G" + r + "-H" + r; } },
    { kol: 10, f: function (r) { return "=IF(D" + r + "=0,0,G" + r + "/D" + r + ")"; } }
  ],
  "Proses Detail": [
    { kol: 4, syarat: [{ sheet: "Inbound Tongkol", kol: "A", rujuk: "B" }], f: function (r) {
      return '=IFERROR(INDEX(' + rg_("Inbound Tongkol", "E") + ',MATCH(B' + r + ',' + rg_("Inbound Tongkol", "A") + ',0)),"")'; } }
  ],
  "Lot Pipil": (function () {
    var PRS = [{ sheet: "Proses", kol: "A", rujuk: "A" }, { sheet: "Vertical Dryer", kol: "A", rujuk: "A" }, { sheet: "Inbound Pipil", kol: "A", rujuk: "A" }, { sheet: "Bed Dryer Pipil", kol: "A", rujuk: "A" }];
    // Satu lot pipil berasal dari: Proses (PR...), Vertical Dryer (VD...), atau pembelian pipil (Inbound Pipil)
    var dua = function (kolProses, kolVD, def, awalan, kolBeli, awalanBeli, kolBed, awalanBed) {
      return function (r) {
        var m = function (sheet) { return "MATCH(A" + r + "," + rg_(sheet, "A") + ",0)"; };
        var vd = "INDEX(" + rg_("Vertical Dryer", kolVD) + "," + m("Vertical Dryer") + ")";
        var beli = adaInboundPipil_()
          ? "IFERROR(" + (awalanBeli || "") + "INDEX(" + rg_("Inbound Pipil", kolBeli) + "," + m("Inbound Pipil") + ")," + def + ")" : def;
        var bed = sh_("Bed Dryer Pipil")                  // lot hasil bed dryer pipil (BD...)
          ? "IFERROR(" + (awalanBed || "") + "INDEX(" + rg_("Bed Dryer Pipil", kolBed) + "," + m("Bed Dryer Pipil") + ")," + beli + ")" : beli;
        return "=IFERROR(INDEX(" + rg_("Proses", kolProses) + "," + m("Proses") + "),IFERROR(" + (awalan || "") + vd + "," + bed + "))";
      };
    };
    return [
      { kol: 2, syarat: PRS, f: dua("B", "H", '""', null, "B", null, "H") },
      { kol: 3, syarat: PRS, f: dua("C", "F", '""', '"Vertical dryer dari: "&', "C", '"Dibeli dari: "&', "D", '"Bed dryer dari: "&') },
      { kol: 4, syarat: PRS, f: dua("G", "J", "0", null, "D", null, "J") },
      { kol: 5, syarat: PRS, f: dua("F", "I", "0", null, "E", null, "I") },
      { kol: 6, f: function (r) { return '=SUMIFS(' + rg_("Outbound Detail", "C") + ',' + rg_("Outbound Detail", "B") + ',A' + r + ',' + rg_("Outbound Detail", "E") + ',"<>Batal")'; } },
      { kol: 7, f: function (r) { return "=D" + r + "-F" + r + "+H" + r; } },
      { kol: 8, f: function (r) { return '=SUMIFS(' + rg_("Penyesuaian", "E") + ',' + rg_("Penyesuaian", "C") + ',"Pipil",' + rg_("Penyesuaian", "D") + ',A' + r + ')'; } }
    ];
  })(),
  "Outbound DO": [
    { kol: 9, f: function (r) { return '=-SUMIFS(' + rg_("Outbound Detail", "C") + ',' + rg_("Outbound Detail", "A") + ',A' + r + ',' + rg_("Outbound Detail", "E") + ',"Retur")'; } },
    { kol: 10, f: function (r) { return '=F' + r + '-SUMIFS(' + rg_("Outbound Detail", "C") + ',' + rg_("Outbound Detail", "A") + ',A' + r + ',' + rg_("Outbound Detail", "E") + ',"<>Retur")'; } }
  ],
  "Outbound Detail": [
    { kol: 4, syarat: [{ sheet: "Lot Pipil", kol: "A", rujuk: "B" }], f: function (r) {
      return '=IFERROR(INDEX(' + rg_("Lot Pipil", "E") + ',MATCH(B' + r + ',' + rg_("Lot Pipil", "A") + ',0)),"")'; } },
    { kol: 5, syarat: [{ sheet: "Outbound DO", kol: "A", rujuk: "A" }], pertahankan: "Retur", f: function (r) {
      return '=IFERROR(INDEX(' + rg_("Outbound DO", "H") + ',MATCH(A' + r + ',' + rg_("Outbound DO", "A") + ',0)),"")'; } }
  ],
  "Penempatan": [
    { kol: 8, f: function (r) { return '=IFERROR(INDEX(' + rg_("Inbound Tongkol", "C") + ',MATCH(A' + r + ',' + rg_("Inbound Tongkol", "A") + ',0)),"")'; } },
    { kol: 9, f: function (r) { return '=IFERROR(INDEX(' + rg_("Inbound Tongkol", "E") + ',MATCH(A' + r + ',' + rg_("Inbound Tongkol", "A") + ',0)),0)'; } }
  ],
  "Vertical Dryer": [
    { kol: 11, f: function (r) { return '=IF(J' + r + '="","",C' + r + '-J' + r + ')'; } },
    { kol: 12, f: function (r) { return '=IF(G' + r + '="Selesai",A' + r + ',"")'; } }
  ],
  "Harga Pabrik": [
    { kol: 7, f: function (r) {
      var H = function (k) { return "$" + k + "$2:$" + k + "$2000"; };
      return '=IFERROR(C' + r + '-AVERAGEIFS(' + H("C") + ',' + H("B") + ',B' + r + ',' + H("A") + ',MAXIFS(' + H("A") + ',' + H("B") + ',B' + r + ',' + H("A") + ',"<"&A' + r + ')),"")'; } }
  ]
};

// Pasang rumus pada baris r1..r2 sebuah sheet (baris tanpa isi di kolom A dilewati).
function terapkanRumus_(nama, r1, r2) {
  var sh = sh_(nama), defs = RUMUS_[nama];
  if (!sh || !defs) return;
  if (r2 === undefined) r2 = r1;
  if (r2 < r1) return;
  var n = r2 - r1 + 1, maxKol = 0;
  defs.forEach(function (d) { if ((!d.aktif || d.aktif()) && d.kol > maxKol) maxKol = d.kol; });
  if (sh.getMaxColumns() < maxKol) sh.insertColumnsAfter(sh.getMaxColumns(), maxKol - sh.getMaxColumns());

  var cache = {};
  var himpunan = function (sy) {
    var key = sy.sheet + "|" + sy.kol;
    if (!cache[key]) {
      cache[key] = {};
      var x = sh_(sy.sheet);
      if (x && x.getLastRow() > 1) {
        x.getRange(2, sy.kol.charCodeAt(0) - 64, x.getLastRow() - 1, 1).getValues().forEach(function (v) {
          if (v[0] !== "" && v[0] != null) cache[key][String(v[0]).trim().toUpperCase()] = true;
        });
      }
    }
    return cache[key];
  };
  var nilai = sh.getRange(r1, 1, n, maxKol).getValues();

  defs.forEach(function (d) {
    if (d.aktif && !d.aktif()) return;
    var arr = [];
    for (var i = 0; i < n; i++) {
      var baris = nilai[i], pakai = !(baris[0] === "" || baris[0] == null);
      if (pakai && d.syarat) {
        pakai = d.syarat.some(function (sy) {
          var k = String(baris[sy.rujuk.charCodeAt(0) - 65]).trim().toUpperCase();
          return !!himpunan(sy)[k];
        });
      }
      if (pakai && d.pertahankan && baris[d.kol - 1] === d.pertahankan) pakai = false;
      arr.push(pakai ? rumus_(d.f(r1 + i)) : null);
    }
    var i0 = 0;
    while (i0 < n) {                                 // tulis per ruas baris berurutan
      if (arr[i0] === null) { i0++; continue; }
      var j = i0;
      while (j + 1 < n && arr[j + 1] !== null) j++;
      var blok = [];
      for (var q = i0; q <= j; q++) blok.push([arr[q]]);
      sh.getRange(r1 + i0, d.kol, j - i0 + 1, 1).setValues(blok);
      i0 = j + 1;
    }
  });
}

// Pasang rumus pada SEMUA baris semua sheet (aman diulang). Dipakai migrasi dan menu "Sinkronkan rumus".
function terapkanRumusSemua_() {
  var ss = SpreadsheetApp.getActive();
  var pn = ss.getSheetByName("Penempatan");
  if (pn && pn.getMaxColumns() >= 9) pn.getRange("H1:I1").setValues([["Asal (Lahan)", "KA Lot (%)"]]);
  Object.keys(RUMUS_).forEach(function (nama) {
    var sh = ss.getSheetByName(nama);
    if (sh && sh.getLastRow() >= 2) terapkanRumus_(nama, 2, sh.getLastRow());
  });
  SpreadsheetApp.flush();
}

function sinkronkanRumus() {
  terapkanRumusSemua_();
  try { SpreadsheetApp.getUi().alert("Rumus semua sheet sudah disinkronkan. Perubahan manual sekarang menjalar otomatis."); } catch (e) {}
}

// Sisa tiap lot tongkol = berat timbang - total diproses (Proses Detail), lalu dikoreksi penyesuaian stok:
//  - penyesuaian negatif (susut/selisih opname) dikurangkan dari lot TERTUA yang masih punya sisa
//  - penyesuaian positif ditambahkan ke lot TERBARU
// Menu: cari data tongkol yang tidak sinkron. Tidak mengubah apa pun, hanya melaporkan.
function periksaDataTongkol() {
  var inb = sh_("Inbound Tongkol").getDataRange().getValues();
  var det = sh_("Proses Detail").getDataRange().getValues();
  var ada = {}, masuk = {}, dp = {}, yatim = {};
  for (var i = 1; i < inb.length; i++) {
    var id = String(inb[i][0]).trim().toUpperCase();
    if (id) { ada[id] = true; masuk[id] = Number(inb[i][3]) || 0; }
  }
  for (var j = 1; j < det.length; j++) {
    var k = String(det[j][1]).trim().toUpperCase(), kg = Number(det[j][2]) || 0;
    if (!k) continue;
    dp[k] = (dp[k] || 0) + kg;
    if (!ada[k]) yatim[k] = (yatim[k] || 0) + kg;
  }
  var baris = [], total = 0;
  Object.keys(yatim).forEach(function (x) { total += yatim[x]; baris.push("- " + x + ": " + fmt_(yatim[x], 0) + " kg"); });
  var lebih = [];
  Object.keys(masuk).forEach(function (x) {
    if (dp[x] && dp[x] > masuk[x] + 0.5) lebih.push("- " + x + ": diproses " + fmt_(dp[x], 0) + " kg, padahal masuk " + fmt_(masuk[x], 0) + " kg");
  });
  var teks = "PERIKSA DATA TONGKOL\n\n";
  teks += baris.length
    ? "1) Lot di Proses Detail yang TIDAK ADA di Inbound Tongkol (" + fmt_(total, 0) + " kg):\n" + baris.join("\n") +
      "\nBiasanya karena lot dihapus atau diinput ulang dengan ID baru, sedangkan catatan prosesnya masih memakai ID lama. " +
      "Perbaiki ID-nya di Proses Detail dan Penempatan, atau tambahkan kembali lotnya di Inbound.\n"
    : "1) Semua lot di Proses Detail ada di Inbound Tongkol. OK\n";
  teks += "\n" + (lebih.length
    ? "2) Lot yang diproses lebih banyak dari berat masuknya:\n" + lebih.join("\n") + "\nPeriksa berat timbang lot atau kg di Proses Detail.\n"
    : "2) Tidak ada lot yang diproses melebihi berat masuknya. OK\n");
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert(teks); } catch (e) {}
  return teks;
}

function daftarSisaTongkol_() {
  var inb = sh_("Inbound Tongkol").getDataRange().getValues();
  var det = sh_("Proses Detail").getDataRange().getValues();
  var dp = {};
  for (var j = 1; j < det.length; j++) {
    var k = String(det[j][1]).trim().toUpperCase();
    dp[k] = (dp[k] || 0) + (Number(det[j][2]) || 0);
  }
  var out = [];
  for (var i = 1; i < inb.length; i++) {
    if (!inb[i][0]) continue;
    var id = String(inb[i][0]).trim(), berat = Number(inb[i][3]) || 0;
    out.push({ lot: id, tgl: inb[i][1], asal: inb[i][2], berat: berat, ka: Number(inb[i][4]) || 0,
               sisa: berat - (dp[id.toUpperCase()] || 0), idx: i });
  }

  var adj = 0, sa = sh_("Penyesuaian");
  if (sa) {
    var da = sa.getDataRange().getValues();
    for (var q = 1; q < da.length; q++)
      if (String(da[q][2]).toLowerCase() === "tongkol") adj += Number(da[q][4]) || 0;
  }
  if (adj !== 0 && out.length) {
    var urut = out.slice().sort(function (x, y) { return (new Date(x.tgl) - new Date(y.tgl)) || (x.idx - y.idx); });
    if (adj < 0) {
      var butuh = -adj;
      urut.forEach(function (x) {
        if (butuh <= 0 || x.sisa <= 0) return;
        var amb = Math.min(x.sisa, butuh);
        x.sisa -= amb; butuh -= amb;
      });
    } else {
      urut[urut.length - 1].sisa += adj;
    }
  }
  return out;
}

// Sisa tiap lot pipil = hasil - terkirim (Outbound Detail, kecuali Batal; retur ikut mengurangi) + penyesuaian.
// Dihitung langsung dari data sheet supaya tidak bergantung pada rumus/lokal.
// Pipil tercampur di gudang: pembagian ke lot adalah ESTIMASI FIFO, total stok akurat.
function daftarSisaPipil_() {
  var lp = sh_("Lot Pipil").getDataRange().getValues();
  var det = sh_("Outbound Detail").getDataRange().getValues();
  var keluar = {}, adj = {};
  for (var j = 1; j < det.length; j++) {
    if (String(det[j][4]) === "Batal") continue;
    var k = String(det[j][1]).trim().toUpperCase();
    keluar[k] = (keluar[k] || 0) + (Number(det[j][2]) || 0);
  }
  var sa = sh_("Penyesuaian");
  if (sa) {
    var da = sa.getDataRange().getValues();
    for (var q = 1; q < da.length; q++) {
      if (String(da[q][2]).toLowerCase() !== "pipil") continue;
      var kl = String(da[q][3]).trim().toUpperCase();
      if (!kl || kl === "-") continue;
      adj[kl] = (adj[kl] || 0) + (Number(da[q][4]) || 0);
    }
  }
  var out = [];
  for (var i = 1; i < lp.length; i++) {
    if (!lp[i][0]) continue;
    var id = String(lp[i][0]).trim(), K = id.toUpperCase();
    var hasil = Number(lp[i][3]) || 0, terkirim = keluar[K] || 0, pen = adj[K] || 0;
    out.push({ lot: id, tgl: lp[i][1], hasil: hasil, ka: Number(lp[i][4]) || 0,
               terkirim: terkirim, adj: pen, sisa: hasil - terkirim + pen, idx: i });
  }
  return out;
}

// ---------- REFRAKSI (potongan berat untuk dasar bayar petani/lahan) ----------
// Stok fisik gudang memakai berat timbang SEBELUM refraksi. Refraksi hanya untuk dasar pembayaran.
// Settings: METODE_REFRAKSI = TABEL (sheet "Tabel Refraksi"), STANDAR, atau FAKTOR.
//   TABEL  : refraksi % diambil dari sheet "Tabel Refraksi": KA <= "KA sampai" pada baris pertama yang cocok;
//            baris dengan "KA sampai" kosong berlaku untuk KA di atas batas tertinggi.
// Untuk STANDAR/FAKTOR: KA_BATAS_REFRAKSI (mis. 23), FAKTOR_REFRAKSI.
//   STANDAR: refraksi % = (KA - batas) / (100 - batas) x 100
//   FAKTOR : refraksi % = (KA - batas) x FAKTOR_REFRAKSI   (% berat per 1% KA di atas batas)
function refraksiDariTabel_(ka, namaSheet) {
  var sh = sh_(namaSheet || "Tabel Refraksi");
  if (!sh) return { persen: 0, ok: false };
  var d = sh.getDataRange().getValues(), tingkat = [], atas = null;
  for (var i = 1; i < d.length; i++) {
    if (d[i][1] === "" || d[i][1] == null) continue;            // baris tanpa persen dilewati
    var persen = num_(d[i][1]);
    if (d[i][0] === "" || d[i][0] == null) { atas = persen; continue; }   // "di atas batas tertinggi"
    tingkat.push({ sampai: num_(d[i][0]), persen: persen });
  }
  tingkat.sort(function (a, b) { return a.sampai - b.sampai; });
  for (var k = 0; k < tingkat.length; k++)
    if (ka <= tingkat[k].sampai + 1e-9) return { persen: tingkat[k].persen, ok: true };
  return atas !== null ? { persen: atas, ok: true, luar: true } : { persen: 0, ok: false };
}

function hitungRefraksi_(ka) {
  var metode = String(setting_("METODE_REFRAKSI", "")).toUpperCase().trim();
  if (metode === "TABEL") return refraksiDariTabel_(ka);
  var batas = Number(setting_("KA_BATAS_REFRAKSI", 23));
  if (ka <= batas) return { persen: 0, ok: true };
  if (metode === "FAKTOR") {
    var f = Number(setting_("FAKTOR_REFRAKSI", 0));
    return f ? { persen: (ka - batas) * f, ok: true } : { persen: 0, ok: false };
  }
  if (metode === "STANDAR") return { persen: (ka - batas) / (100 - batas) * 100, ok: true };
  return { persen: 0, ok: false };   // aturan belum diisi di Settings
}

// ---------- REFRAKSI BIJI RUSAK ----------
// Biji rusak dibatasi BATAS_RUSAK (mis. 5%). Kelebihannya dikenai refraksi:
//   refraksi rusak % = (rusak - batas) x FAKTOR_RUSAK   (FAKTOR_RUSAK = % potongan berat per 1% rusak di atas batas)
function hitungRefraksiRusak_(rusak) {
  var batas = Number(setting_("BATAS_RUSAK", 5));
  if (rusak <= batas) return { persen: 0, ok: true };
  var f = Number(setting_("FAKTOR_RUSAK", 0));
  return f ? { persen: (rusak - batas) * f, ok: true } : { persen: 0, ok: false };
}

// ==========================================================
// REGISTRASI DO (pemasok tongkol): DO Tetap / DO PMT / DO Umum, harga pabrik, pengingat mingguan
// Sheet: "DO Tetap" (dengan No HP), "DO PMT", "DO Umum", "Harga Pabrik".
// Awalan ID lot tongkol mengikuti jenis DO (Settings: PREFIX_LOT_TETAP / PREFIX_LOT_PMT / PREFIX_LOT_UMUM).
// ==========================================================
var DO_JENIS = {
  tetap: { nama: "DO Tetap", sheet: "DO Tetap", idPrefix: "DT", lotKey: "PREFIX_LOT_TETAP", lotDef: "TKT" },
  pmt:   { nama: "DO PMT",   sheet: "DO PMT",   idPrefix: "DP", lotKey: "PREFIX_LOT_PMT",   lotDef: "TKP" },
  umum:  { nama: "DO Umum",  sheet: "DO Umum",  idPrefix: "DU", lotKey: "PREFIX_LOT_UMUM",  lotDef: "TKU" }
};
var DEF_PESAN = {
  doIngat: "Halo {nama}, ini pengingat mingguan dari gudang jagung.\nApakah ada jagung yang masuk minggu ini? Mohon kabari jika ada rencana pengiriman. Terima kasih.",
  hargaIngat: "⏰ *Pengingat update harga pembelian pabrik*\nHarga terakhir yang tercatat:\n{daftar}\nUpdate dengan: !harga [bentuk] [harga], contoh: !harga tongkol 4400",
  hargaBaru: "📢 INFO HARGA PEMBELIAN JAGUNG PATEN MEKAR TANI (PMT)\nYth. Supplier,\nDengan ini kami informasikan, mulai hari {hari}, {tanggal}, PMT menerima jagung berbonggol dengan harga pembelian Rp {harga}/kg\nPenerimaan KA Maks. {ka} % s.d pukul {jam} WIB\nUntuk info lebih lanjut hubungi kami, Terima Kasih"
};
// KA {ka} = KA DASAR harga pipil (di atas itu dikenakan refraksi); {ka_maks} = batas KA yang diterima (ujung Tabel Refraksi Pipil)
DEF_PESAN.hargaPipil = "📢 *INFO HARGA PEMBELIAN JAGUNG PIPILAN PATEN MEKAR TANI (PMT)*\n\nYth. Supplier,\nDengan ini kami informasikan, mulai *{hari}, {tanggal}*, PMT menerima jagung pipilan dengan harga pembelian *Rp. {harga}/kg* (harga dasar untuk KA maks. {ka} %)\n\n*KA di atas {ka} % dikenakan refraksi sesuai tabel, penerimaan s.d KA {ka_maks} %. Penerimaan s.d pukul {jam} WIB*\n\nUntuk info lebih lanjut hubungi kami, Terima Kasih";
DEF_PESAN.hargaPipilLama = "📢 *INFO HARGA PEMBELIAN JAGUNG PIPILAN PATEN MEKAR TANI (PMT)*\n\nYth. Supplier,\nDengan ini kami informasikan, mulai *{hari}, {tanggal}*, PMT menerima jagung pipilan dengan harga pembelian *Rp. {harga}/kg*\n\n*Penerimaan KA Maks. {ka} % s.d pukul {jam} WIB*\n\nUntuk info lebih lanjut hubungi kami, Terima Kasih";
var ringkasanKirimHarga_ = null;   // diisi oleh kirimNotifHarga_ (dibaca perintah !harga)
var HARI_ID = ["senin", "selasa", "rabu", "kamis", "jumat", "sabtu", "minggu"];

function jenisDO_(teks) {
  var x = String(teks || "").toLowerCase();
  if (x.indexOf("tetap") > -1) return "tetap";
  if (x.indexOf("pmt") > -1) return "pmt";
  if (x.indexOf("umum") > -1) return "umum";
  return "";
}

function awalanLot_(jenis) {
  if (!jenis) return "TK";
  var j = DO_JENIS[jenis];
  var a = String(setting_(j.lotKey, j.lotDef)).replace(/[^A-Za-z0-9]/g, "").toUpperCase();
  return a || j.lotDef;
}

function normNama_(t) { return String(t || "").toLowerCase().replace(/\s+/g, " ").trim(); }

function normHP_(t) {
  var d = String(t || "").replace(/\D/g, "");
  if (!d) return "";
  if (d.indexOf("62") === 0) return d;
  if (d.charAt(0) === "0") return "62" + d.substring(1);
  if (d.charAt(0) === "8") return "62" + d;
  return d;
}

function hpValid_(h) { return /^62\d{9,12}$/.test(String(h || "")); }

function judulKata_(t) { return String(t).replace(/\b[a-z]/g, function (c) { return c.toUpperCase(); }); }

function sebagaiTanggal_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === "[object Date]") return isNaN(v.getTime()) ? null : v;
  var d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function fmtTgl_(d) {
  return Utilities.formatDate(new Date(d), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "dd/MM/yyyy");
}

function pesanDariTemplat_(templat, peta) {
  var t = String(templat);
  Object.keys(peta).forEach(function (k) {
    t = t.replace(new RegExp("\\{\\s*" + k + "\\s*\\}", "gi"), function () { return String(peta[k]); });   // {harga}, {Harga}, { harga }
  });
  return t;
}

// Placeholder {xxx} yang masih tersisa setelah penggantian (berarti tidak dikenal)
function tokenSisa_(teks) {
  var m = String(teks).match(/\{[^{}\n]{1,30}\}/g) || [], u = [];
  m.forEach(function (x) { if (u.indexOf(x) < 0) u.push(x); });
  return u;
}

// Menu: periksa templat HARGA_PESAN_BARU dan tampilkan pratinjau dengan nilai contoh (tidak mengirim apa pun)
function cekTemplatHarga() {
  var tpl = String(setting_("HARGA_PESAN_BARU", DEF_PESAN.hargaBaru));
  var tahu = ["hari", "tanggal", "harga", "harga_rp", "selisih", "ka", "ka_maks", "jam", "daftar", "keterangan"];
  var sekarang = new Date();
  var contoh = { hari: namaHari_(sekarang), tanggal: fmtTgl_(sekarang), harga: "4.400", harga_rp: "Rp 4.400/kg", selisih: "naik Rp 100",
                 ka: "27", ka_maks: "27", jam: "16.30", daftar: "• Tongkol: Rp 4.400/kg", keterangan: "" };
  var hasil = pesanDariTemplat_(tpl, contoh), catatan = [];
  tokenSisa_(hasil).forEach(function (t) {
    var dalam = t.slice(1, -1);
    var kode = /[^A-Za-z_ ]/.test(dalam) ? " (karakter tak biasa, kode: " + dalam.split("").map(function (c) { return c.charCodeAt(0); }).join(",") + ")" : "";
    catatan.push("- " + t + " tidak dikenal" + kode);
  });
  if (/[\u200B-\u200D\uFEFF]/.test(tpl)) catatan.push("- Ada karakter tak terlihat di templat. Ketik ulang placeholder dengan tangan.");
  var teks = "TEMPLAT PESAN HARGA: " + (catatan.length ? "ADA MASALAH" : "OK") + "\n" + (catatan.length ? catatan.join("\n") + "\n" : "") +
    "\nPlaceholder yang tersedia: " + tahu.map(function (k) { return "{" + k + "}"; }).join(" ") +
    "\n\nPRATINJAU (nilai contoh):\n" + hasil;
  Logger.log(teks);
  try { SpreadsheetApp.getUi().alert(teks); } catch (e) {}
  return teks;
}

function namaHari_(tgl) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var u = Number(Utilities.formatDate(new Date(tgl), tz, "u"));          // 1 = Senin ... 7 = Minggu
  return judulKata_(HARI_ID[(u >= 1 && u <= 7 ? u : 1) - 1]);
}

// Jam ditulis "16.30". Menerima teks "16.30" / "16:30" / "16,30", angka 16.3, atau sel waktu.
function fmtJam_(v, def) {
  if (v === "" || v == null) return def;
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  if (Object.prototype.toString.call(v) === "[object Date]") return Utilities.formatDate(v, tz, "HH.mm");
  if (typeof v === "number") return v.toFixed(2);
  var m = String(v).trim().match(/^(\d{1,2})[.:,](\d{1,2})$/);
  if (!m) return def;
  return m[1] + "." + (m[2].length === 1 ? m[2] + "0" : m[2]);           // "16.3" dibaca 16.30
}

function fmtAngka_(n) { return String(n).replace(".", ","); }

// Berat bayar selalu BILANGAN BULAT kg, supaya nilai = berat bayar (yang tampil) x harga. Contoh: 1.491,5 kg -> 1.492 kg.
// Settings PEMBULATAN_BERAT_BAYAR: TERDEKAT (bawaan, 0,5 ke atas) atau ATAS (selalu ke atas).
function pembulatanBerat_() {
  return String(setting_("PEMBULATAN_BERAT_BAYAR", "TERDEKAT")).toUpperCase().trim() === "ATAS" ? "ATAS" : "TERDEKAT";
}
function hitungBayar_(berat, refTot) {
  var x = Math.round(berat * (100 - Math.min(100, refTot)) / 100 * 1e6) / 1e6;     // buang selisih desimal biner (1491,4999999 -> 1491,5)
  return pembulatanBerat_() === "ATAS" ? Math.ceil(x) : Math.round(x);
}

function kolomDO_(jenis) {
  return (jenis === "tetap" || jenis === "pmt")      // DO Tetap dan DO PMT: ada No HP
    ? { id: 1, nama: 2, hp: 3, lahan: 4, tgl: 5, status: 6, kirim: 7, total: 8, ingat: 9, cat: 10 }
    : { id: 1, nama: 2, lahan: 3, tgl: 4, status: 5, kirim: 6, total: 7, cat: 8 };
}

function bacaDO_(jenis) {
  var sh = sh_(DO_JENIS[jenis].sheet);
  if (!sh) return [];
  var k = kolomDO_(jenis), d = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0] && !d[i][1]) continue;
    out.push({
      row: i + 1, id: String(d[i][k.id - 1] || "").trim(), nama: String(d[i][k.nama - 1] || "").trim(),
      hp: k.hp ? normHP_(d[i][k.hp - 1]) : "", status: String(d[i][k.status - 1] || "Aktif").trim(),
      kirim: d[i][k.kirim - 1], total: Number(d[i][k.total - 1]) || 0, ingat: k.ingat ? d[i][k.ingat - 1] : ""
    });
  }
  return out;
}

function cariDO_(jenis, nama) {
  var n = normNama_(nama);
  if (!n) return null;
  var l = bacaDO_(jenis);
  for (var i = 0; i < l.length; i++) if (normNama_(l[i].nama) === n) return l[i];
  return null;
}

function idDOBerikut_(jenis) {
  var max = 0;
  bacaDO_(jenis).forEach(function (x) { var m = x.id.match(/(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
  var n = max + 1;
  return DO_JENIS[jenis].idPrefix + (n < 1000 ? ("000" + n).slice(-3) : String(n));
}

function daftarkanDO_(jenis, nama, hp, lahan, catatan) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sh_(DO_JENIS[jenis].sheet);
    if (!sh) throw new Error('Sheet "' + DO_JENIS[jenis].sheet + '" belum ada. Jalankan migrasiDO.');
    var ada = cariDO_(jenis, nama);
    if (ada) return { dup: true, id: ada.id };
    var id = idDOBerikut_(jenis), now = new Date();
    if (jenis === "tetap" || jenis === "pmt") sh.appendRow([id, nama, hp, lahan, now, "Aktif", "", 0, "", catatan]);
    else sh.appendRow([id, nama, lahan, now, "Aktif", "", 0, catatan]);
    terapkanRumus_(DO_JENIS[jenis].sheet, sh.getLastRow(), sh.getLastRow());
    return { dup: false, id: id };
  } finally { lock.releaseLock(); }
}

// Form Registrasi DO
function onRegistrasiDO(e) {
  var jenis = jenisDO_(fv_(e, "Jenis DO")), nama = fv_(e, "Nama DO");
  var hp = normHP_(fv_(e, "No HP")), lahan = fv_(e, "Lahan / Lokasi"), cat = fv_(e, "Catatan");
  if (!jenis || !nama) return wa_("❌ Registrasi DO gagal: jenis DO dan nama wajib diisi.");
  var peringatan = [];
  var punyaHP = (jenis === "tetap" || jenis === "pmt");
  if (!punyaHP && hp) { cat = (cat ? cat + " | " : "") + "No HP: " + hp; hp = ""; }
  if (punyaHP && !hpValid_(hp)) peringatan.push("No HP kosong atau tidak valid, DO ini tidak akan menerima " + (jenis === "tetap" ? "pengingat mingguan dan " : "") +
    "info harga. Isi kolom No HP di sheet " + DO_JENIS[jenis].nama + " (format 08xx atau 628xx).");
  var r = daftarkanDO_(jenis, nama, hp, lahan, cat);
  if (r.dup) return wa_("⚠️ *" + DO_JENIS[jenis].nama + "* \"" + nama + "\" sudah terdaftar (" + r.id + "). Tidak ada perubahan.");
  var pesan = "🧾 *REGISTRASI DO*\n━━━━━━━━━━━━━━━━\n🆔 *" + r.id + "*\n📌 " + DO_JENIS[jenis].nama + "\n👤 " + nama + "\n" +
    (punyaHP ? "📱 No HP: " + (hp || "-") + "\n" : "") + (lahan ? "📍 " + lahan + "\n" : "") +
    "🏷️ Awalan lot: " + awalanLot_(jenis) + "\n━━━━━━━━━━━━━━━━";
  peringatan.forEach(function (w) { pesan += "\n⚠️ " + w; });
  wa_(pesan);
}

// Dipanggil saat lot tongkol masuk: perbarui "Terakhir Kirim" dan "Total Kirim" DO
function catatKirimDO_(jenis, nama, tgl, berat) {
  if (!jenis) return { id: "-", teks: "⚠️ Jenis DO belum dipilih (lot diberi awalan TK).\n" };
  var sh = sh_(DO_JENIS[jenis].sheet);
  if (!sh) return { id: "-", teks: "" };
  var nm = DO_JENIS[jenis].nama, d = cariDO_(jenis, nama);
  if (!d) return { id: "-", teks: "⚠️ " + nm + ' "' + nama + '" belum terdaftar. Daftarkan lewat form Registrasi DO.\n' };
  return { id: d.id, teks: "👤 " + nm + ": " + d.nama + " (" + d.id + ")" + (d.status.toLowerCase() === "nonaktif" ? " ⚠️ berstatus Nonaktif" : "") + "\n" };
}

// ---------- Harga pembelian pabrik ----------
// Sheet "Harga Pabrik" = harga PEMBELIAN jagung dari DO. A Tanggal berlaku | B Untuk (bentuk / jenis DO, mis. "Tongkol")
// C Harga (Rp/kg) | D Keterangan | E Dicatat oleh | F Terkirim ("Ya") | G Selisih
function hargaTerakhir_() {
  var sh = sh_("Harga Pabrik"), out = {};
  if (!sh) return [];
  var d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    var pabrik = String(d[i][1] || "").trim(), harga = num_(d[i][2]);
    if (!d[i][0] || !pabrik || !(harga > 0)) continue;
    var tgl = tgl_(d[i][0]), key = normNama_(pabrik);
    if (!out[key] || tgl.getTime() >= out[key].tgl.getTime()) out[key] = { pabrik: pabrik, harga: harga, tgl: tgl };
  }
  return Object.keys(out).map(function (k) { return out[k]; }).sort(function (a, b) { return a.pabrik < b.pabrik ? -1 : 1; });
}

function teksDaftarHarga_(list) {
  return list.length
    ? list.map(function (x) { return "• " + x.pabrik + ": *Rp " + rb_(x.harga) + "/kg* (berlaku " + fmtTgl_(x.tgl) + ")"; }).join("\n")
    : "(belum ada data harga)";
}

// Tujuan notifikasi harga (Settings HARGA_KIRIM_KE): daftar dipisah koma dari GRUP, DO_TETAP, DO_PMT.
// Nilai lama tetap dikenali: KEDUANYA = GRUP + DO_TETAP, SEMUA = GRUP + DO_TETAP + DO_PMT.
function tujuanHarga_() {
  var t = String(setting_("HARGA_KIRIM_KE", "GRUP,DO_TETAP,DO_PMT")).toUpperCase().replace(/\s+/g, ""), set = {};
  t.split(/[,;+]/).forEach(function (x) {
    if (x === "KEDUANYA") { set.GRUP = true; set.DO_TETAP = true; }
    else if (x === "SEMUA") { set.GRUP = true; set.DO_TETAP = true; set.DO_PMT = true; }
    else if (x) set[x] = true;
  });
  if (!set.GRUP && !set.DO_TETAP && !set.DO_PMT) set.GRUP = true;          // jangan sampai tidak terkirim ke mana pun
  return set;
}

// Kirim ke DO aktif ber-No HP valid pada jenis yang diminta. Satu nomor menerima satu pesan.
function kirimKeDO_(jenisList, templat) {
  var mulai = Date.now(), nomorSudah = {}, hasil = { tetap: 0, pmt: 0, tanpaHP: 0 };
  jenisList.forEach(function (j) {
    if (!sh_(DO_JENIS[j].sheet)) return;
    bacaDO_(j).forEach(function (x) {
      if (x.status.toLowerCase() === "nonaktif") return;
      if (!hpValid_(x.hp)) { hasil.tanpaHP++; return; }
      if (nomorSudah[x.hp]) return;
      if (Date.now() - mulai > 270000) return;                       // batas waktu eksekusi Apps Script
      nomorSudah[x.hp] = true;
      kirimPesanLog(pesanDariTemplat_(templat, { nama: x.nama }), x.hp);
      hasil[j]++;
      Utilities.sleep(3000);                                         // jeda antar pesan
    });
  });
  return hasil;
}

// Kirim notifikasi untuk semua baris harga yang belum ditandai "Terkirim". Mengembalikan jumlah baris.
function kirimNotifHarga_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var pesanList = [], n = 0;                      // satu pesan per bentuk: bonggol dan pipil
  try {
    var sh = sh_("Harga Pabrik");
    if (!sh) return 0;
    var d = sh.getDataRange().getValues(), pending = [], prev = {};
    for (var i = 1; i < d.length; i++) {
      var pabrik = String(d[i][1] || "").trim(), harga = num_(d[i][2]);
      if (!d[i][0] || !pabrik || !(harga > 0)) continue;
      var item = { row: i + 1, tgl: tgl_(d[i][0]), pabrik: pabrik, harga: harga, ket: String(d[i][3] || "").trim(), ka: d[i][7], jam: d[i][8] };
      if (String(d[i][5] || "").trim()) {
        var kk = normNama_(pabrik);
        if (!prev[kk] || item.tgl.getTime() >= prev[kk].tgl.getTime()) prev[kk] = item;
      } else pending.push(item);
    }
    if (!pending.length) return 0;
    pending.sort(function (a, b) { return (a.tgl.getTime() - b.tgl.getTime()) || (a.row - b.row); });

    pending.forEach(function (p) {
      var key = normNama_(p.pabrik), pv = prev[key], sel = pv ? p.harga - pv.harga : null;
      p.selisih = sel;
      p.baris = "• " + p.pabrik + ": *Rp " + rb_(p.harga) + "/kg*" +
        (sel === null ? " (harga pertama)" : sel > 0 ? " (naik Rp " + rb_(sel) + ")" : sel < 0 ? " (turun Rp " + rb_(-sel) + ")" : " (tetap)");
      prev[key] = p;
    });
    var labelBeli = normNama_(setting_("HARGA_LABEL_PEMBELIAN", "Tongkol")), labelPipil = normNama_(setting_("HARGA_LABEL_PIPIL", "Pipil"));
    var kandB = pending.filter(function (p) { return normNama_(p.pabrik) === labelBeli; });
    var kandP = pending.filter(function (p) { return normNama_(p.pabrik) === labelPipil; });
    var lain = pending.filter(function (p) { var k = normNama_(p.pabrik); return k !== labelBeli && k !== labelPipil; });
    var grup = [];
    if (kandB.length || lain.length || !kandP.length) {
      var kb = kandB.length ? kandB : (lain.length ? lain : pending);       // bentuk lain/tanpa label: perilaku lama (satu pesan harga terbaru)
      grup.push({ rows: kb, tpl: "HARGA_PESAN_BARU", def: DEF_PESAN.hargaBaru, kaKey: "HARGA_KA_MAKS", kaDef: 27, maksKey: "", maksDef: 0 });
    }
    if (kandP.length) grup.push({ rows: kandP, tpl: "HARGA_PESAN_PIPIL", def: DEF_PESAN.hargaPipil, kaKey: "HARGA_KA_DASAR_PIPIL", kaDef: 17, maksKey: "HARGA_KA_MAKS_PIPIL", maksDef: 30 });

    var jamDef = fmtJam_(setting_("HARGA_JAM_TERIMA", "16.30"), "16.30");
    grup.forEach(function (g) {
      var utama = g.rows[g.rows.length - 1], kets = [], sel = utama.selisih;
      g.rows.forEach(function (p) { if (p.ket && kets.indexOf(p.ket) < 0) kets.push(p.ket); });
      var kaBaris = (utama.ka === "" || utama.ka == null || isNaN(num_(utama.ka))) ? Number(setting_(g.kaKey, g.kaDef)) : num_(utama.ka);
      var pesan = pesanDariTemplat_(setting_(g.tpl, g.def), {
        hari: namaHari_(utama.tgl), tanggal: fmtTgl_(utama.tgl), harga: rb_(utama.harga), harga_rp: "Rp " + rb_(utama.harga) + "/kg",
        selisih: sel === null || sel === undefined ? "" : sel > 0 ? "naik Rp " + rb_(sel) : sel < 0 ? "turun Rp " + rb_(-sel) : "tetap",
        ka: fmtAngka_(kaBaris), ka_maks: fmtAngka_(g.maksKey ? Number(setting_(g.maksKey, g.maksDef)) : kaBaris), jam: fmtJam_(utama.jam, jamDef),
        daftar: g.rows.map(function (p) { return p.baris; }).join("\n"), keterangan: kets.length ? "📝 " + kets.join("; ") : ""
      }).replace(/\n+$/, "");
      var blokir = tokenSisa_(pesan);            // placeholder tidak dikenal: jangan kirim teks rusak ke DO
      if (blokir.length) pesan = "⚠️ *Pesan harga TIDAK dikirim ke DO.* Templat " + g.tpl + " memuat placeholder yang tidak dikenal: " +
        blokir.join(" ") + ". Perbaiki di Settings (menu Gudang Jagung > Cek templat pesan harga), lalu kirim ulang harganya.\n\n" + pesan;
      pesanList.push({ pesan: pesan, blokir: blokir });
    });

    // tandai dulu supaya tidak terkirim ganda bila pengiriman terhenti di tengah
    pending.forEach(function (p) { sh.getRange(p.row, 6).setValue("Ya"); terapkanRumus_("Harga Pabrik", p.row, p.row); });
    n = pending.length;
  } finally { lock.releaseLock(); }

  var tujuanAsli = tujuanHarga_(), blokirSemua = [], jenisSemua = [], tetapMax = 0, pmtMax = 0, tanpaHPMax = 0, adaGrup = false;
  pesanList.forEach(function (x) {
    var tujuan = x.blokir.length ? { GRUP: true } : tujuanAsli, jenisKirim = [];
    x.blokir.forEach(function (t) { if (blokirSemua.indexOf(t) < 0) blokirSemua.push(t); });
    if (tujuan.DO_TETAP) jenisKirim.push("tetap");
    if (tujuan.DO_PMT) jenisKirim.push("pmt");
    if (tujuan.GRUP) { wa_(x.pesan); adaGrup = true; }
    var hasilDO = jenisKirim.length ? kirimKeDO_(jenisKirim, x.pesan) : { tetap: 0, pmt: 0, tanpaHP: 0 };
    jenisKirim.forEach(function (j) { if (jenisSemua.indexOf(j) < 0) jenisSemua.push(j); });
    tetapMax = Math.max(tetapMax, hasilDO.tetap); pmtMax = Math.max(pmtMax, hasilDO.pmt); tanpaHPMax = Math.max(tanpaHPMax, hasilDO.tanpaHP);
  });
  ringkasanKirimHarga_ = { blokir: blokirSemua, grup: adaGrup, jenis: jenisSemua, tetap: tetapMax, pmt: pmtMax, tanpaHP: tanpaHPMax, jumlahPesan: pesanList.length };
  return n;
}

// Trigger edit (terpasang oleh pasangTrigger_): harga yang diketik manual di sheet langsung dikirim
function onEditHarga(e) {
  try {
    if (!e || !e.range || e.range.getSheet().getName() !== "Harga Pabrik") return;
    if (String(setting_("HARGA_KIRIM_MODE", "SEGERA")).toUpperCase().trim() !== "SEGERA") return;
    kirimNotifHarga_();
  } catch (err) { catatError_("Harga Pabrik", err); }
}

// ---------- Nilai pembelian per lot: berat bayar x harga beli yang berlaku pada tanggal lot ----------
// Satu harga untuk semua DO: baris sheet "Harga Pabrik" dengan label HARGA_LABEL_PEMBELIAN (bawaan "Tongkol").
// Nilai disimpan sebagai angka saat lot dicatat (kolom L harga, M nilai); harga yang berubah kemudian tidak mengubah lot lama
// kecuali kamu menjalankan hitungUlangNilaiPembelian.
function daftarHargaBeli_(kunciLabel, labelDef) {
  var sh = sh_("Harga Pabrik"), out = [];
  if (!sh) return out;
  var label = normNama_(setting_(kunciLabel || "HARGA_LABEL_PEMBELIAN", labelDef || "Tongkol"));
  var d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    var harga = num_(d[i][2]);
    if (!d[i][0] || normNama_(d[i][1]) !== label || !(harga > 0)) continue;
    out.push({ tgl: tgl_(d[i][0]), harga: harga, row: i });
  }
  out.sort(function (a, b) { return (a.tgl.getTime() - b.tgl.getTime()) || (a.row - b.row); });
  return out;
}

function cariHarga_(list, tgl) {
  var t = new Date(tgl).getTime() + 86399999, hasil = null;      // harga yang berlaku sampai akhir hari lot
  list.forEach(function (x) { if (x.tgl.getTime() <= t) hasil = x; });
  return hasil;
}

// Harga beli dan nilai pembelian sekarang RUMUS (mengikuti sheet Harga Pabrik). Fungsi ini hanya memasang ulang rumusnya.
function hitungUlangNilaiPembelian() {
  var si = sh_("Inbound Tongkol");
  if (!si) throw new Error('Sheet "Inbound Tongkol" tidak ditemukan.');
  var last = si.getLastRow();
  if (last >= 2) terapkanRumus_("Inbound Tongkol", 2, last);
  SpreadsheetApp.flush();
  try { SpreadsheetApp.getUi().alert("Rumus harga beli dan nilai pembelian dipasang pada " + Math.max(last - 1, 0) + " lot. Nilainya kini otomatis mengikuti sheet Harga Pabrik."); } catch (e) {}
}

function nilaiPerDO_(dari, sampai) {
  var d = sh_("Inbound Tongkol").getDataRange().getValues(), grup = {}, daftar = [];
  var tot = { kg: 0, bayar: 0, nilai: 0, tanpa: 0, tanpaKg: 0 };
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    var t = new Date(d[i][1]);
    if (isNaN(t.getTime()) || t < dari || t > sampai) continue;
    var jenis = String(d[i][9] || ""), nama = String(d[i][2] || "").trim() || "(tanpa nama)";
    var key = jenis + "|" + normNama_(nama);
    var berat = Number(d[i][3]) || 0;
    var bayar = hitungBayar_(berat, (Number(d[i][6]) || 0) + (Number(d[i][7]) || 0));
    var adaNilai = d[i][12] !== "" && d[i][12] != null && !isNaN(Number(d[i][12]));
    var nilai = adaNilai ? Number(d[i][12]) : 0;
    if (!grup[key]) { grup[key] = { nama: nama, jenis: jenis, kg: 0, bayar: 0, nilai: 0, tanpa: 0 }; daftar.push(grup[key]); }
    var g = grup[key];
    g.kg += berat; g.bayar += bayar; g.nilai += nilai;
    tot.kg += berat; tot.bayar += bayar; tot.nilai += nilai;
    if (!adaNilai) { g.tanpa++; tot.tanpa++; tot.tanpaKg += berat; }
  }
  daftar.sort(function (a, b) { return b.nilai - a.nilai; });
  tot.daftar = daftar;
  return tot;
}

function teksNilaiPerDO_(dari, sampai) {
  var h = nilaiPerDO_(dari, sampai);
  var judul = "💵 *PEMBELIAN PER DO*\n📅 " + fmtTgl_(dari) + " - " + fmtTgl_(sampai) + "\n━━━━━━━━━━━━━━━━\n";
  if (!h.daftar.length) return judul + "_Tidak ada lot pada periode ini._";
  var baris = h.daftar.slice(0, 15).map(function (x, i) {
    return (i + 1) + ". " + x.nama + (x.jenis ? " (" + x.jenis + ")" : "") + "\n   " + rb_(x.kg) + " kg timbang | " + rb_(x.bayar) +
      " kg bayar | *Rp " + rb_(x.nilai) + "*" + (x.tanpa ? " ⚠️ " + x.tanpa + " lot tanpa harga" : "");
  });
  return judul + baris.join("\n") + (h.daftar.length > 15 ? "\n... dan " + (h.daftar.length - 15) + " DO lainnya" : "") +
    "\n━━━━━━━━━━━━━━━━\nTotal: " + rb_(h.kg) + " kg timbang | " + rb_(h.bayar) + " kg bayar | *Rp " + rb_(h.nilai) + "*" +
    (h.tanpa ? "\n⚠️ " + h.tanpa + " lot (" + rb_(h.tanpaKg) + " kg) belum ada harga, nilainya belum dihitung" : "");
}

function kirimPengingatHarga_() {
  var list = hargaTerakhir_(), tglMax = null;
  list.forEach(function (x) { if (!tglMax || x.tgl.getTime() > tglMax.getTime()) tglMax = x.tgl; });
  var hari = tglMax ? Math.floor((Date.now() - tglMax.getTime()) / 86400000) : "-";
  wa_(pesanDariTemplat_(setting_("PENGINGAT_HARGA_PESAN", DEF_PESAN.hargaIngat),
    { tanggal: tglMax ? fmtTgl_(tglMax) : "-", hari: hari, daftar: teksDaftarHarga_(list) }));
}

// ---------- Pengingat terjadwal ----------
// Settings per pengingat (PENGINGAT_DO / PENGINGAT_HARGA): _AKTIF (YA/TIDAK), _HARI (Senin..Minggu), _JAM (0-23),
// _INTERVAL_MINGGU (1 = tiap minggu, 2 = tiap 2 minggu, ...), _PESAN (templat), _TERAKHIR (diisi otomatis)
function hariKe_(t) {
  var x = String(t).toLowerCase().trim(), i = HARI_ID.indexOf(x);
  if (i > -1) return i + 1;
  var n = Number(x);
  return (n >= 1 && n <= 7) ? n : 1;
}

function pengingatJatuhTempo_(kunci, now) {
  if (String(setting_(kunci + "_AKTIF", "YA")).toUpperCase().trim() !== "YA") return false;
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var hariIni = Number(Utilities.formatDate(now, tz, "u")), jamIni = Number(Utilities.formatDate(now, tz, "H"));
  if (hariIni !== hariKe_(setting_(kunci + "_HARI", "Senin"))) return false;
  var jam = Number(setting_(kunci + "_JAM", 8));
  if (isNaN(jam)) jam = 8;
  if (jamIni < jam) return false;
  var interval = Math.max(1, Number(setting_(kunci + "_INTERVAL_MINGGU", 1)) || 1);
  var terakhir = sebagaiTanggal_(setting_(kunci + "_TERAKHIR", ""));
  if (terakhir && (now.getTime() - terakhir.getTime()) / 86400000 < 7 * interval - 1) return false;
  return true;
}

// paksa=true: kirim ke semua DO Tetap aktif, abaikan jadwal dan penanda "sudah dikirim"
function kirimPengingatDO_(paksa) {
  if (!sh_("DO Tetap")) return { kirim: 0, lewati: 0, sisa: 0, selesai: true };
  var sh = sh_("DO Tetap"), k = kolomDO_("tetap");
  var templat = setting_("PENGINGAT_DO_PESAN", DEF_PESAN.doIngat);
  var lewatiSudahKirim = String(setting_("PENGINGAT_DO_LEWATI_YANG_SUDAH_KIRIM", "TIDAK")).toUpperCase().trim() === "YA";
  var now = new Date(), mulai = Date.now(), kirim = 0, lewati = 0, sisa = 0;
  bacaDO_("tetap").forEach(function (x) {
    if (x.status.toLowerCase() === "nonaktif" || !hpValid_(x.hp)) return;
    if (!paksa) {
      var ing = sebagaiTanggal_(x.ingat), kir = sebagaiTanggal_(x.kirim);
      if (ing && now.getTime() - ing.getTime() < 20 * 3600000) { lewati++; return; }          // sudah dikirim pada siklus ini
      if (lewatiSudahKirim && kir && now.getTime() - kir.getTime() < 7 * 86400000) { lewati++; return; }
    }
    if (Date.now() - mulai > 270000) { sisa++; return; }                                       // lanjut di jalan berikutnya
    kirimPesanLog(pesanDariTemplat_(templat, { nama: x.nama }), x.hp);
    sh.getRange(x.row, k.ingat).setValue(now);
    kirim++;
    Utilities.sleep(3000);
  });
  return { kirim: kirim, lewati: lewati, sisa: sisa, selesai: sisa === 0 };
}

// Dipanggil tiap jam oleh trigger
function jalankanPengingat() {
  var now = new Date(), st = sh_("Settings");
  try {
    if (pengingatJatuhTempo_("PENGINGAT_DO", now)) {
      var r = kirimPengingatDO_(false);
      if (r.selesai) {
        aturSetting_(st, "PENGINGAT_DO_TERAKHIR", now, "Diisi otomatis: waktu pengingat DO Tetap terakhir selesai dikirim");
        if (r.kirim > 0) wa_("📨 Pengingat mingguan terkirim ke " + r.kirim + " DO Tetap.");
      }
    }
  } catch (e1) { catatError_("Pengingat DO", e1); }

  try {
    if (pengingatJatuhTempo_("PENGINGAT_HARGA", now)) {
      var interval = Math.max(1, Number(setting_("PENGINGAT_HARGA_INTERVAL_MINGGU", 1)) || 1);
      var lewati = String(setting_("PENGINGAT_HARGA_LEWATI_JIKA_SUDAH_UPDATE", "YA")).toUpperCase().trim() === "YA";
      var terbaru = null;
      hargaTerakhir_().forEach(function (x) { if (!terbaru || x.tgl.getTime() > terbaru.getTime()) terbaru = x.tgl; });
      if (!(lewati && terbaru && (now.getTime() - terbaru.getTime()) / 86400000 < 7 * interval - 1)) kirimPengingatHarga_();
      aturSetting_(st, "PENGINGAT_HARGA_TERAKHIR", now, "Diisi otomatis: waktu pengingat harga terakhir diproses");
    }
  } catch (e2) { catatError_("Pengingat Harga", e2); }

  try { kirimNotifHarga_(); } catch (e3) { catatError_("Notifikasi Harga", e3); }   // susulan untuk harga yang belum terkirim
}

function kirimPengingatDOSekarang() {
  var r = kirimPengingatDO_(true);
  try { SpreadsheetApp.getUi().alert("Pengingat terkirim ke " + r.kirim + " DO Tetap."); } catch (e) {}
}
function kirimPengingatHargaSekarang() {
  kirimPengingatHarga_();
  try { SpreadsheetApp.getUi().alert("Pengingat harga dikirim ke grup."); } catch (e) {}
}
function kirimNotifHargaSekarang() {
  var n = kirimNotifHarga_();
  try { SpreadsheetApp.getUi().alert(n ? n + " harga baru dikirim." : "Tidak ada harga baru yang tertunda."); } catch (e) {}
}

// ==========================================================
// REKAP DO PMT: berapa kg tiap DO PMT memasukkan jagung, dan dari petani / lahan mana saja
// ==========================================================
function dataPMT_(dari, sampai) {
  var d = sh_("Inbound Tongkol").getDataRange().getValues(), peta = {}, urut = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0] || String(d[i][9]).trim() !== "DO PMT") continue;
    var t = new Date(d[i][1]);
    if (dari && (isNaN(t.getTime()) || t < dari || t > sampai)) continue;
    var nama = String(d[i][2] || "").trim() || "(tanpa nama)", key = normNama_(nama);
    var pet = String(d[i][13] || "").trim() || "(tanpa petani)", pk = normNama_(pet);
    var berat = Number(d[i][3]) || 0;
    var bayar = hitungBayar_(berat, (Number(d[i][6]) || 0) + (Number(d[i][7]) || 0));
    if (!peta[key]) { peta[key] = { nama: nama, kg: 0, bayar: 0, n: 0, petani: {}, pu: [] }; urut.push(peta[key]); }
    var g = peta[key];
    g.kg += berat; g.bayar += bayar; g.n++;
    if (!g.petani[pk]) { g.petani[pk] = { nama: pet, kg: 0, bayar: 0, n: 0 }; g.pu.push(g.petani[pk]); }
    var p = g.petani[pk];
    p.kg += berat; p.bayar += bayar; p.n++;
  }
  return urut;
}

function teksPMT_(cari, dari, sampai) {
  var daftar = dataPMT_(dari, sampai);
  var periode = dari ? fmtTgl_(dari) + " - " + fmtTgl_(sampai) : "semua periode";
  var judul = "👥 *DO PMT*\n📅 " + periode + "\n━━━━━━━━━━━━━━━━\n";
  if (!daftar.length) return judul + "_Belum ada lot dari DO PMT pada periode ini._";
  var c = normNama_(cari);

  if (!c) {
    daftar.sort(function (a, b) { return b.kg - a.kg; });
    var tot = 0, totB = 0;
    var baris = daftar.slice(0, 20).map(function (x, i) {
      return (i + 1) + ". " + x.nama + ": *" + rb_(x.kg) + " kg* (" + x.n + " kiriman, " + x.pu.length + " petani/lahan)";
    });
    daftar.forEach(function (x) { tot += x.kg; totB += x.bayar; });
    return judul + baris.join("\n") + (daftar.length > 20 ? "\n... dan " + (daftar.length - 20) + " DO lainnya" : "") +
      "\n━━━━━━━━━━━━━━━━\nTotal: *" + rb_(tot) + " kg* timbang | " + rb_(totB) + " kg bayar\n_Rincian: !pmt [nama DO]_";
  }

  var cocok = daftar.filter(function (x) { return normNama_(x.nama) === c; });
  if (!cocok.length) cocok = daftar.filter(function (x) { return normNama_(x.nama).indexOf(c) > -1; });
  if (!cocok.length) return judul + 'DO PMT "' + cari + '" tidak ditemukan.\nYang ada: ' + daftar.map(function (x) { return x.nama; }).join(", ");
  if (cocok.length > 1) return judul + "Ada beberapa nama yang cocok, tulis lebih lengkap:\n" + cocok.map(function (x) { return "• " + x.nama; }).join("\n");

  var g = cocok[0];
  g.pu.sort(function (a, b) { return b.kg - a.kg; });
  return "💼 *" + g.nama + " (DO PMT)*\n📅 " + periode + "\n━━━━━━━━━━━━━━━━\n" +
    "Total masuk: *" + rb_(g.kg) + " kg* timbang | " + rb_(g.bayar) + " kg bayar\n" +
    g.n + " kiriman dari " + g.pu.length + " petani/lahan\n━━━━━━━━━━━━━━━━\n" +
    g.pu.map(function (p, i) { return (i + 1) + ". " + p.nama + ": *" + rb_(p.kg) + " kg* (" + p.n + " kiriman)"; }).join("\n");
}

// Sheet "Rekap DO PMT" (berisi rumus, hidup): ringkasan per DO PMT terdaftar + rincian per petani/lahan.
function perbaruiRekapPMT_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName("Rekap DO PMT") || ss.insertSheet("Rekap DO PMT");
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (e) {}
  sh.clear();
  var IN = function (k) { return rg_("Inbound Tongkol", k); };
  var NA = 50, NB = 300;
  var rA0 = 6, rAt = rA0 + NA, rB0 = rAt + 5;
  var B = [], tambah = function (arr) { arr = arr || []; while (arr.length < 9) arr.push(""); B.push(arr); };

  tambah(["REKAP DO PMT"]);
  tambah(["Berapa kg tiap DO PMT memasukkan jagung dan dari petani / lahan mana. Semua angka adalah rumus dari sheet Inbound Tongkol, jadi ikut berubah saat data diperbaiki."]);
  tambah();
  tambah(["PER DO PMT (dari sheet DO PMT)"]);
  tambah(["No", "DO PMT", "Jumlah Kiriman", "Jumlah Petani / Lahan", "Total Timbang (kg)", "Berat Bayar (kg)", "Nilai Pembelian (Rp)", "Terakhir Kirim"]);
  for (var k = 1; k <= NA; k++) {
    var r = rA0 + k - 1;
    tambah(['=IF(B' + r + '="","",' + k + ')',
      "=IFERROR(IF(INDEX('DO PMT'!$B$2:$B$1000," + k + ')="","",INDEX(\'DO PMT\'!$B$2:$B$1000,' + k + ')),"")',
      '=IF(B' + r + '="","",COUNTIFS(' + IN("C") + ',B' + r + ',' + IN("J") + ',"DO PMT"))',
      '=IF(B' + r + '="","",COUNTIFS(' + IN("C") + ',B' + r + ',' + IN("P") + ',">0"))',
      '=IF(B' + r + '="","",SUMIFS(' + IN("D") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"DO PMT"))',
      '=IF(B' + r + '="","",SUMIFS(' + IN("I") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"DO PMT"))',
      '=IF(B' + r + '="","",SUMIFS(' + IN("M") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"DO PMT"))',
      '=IF(B' + r + '="","",IF(C' + r + '=0,"",MAXIFS(' + IN("B") + ',' + IN("C") + ',B' + r + ',' + IN("J") + ',"DO PMT")))']);
  }
  tambah(["", "TOTAL", "=SUM(C" + rA0 + ":C" + (rAt - 1) + ")", "", "=SUM(E" + rA0 + ":E" + (rAt - 1) + ")",
          "=SUM(F" + rA0 + ":F" + (rAt - 1) + ")", "=SUM(G" + rA0 + ":G" + (rAt - 1) + ")"]);
  tambah(); tambah();
  tambah(["RINCIAN PER PETANI / LAHAN (dikelompokkan per DO PMT)"]);
  tambah(["No", "DO PMT", "Petani / Lahan", "Jumlah Kiriman", "Total Timbang (kg)", "Berat Bayar (kg)", "Nilai Pembelian (Rp)", "Terakhir Kirim", "Kunci (otomatis)"]);
  for (var j = 1; j <= NB; j++) {
    var q = rB0 + j - 1;
    tambah(['=IF(I' + q + '="","",' + j + ')',
      '=IF(I' + q + '="","",LEFT(I' + q + ',FIND("|",I' + q + ')-1))',
      '=IF(I' + q + '="","",MID(I' + q + ',FIND("|",I' + q + ')+1,200))',
      '=IF(I' + q + '="","",COUNTIFS(' + IN("O") + ',I' + q + '))',
      '=IF(I' + q + '="","",SUMIFS(' + IN("D") + ',' + IN("O") + ',I' + q + '))',
      '=IF(I' + q + '="","",SUMIFS(' + IN("I") + ',' + IN("O") + ',I' + q + '))',
      '=IF(I' + q + '="","",SUMIFS(' + IN("M") + ',' + IN("O") + ',I' + q + '))',
      '=IF(I' + q + '="","",MAXIFS(' + IN("B") + ',' + IN("O") + ',I' + q + '))',
      '=IFERROR(INDEX(' + IN("O") + ',MATCH(SMALL(' + IN("P") + ',' + j + '),' + IN("P") + ',0)),"")']);
  }
  var rows = B.map(function (r) { return r.map(function (v) { return (typeof v === "string" && v.charAt(0) === "=") ? rumus_(v) : v; }); });
  if (sh.getMaxRows() < rows.length + 5) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 5 - sh.getMaxRows());
  if (sh.getMaxColumns() < 9) sh.insertColumnsAfter(sh.getMaxColumns(), 9 - sh.getMaxColumns());
  sh.getRange(1, 1, rows.length, 9).setValues(rows);

  sh.getRange(1, 1).setFontSize(14).setFontWeight("bold");
  sh.getRange(2, 1).setFontColor("#5F5E5A");
  [4, rAt + 3].forEach(function (r) { sh.getRange(r, 1, 1, 9).setFontWeight("bold").setBackground("#d9ead3"); });
  [5, rAt + 4].forEach(function (r) { sh.getRange(r, 1, 1, 9).setFontWeight("bold").setBackground("#f3f3f3").setWrap(true); });
  sh.getRange(rAt, 1, 1, 9).setFontWeight("bold");
  sh.getRange(rA0, 3, NA + 1, 5).setNumberFormat("#,##0");
  sh.getRange(rA0, 8, NA, 1).setNumberFormat("dd/MM/yyyy");
  sh.getRange(rB0, 4, NB, 4).setNumberFormat("#,##0");
  sh.getRange(rB0, 8, NB, 1).setNumberFormat("dd/MM/yyyy");
  sh.getRange(rB0, 9, NB, 1).setFontColor("#999999");
  sh.setColumnWidth(1, 45); sh.setColumnWidth(2, 190); sh.setColumnWidth(3, 190);
  for (var c = 4; c <= 9; c++) sh.setColumnWidth(c, 130);
}

// ==========================================================
// BED DRYER & LANTAI: pelacakan lokasi tongkol
// Sheet "Penempatan": A ID Lot | B Tempat | C Kg (estimasi) | D Waktu Masuk | E Status | F ID Proses | G Catatan
// Status "Di Tempat" = masih di sana, "Diambil" = sudah dipipil. Tonase per tempat = ESTIMASI dari kapasitas dryer.
// Settings: DRYER_JUMLAH (3), DRYER_KAPASITAS_KG (10000), DRYER_JAM (8), DRYER_PENURUNAN_KA (4), DRYER_SUSUT_BERAT_PERSEN (6)
// ==========================================================
function dryerCfg_() {
  return {
    jumlah: Number(setting_("DRYER_JUMLAH", 3)) || 3,
    kapasitas: Number(setting_("DRYER_KAPASITAS_KG", 10000)) || 10000,
    jam: Number(setting_("DRYER_JAM", 8)) || 8,
    turunKa: Number(setting_("DRYER_PENURUNAN_KA", 4)) || 4,
    susutBerat: (function () {                       // % susut berat pada pengeringan penuh; 0 = pakai rumus dari penurunan KA
      var v = Number(setting_("DRYER_SUSUT_BERAT_PERSEN", 6));
      return isNaN(v) ? 6 : v;
    })()
  };
}

function normTempat_(t) {
  var x = String(t || "").toLowerCase().trim();
  if (/lantai/.test(x)) return "Lantai";
  var m = x.match(/dryer\s*([0-9]+)/);
  return m ? "Dryer " + m[1] : "";
}

function namaTempat_() {
  var n = [], c = dryerCfg_();
  for (var i = 1; i <= c.jumlah; i++) n.push("Dryer " + i);
  n.push("Lantai");
  return n;
}

// "Dryer 2, Dryer 1, Lantai" -> ["Dryer 1", "Dryer 2", "Lantai"] (dryer berurutan, lantai terakhir)
function daftarTempat_(teks) {
  var ada = {};
  String(teks || "").split(/[,;]/).forEach(function (t) { var n = normTempat_(t); if (n) ada[n] = true; });
  return namaTempat_().filter(function (n) { return ada[n]; });
}

function bacaPenempatan_() {
  var sp = sh_("Penempatan");
  if (!sp) throw new Error('Sheet "Penempatan" belum ada. Jalankan migrasiDryer.');
  var d = sp.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    out.push({ row: i + 1, lot: String(d[i][0]).trim(), tempat: String(d[i][1]).trim(), kg: Number(d[i][2]) || 0,
               waktu: d[i][3], status: String(d[i][4]).trim(), proses: d[i][5], idx: i });
  }
  return out;
}

function urutWaktu_(a, b) { return (new Date(a.waktu) - new Date(b.waktu)) || (a.idx - b.idx); }

function infoLotTongkol_() {
  var d = sh_("Inbound Tongkol").getDataRange().getValues(), m = {};
  for (var i = 1; i < d.length; i++)
    if (d[i][0]) m[String(d[i][0]).trim()] = { asal: d[i][2], ka: Number(d[i][4]) || 0, tgl: d[i][1] };
  return m;
}

function fmtWaktu_(d) {
  return Utilities.formatDate(new Date(d), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "dd/MM HH:mm");
}

// Bagi berat lot ke tempat pilihan mengikuti sisa kapasitas dryer (sisa -> Lantai). Menulis ke sheet Penempatan.
function tempatkanLot_(idLot, berat, pilihan) {
  var cfg = dryerCfg_();
  var terisi = {}, pipilDi = (typeof bdpTerisi_ === "function") ? bdpTerisi_() : {};
  bacaPenempatan_().forEach(function (s) { if (s.status === "Di Tempat") terisi[s.tempat] = (terisi[s.tempat] || 0) + s.kg; });
  Object.keys(pipilDi).forEach(function (t) { terisi[t] = cfg.kapasitas; });       // dryer berisi pipil dianggap penuh untuk tongkol
  var daftar = pilihan.length ? pilihan : ["Lantai"];
  var sisa = berat, hasil = [], peringatan = [];
  daftar.forEach(function (t) {
    if (t === "Lantai" || sisa <= 0.001) return;
    var ambil = Math.min(Math.max(0, cfg.kapasitas - (terisi[t] || 0)), sisa);
    if (ambil > 0.001) { hasil.push({ tempat: t, kg: ambil }); sisa -= ambil; }
    else peringatan.push(t + (pipilDi[t] ? " sedang berisi pipil (bed dryer)." : " sudah penuh."));
  });
  if (sisa > 0.001) {
    hasil.push({ tempat: "Lantai", kg: sisa });
    if (daftar.indexOf("Lantai") < 0) peringatan.push("Sisa " + fmt_(sisa, 0) + " kg ditaruh di Lantai karena dryer pilihan tidak cukup.");
  }
  var sp = sh_("Penempatan"), now = new Date();
  var awalP = sp.getLastRow() + 1;
  hasil.forEach(function (h) { sp.appendRow([idLot, h.tempat, h.kg, now, "Di Tempat", "", "Masuk"]); });
  terapkanRumus_("Penempatan", awalP, sp.getLastRow());
  return { hasil: hasil, peringatan: peringatan };
}

function tempatkanDariForm_(idLot, berat, teksPilihan) {
  if (!sh_("Penempatan")) return { teks: "" };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);                       // dua lot yang masuk bersamaan jangan berebut sisa kapasitas
  try {
    var pilihan = daftarTempat_(teksPilihan), tanpaPilihan = !pilihan.length;
    var r = tempatkanLot_(idLot, berat, pilihan);
    var teks = "📍 Penempatan: " + r.hasil.map(function (h) { return h.tempat + " " + fmt_(h.kg, 0) + " kg"; }).join(" | ") + "\n";
    if (tanpaPilihan) teks += "⚠️ Tempat belum dipilih, dianggap di Lantai.\n";
    r.peringatan.forEach(function (w) { teks += "⚠️ " + w + "\n"; });
    return { teks: teks };
  } finally { lock.releaseLock(); }
}

// Keadaan tiap dryer + lantai (dihitung dari Penempatan)
function statusTempat_() {
  var cfg = dryerCfg_(), now = new Date().getTime();
  var segs = bacaPenempatan_().filter(function (s) { return s.status === "Di Tempat"; });
  var info = infoLotTongkol_();
  return namaTempat_().map(function (t) {
    var kg = 0, kaW = 0, lots = {}, terakhir = 0;
    segs.filter(function (s) { return s.tempat === t; }).forEach(function (s) {
      kg += s.kg; kaW += s.kg * (info[s.lot] ? info[s.lot].ka : 0);
      lots[s.lot] = (lots[s.lot] || 0) + s.kg;
      var w = new Date(s.waktu).getTime();
      if (!isNaN(w) && w > terakhir) terakhir = w;
    });
    var dryer = (t !== "Lantai");
    var jam = (dryer && terakhir) ? (now - terakhir) / 3600000 : null;
    var kaMasuk = kg ? kaW / kg : 0;
    var turun = (!dryer || jam === null) ? 0 : cfg.turunKa * Math.min(1, jam / cfg.jam);
    var frak = (!dryer || jam === null) ? 0 : Math.min(1, jam / cfg.jam);
    var beratSetelah = !kg ? 0 : (cfg.susutBerat > 0 ? kg * (1 - cfg.susutBerat / 100 * frak)
                                                    : kg * (100 - kaMasuk) / (100 - Math.max(0, kaMasuk - turun)));
    return {
      tempat: t, kg: kg, beratSetelah: beratSetelah, lots: lots, kaMasuk: kaMasuk, kaEst: kg ? Math.max(0, kaMasuk - turun) : 0,
      kaAkhir: !kg ? 0 : (dryer ? Math.max(0, kaMasuk - cfg.turunKa) : kaMasuk),          // KA setelah pengeringan PENUH
      beratAkhir: !kg ? 0 : (!dryer ? kg : (cfg.susutBerat > 0 ? kg * (1 - cfg.susutBerat / 100)
                              : kg * (100 - kaMasuk) / (100 - Math.max(0, kaMasuk - cfg.turunKa)))),
      kapasitas: dryer ? cfg.kapasitas : null, bebas: dryer ? Math.max(0, cfg.kapasitas - kg) : null,
      terakhir: terakhir ? new Date(terakhir) : null,
      selesai: (dryer && terakhir) ? new Date(terakhir + cfg.jam * 3600000) : null,
      jam: jam, siap: !!(dryer && kg > 0 && jam !== null && jam >= cfg.jam)
    };
  });
}

function teksStatusTempat_() {
  var cfg = dryerCfg_();
  var baris = statusTempat_().map(function (x) {
    var lotTeks = Object.keys(x.lots).map(function (l) { return l + " " + fmt_(x.lots[l], 0); }).join(", ");
    if (x.tempat === "Lantai") return "🟫 *Lantai*: " + fmt_(x.kg, 0) + " kg" + (lotTeks ? "\n   " + lotTeks : "");
    if (!x.kg) return "⬜ *" + x.tempat + "*: kosong (kapasitas " + fmt_(cfg.kapasitas, 0) + " kg)";
    var status = x.siap ? "✅ siap (" + fmt_(x.jam) + " jam)"
                        : "⏳ " + fmt_(Math.max(0, cfg.jam - x.jam)) + " jam lagi (selesai " + fmtWaktu_(x.selesai) + ")";
    return "🔥 *" + x.tempat + "*: " + fmt_(x.kg, 0) + "/" + fmt_(cfg.kapasitas, 0) + " kg\n   " + lotTeks +
           "\n   KA " + fmt_(x.kaMasuk) + "% → ~" + fmt_(x.kaAkhir) + "% | ±" + fmt_(x.beratAkhir, 0) + " kg setelah kering | " + status;
  });
  return "🔥 *STATUS DRYER & LANTAI*\n━━━━━━━━━━━━━━━━\n" + baris.join("\n") +
         "\n━━━━━━━━━━━━━━━━\n_Tonase = estimasi dari pencatatan dan kapasitas dryer._";
}

// Pindahkan tongkol antar tempat (FIFO per tempat asal). Hitungan jam pengeringan tempat tujuan dimulai ulang.
function pindahTongkol_(asalTeks, tujuanTeks, kgPinta, pengirim) {
  var asal = normTempat_(asalTeks), tujuan = normTempat_(tujuanTeks), cfg = dryerCfg_(), valid = namaTempat_();
  if (valid.indexOf(asal) < 0 || valid.indexOf(tujuan) < 0) return "❌ Tempat tidak dikenal. Pilihan: " + valid.join(", ") + ".";
  if (asal === tujuan) return "❌ Asal dan tujuan sama.";
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var spn = sh_("Penempatan");
    if (!spn) return '❌ Sheet "Penempatan" belum ada. Jalankan migrasiDryer.';
    var segs = bacaPenempatan_().filter(function (s) { return s.status === "Di Tempat"; });
    var dariAsal = segs.filter(function (s) { return s.tempat === asal; }).sort(urutWaktu_);
    var tersedia = 0; dariAsal.forEach(function (s) { tersedia += s.kg; });
    if (tersedia <= 0.001) return "❌ " + asal + " kosong.";
    if (tujuan !== "Lantai" && typeof bdpTerisi_ === "function" && bdpTerisi_()[tujuan]) return "❌ " + tujuan + " sedang berisi pipil (bed dryer).";
    var terisiTujuan = 0; segs.forEach(function (s) { if (s.tempat === tujuan) terisiTujuan += s.kg; });
    var bebas = (tujuan === "Lantai") ? Infinity : Math.max(0, cfg.kapasitas - terisiTujuan);
    if (kgPinta !== null && kgPinta > tersedia + 0.001) return "❌ " + asal + " hanya berisi " + fmt_(tersedia, 0) + " kg.";
    var mau = (kgPinta !== null) ? kgPinta : tersedia;
    var kg = Math.min(mau, bebas);
    if (kg <= 0.001) return "❌ " + tujuan + " sudah penuh.";

    var now = new Date(), butuh = kg, rincian = {};
    var cat = "Pindah dari " + asal + " (" + pengirim + ")";
    dariAsal.forEach(function (s) {
      if (butuh <= 0.001) return;
      var amb = Math.min(s.kg, butuh);
      if (amb >= s.kg - 0.001) {
        spn.getRange(s.row, 2, 1, 3).setValues([[tujuan, s.kg, now]]);
        spn.getRange(s.row, 7).setValue(cat);
      } else {
        spn.getRange(s.row, 3).setValue(s.kg - amb);
        spn.appendRow([s.lot, tujuan, amb, now, "Di Tempat", "", cat]);
        terapkanRumus_("Penempatan", spn.getLastRow(), spn.getLastRow());
      }
      rincian[s.lot] = (rincian[s.lot] || 0) + amb;
      butuh -= amb;
    });
    SpreadsheetApp.flush();
    return "🔁 *PINDAH TONGKOL*\n━━━━━━━━━━━━━━━━\n" + asal + " → *" + tujuan + "*: *" + fmt_(kg, 0) + " kg*\n" +
      Object.keys(rincian).map(function (l) { return "• " + l + ": " + fmt_(rincian[l], 0) + " kg"; }).join("\n") + "\n" +
      (kg < mau - 0.001 ? "⚠️ Hanya " + fmt_(kg, 0) + " kg yang muat di " + tujuan + " (kapasitas " + fmt_(cfg.kapasitas, 0) + " kg).\n" : "") +
      (tujuan !== "Lantai" ? "⏱️ Hitungan " + cfg.jam + " jam " + tujuan + " dimulai ulang dari sekarang.\n" : "") +
      "━━━━━━━━━━━━━━━━";
  } finally { lock.releaseLock(); }
}

// ---------- FORM 1: TIMBANG TONGKOL MASUK (per lahan / per kiriman) ----------
// Inbound Tongkol: A ID | B Tanggal | C Asal (Lahan) | D Berat Timbang | E KA | F Biji Rusak %
//                  G Refraksi KA % | H Refraksi Rusak % | I Berat Bayar
function onTimbangMasuk(e) {
  var s = sh_("Inbound Tongkol");
  var jenisDO = jenisDO_(fv_(e, "Jenis DO"));
  var petani = fv_(e, "Petani / Lahan");                          // asal jagung (untuk DO PMT: petani atau lahan yang dikumpulkan)
  var id = genId_(s, awalanLot_(jenisDO));
  var berat = fv_(e, "Berat timbang (kg)") !== ""
    ? num_(fv_(e, "Berat timbang (kg)"))
    : num_(fv_(e, "Bruto (kg)")) - num_(fv_(e, "Tara (kg)"));      // kompatibel dengan form lama
  var ka = num_(fv_(e, "KA (%)"));
  var rusak = num_(fv_(e, "Biji rusak (%)"));                       // form lama: kosong -> 0
  var refKa = hitungRefraksi_(ka), refRs = hitungRefraksiRusak_(rusak);
  var r = s.getLastRow() + 1;

  s.getRange(r, 1, 1, 6).setValues([[id, tgl_(fv_(e, "Tanggal")), fv_(e, "Asal"), berat, ka, rusak]]);
  var reg = catatKirimDO_(jenisDO, fv_(e, "Asal"), tgl_(fv_(e, "Tanggal")), berat);
  if (s.getMaxColumns() < 16) s.insertColumnsAfter(s.getMaxColumns(), 16 - s.getMaxColumns());
  s.getRange(r, 14).setValue(petani);
  s.getRange(r, 10).setValue(jenisDO ? DO_JENIS[jenisDO].nama : "");
  terapkanRumus_("Inbound Tongkol", r, r);           // refraksi, bayar, ID DO, harga, nilai = rumus
  SpreadsheetApp.flush();
  var tp = tempatkanDariForm_(id, berat, fv_(e, "Ditaruh di"));

  var refTot = Math.min(100, refKa.persen + refRs.persen);
  var bayar = hitungBayar_(berat, refTot), potong = berat - bayar;
  var hb = cariHarga_(daftarHargaBeli_(), tgl_(fv_(e, "Tanggal")));          // satu harga beli untuk semua DO
  var nilai = hb ? Math.round(bayar * hb.harga) : "";
  var hargaTeks = hb ? "💵 Harga beli Rp " + rb_(hb.harga) + "/kg → *Rp " + rb_(nilai) + "*\n"
                     : "ℹ️ Harga beli belum diatur untuk tanggal ini (catat: !harga tongkol 4400)\n";
  var batasRs = Number(setting_("BATAS_RUSAK", 5));
  var pesan = "⚖️ *TONGKOL MASUK*\n━━━━━━━━━━━━━━━━\n" +
    "🆔 Lot: *" + id + "*\n📍 Asal: " + fv_(e, "Asal") + (jenisDO ? " (" + DO_JENIS[jenisDO].nama + ")" : "") + "\n" +
    (petani ? "🌾 Petani/Lahan: " + petani + "\n" : "") +
    "📦 Berat timbang (stok fisik): *" + fmt_(berat, 0) + " kg* (" + fmt_(berat / 1000, 2) + " ton)\n" +
    "💧 KA: *" + fmt_(ka) + "%*" + (refKa.persen > 0 ? " → refraksi " + fmt_(refKa.persen, 2) + "%" : "") + "\n" +
    "🌽 Biji rusak: *" + fmt_(rusak) + "%* (batas " + fmt_(batasRs, 0) + "%)" +
      (refRs.persen > 0 ? " → refraksi " + fmt_(refRs.persen, 2) + "%" : "") + "\n" +
    "✂️ Total refraksi: *" + fmt_(refTot, 2) + "%*" + (potong > 0 ? " (-" + fmt_(potong, 0) + " kg)" : "") + "\n" +
    "💰 *Dasar bayar: " + fmt_(bayar, 0) + " kg*\n" + hargaTeks + reg.teks + tp.teks + "━━━━━━━━━━━━━━━━";
  if (!refKa.ok) pesan += "\n⚠️ KA di atas batas tapi METODE_REFRAKSI belum diisi di Settings.";
  if (!refRs.ok) pesan += "\n⚠️ Biji rusak di atas batas tapi FAKTOR_RUSAK belum diisi di Settings.";
  if (!refKa.ok || !refRs.ok) pesan += " Dasar bayar sementara belum memuat potongan itu.";
  if (jenisDO === "pmt" && !petani) pesan += "\n⚠️ Petani/Lahan belum diisi, lot ini dikelompokkan sebagai \"(tanpa petani)\" di Rekap DO PMT.";
  var max = Number(setting_("KA_MAX_TONGKOL", 0));
  if (max && ka > max) pesan += "\n⚠️ *KA di atas batas (" + max + "%)*";
  wa_(pesan);
}

// ---------- FORM 2: PROSES (tongkol diambil dari dryer / lantai -> satu lot pipil) ----------
// Sebelum pipil TIDAK ada penimbangan: berat tongkol = estimasi dari pencatatan dryer. Hanya pipil yang ditimbang.
function onProses(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);                       // cegah dua proses berjalan bersamaan
  try { prosesInti_(e); } finally { lock.releaseLock(); }
}

function prosesFifoLama_(e) {
  var sp = sh_("Proses"), sd = sh_("Proses Detail"), sl = sh_("Lot Pipil"), si = sh_("Inbound Tongkol");
  SpreadsheetApp.flush();

  var tgl = tgl_(fv_(e, "Tanggal"));
  var total = num_(fv_(e, "Tongkol diproses (kg)"));
  var kaInput = fv_(e, "KA tongkol (%)");
  var kaP = num_(fv_(e, "KA pipil (%)")), pipil = num_(fv_(e, "Pipil hasil (kg)")), bonggol = num_(fv_(e, "Bonggol (kg)"));
  if (total <= 0) return wa_("❌ Proses ditolak: berat tongkol harus lebih dari 0.");

  // Antrian FIFO dari lot yang masih punya sisa
  var antrian = [], pool = 0;
  daftarSisaTongkol_().forEach(function (x) {
    if (x.sisa <= 0.001) return;
    pool += x.sisa;
    antrian.push({ lot: x.lot, t: new Date(x.tgl).getTime() || 0, sisa: x.sisa, ka: x.ka, idx: x.idx });
  });
  if (total > pool + 0.001)
    return wa_("❌ *Proses ditolak*\nStok tongkol hanya " + fmt_(pool, 0) + " kg, diminta " + fmt_(total, 0) + " kg.");
  antrian.sort(function (a, b) { return (a.t - b.t) || (a.idx - b.idx); });

  var butuh = total, alok = [];
  for (var k = 0; k < antrian.length && butuh > 0.0001; k++) {
    var ambil = Math.min(antrian[k].sisa, butuh);
    alok.push({ lot: antrian[k].lot, kg: ambil, ka: antrian[k].ka });
    butuh -= ambil;
  }
  var kaEst = kaCampuran(alok);
  var kaTk = (kaInput !== "") ? num_(kaInput) : kaEst;
  var daftarLot = alok.map(function (x) { return x.lot; }).join(", ");

  var idPr = genId_(sp, "PR");
  var r = sp.getLastRow() + 1;
  sp.getRange(r, 1, 1, 8).setValues([[idPr, tgl, daftarLot, total, kaTk, kaP, pipil, bonggol]]);
  terapkanRumus_("Proses", r, r);                    // lot, tongkol, susut, rendemen = rumus
  var awalD = sd.getLastRow() + 1;
  alok.forEach(function (x) { sd.appendRow([idPr, x.lot, x.kg, x.ka, "Estimasi FIFO"]); });
  terapkanRumus_("Proses Detail", awalD, sd.getLastRow());
  terapkanRumus_("Proses", r, r);                    // pasang lagi: daftar lot dan tongkol bergantung pada baris Proses Detail

  var rl = sl.getLastRow() + 1;
  sl.getRange(rl, 1).setValue(idPr);
  terapkanRumus_("Lot Pipil", rl, rl);               // tanggal, asal, hasil, KA, terkirim, sisa = rumus
  SpreadsheetApp.flush();

  var rend = pipil / total * 100, susut = total - pipil - bonggol;
  var pesan = "🏭 *PROSES SELESAI*\n━━━━━━━━━━━━━━━━\n" +
    "🆔 Lot pipil: *" + idPr + "*\n" +
    "🌽 Tongkol (campuran): *" + fmt_(total, 0) + " kg*\n" +
    "💧 KA tongkol: *" + fmt_(kaTk) + "%* " + (kaInput !== "" ? "(diukur)" : "(estimasi FIFO)") + "\n" +
    "🌾 Pipil: *" + fmt_(pipil, 0) + " kg* | KA pipil: *" + fmt_(kaP) + "%*\n" +
    "🪵 Bonggol: " + fmt_(bonggol, 0) + " kg | Susut: " + fmt_(susut, 0) + " kg\n" +
    "📈 Rendemen: *" + fmt_(rend) + "%*\n━━━━━━━━━━━━━━━━\n" +
    "ℹ️ Asal tongkol (estimasi FIFO):\n" +
    alok.map(function (x) { return "• " + x.lot + ": " + fmt_(x.kg, 0) + " kg"; }).join("\n") +
    "\n━━━━━━━━━━━━━━━━\nSisa stok tongkol: *" + fmt_(pool - total, 0) + " kg*";
  if (susut < 0) pesan += "\n⚠️ *Pipil + bonggol melebihi tongkol, cek input*";
  var rMin = Number(setting_("RENDEMEN_MIN", 0)), rMax = Number(setting_("RENDEMEN_MAX", 0));
  if ((rMin && rend < rMin) || (rMax && rend > rMax)) pesan += "\n⚠️ *Rendemen di luar rentang normal*";
  var kaMax = Number(setting_("KA_MAX_PIPIL", 0));
  if (kaMax && kaP > kaMax) pesan += "\n⚠️ *KA pipil di atas batas (" + kaMax + "%)*";
  wa_(pesan);
}

function prosesInti_(e) {
  // Form versi lama (tanpa "Diambil dari") masih memakai alur FIFO lama
  if (fv_(e, "Diambil dari") === "" && fv_(e, "Tongkol diproses (kg)") !== "") return prosesFifoLama_(e);

  var sp = sh_("Proses"), sd = sh_("Proses Detail"), sl = sh_("Lot Pipil"), spn = sh_("Penempatan");
  if (!spn) return wa_('❌ Sheet "Penempatan" belum ada. Jalankan migrasiDryer.');
  SpreadsheetApp.flush();

  var cfg = dryerCfg_(), now = new Date();
  var tgl = tgl_(fv_(e, "Tanggal"));
  var pilihan = daftarTempat_(fv_(e, "Diambil dari"));
  var kgLantaiStr = fv_(e, "Kg dari Lantai");
  var kaInput = fv_(e, "KA tongkol (%)");
  var kaP = num_(fv_(e, "KA pipil (%)")), pipil = num_(fv_(e, "Pipil hasil (kg)")), bonggol = num_(fv_(e, "Bonggol (kg)"));
  if (!pilihan.length) return wa_("❌ Proses ditolak: pilih tempat tongkol diambil (Dryer / Lantai).");
  if (pipil <= 0) return wa_("❌ Proses ditolak: berat pipil hasil harus lebih dari 0.");

  var segs = bacaPenempatan_().filter(function (s) { return s.status === "Di Tempat"; });
  var terakhir = {};
  segs.forEach(function (s) {
    var t = new Date(s.waktu).getTime();
    if (!isNaN(t) && (!terakhir[s.tempat] || t > terakhir[s.tempat])) terakhir[s.tempat] = t;
  });

  // Tentukan yang diambil: seluruh isi dryer terpilih; Lantai semua atau sejumlah kg (FIFO)
  var diambil = [], galat = [], kosong = [];
  pilihan.forEach(function (t) {
    var daftar = segs.filter(function (s) { return s.tempat === t; }).sort(urutWaktu_);
    var tersedia = 0; daftar.forEach(function (s) { tersedia += s.kg; });
    if (tersedia <= 0.001) { kosong.push(t); return; }
    if (t === "Lantai" && kgLantaiStr !== "") {
      var minta = num_(kgLantaiStr);
      if (minta > tersedia + 0.001) { galat.push("Lantai hanya berisi " + fmt_(tersedia, 0) + " kg, diminta " + fmt_(minta, 0) + " kg."); return; }
      var butuh = minta;
      daftar.forEach(function (s) {
        if (butuh <= 0.001) return;
        var amb = Math.min(s.kg, butuh);
        diambil.push({ seg: s, kg: amb });
        butuh -= amb;
      });
    } else {
      daftar.forEach(function (s) { diambil.push({ seg: s, kg: s.kg }); });
    }
  });
  if (galat.length) return wa_("❌ *Proses ditolak*\n• " + galat.join("\n• "));
  if (!diambil.length) return wa_("❌ *Proses ditolak*\nTidak ada tongkol di " + pilihan.join(", ") + ".");

  // Estimasi KA & berat setelah pengeringan (dryer: KA turun turunKa poin dalam jam penuh, proporsional bila belum selesai)
  var info = infoLotTongkol_(), jam = {};
  pilihan.forEach(function (t) { if (t !== "Lantai") jam[t] = terakhir[t] ? (now.getTime() - terakhir[t]) / 3600000 : null; });
  var total = 0, kaMasukW = 0, keringW = 0, kaSetelahW = 0, perLot = {}, urutLot = [];
  diambil.forEach(function (x) {
    var s = x.seg, ka = info[s.lot] ? info[s.lot].ka : 0;
    var j = (s.tempat === "Lantai") ? 0 : (jam[s.tempat] || 0);
    var turun = (s.tempat === "Lantai") ? 0 : cfg.turunKa * Math.min(1, j / cfg.jam);
    var kaS = Math.max(0, ka - turun);
    var frak = (s.tempat === "Lantai") ? 0 : Math.min(1, j / cfg.jam);
    var kering = (cfg.susutBerat > 0) ? x.kg * (1 - cfg.susutBerat / 100 * frak)
                                      : x.kg * (100 - ka) / (100 - kaS);
    total += x.kg; kaMasukW += x.kg * ka; keringW += kering; kaSetelahW += kering * kaS;
    if (!perLot[s.lot]) { perLot[s.lot] = { kg: 0, ka: ka, rincian: {} }; urutLot.push(s.lot); }
    perLot[s.lot].kg += x.kg;
    perLot[s.lot].rincian[s.tempat] = (perLot[s.lot].rincian[s.tempat] || 0) + x.kg;
  });
  var kaMasuk = kaMasukW / total;
  var kaEst = keringW ? kaSetelahW / keringW : kaMasuk;
  var kaTk = (kaInput !== "") ? num_(kaInput) : kaEst;
  var kering = (kaInput !== "") ? total * (100 - kaMasuk) / (100 - kaTk) : keringW;

  var peringatan = [];
  kosong.forEach(function (t) { peringatan.push(t + " kosong, dilewati."); });
  pilihan.forEach(function (t) {
    if (t !== "Lantai" && jam[t] !== null && jam[t] !== undefined && jam[t] < cfg.jam && kosong.indexOf(t) < 0)
      peringatan.push(t + " baru " + fmt_(jam[t]) + " jam sejak lot terakhir masuk (butuh " + cfg.jam + " jam). KA dan berat setelah dryer dihitung proporsional.");
  });

  // Tulis: Proses, Proses Detail, Penempatan, Lot Pipil
  if (sp.getMaxColumns() < 12) sp.insertColumnsAfter(sp.getMaxColumns(), 12 - sp.getMaxColumns());
  var idPr = genId_(sp, "PR");
  var r = sp.getLastRow() + 1, daftarLot = urutLot.join(", ");
  sp.getRange(r, 1, 1, 8).setValues([[idPr, tgl, daftarLot, total, kaTk, kaP, pipil, bonggol]]);
  terapkanRumus_("Proses", r, r);                    // lot, tongkol, susut, rendemen = rumus
  sp.getRange(r, 11, 1, 2).setValues([[pilihan.join(" + "), kering]]);

  var awalD = sd.getLastRow() + 1;
  urutLot.forEach(function (lot) {
    var pl = perLot[lot];
    var cat = Object.keys(pl.rincian).map(function (t) { return t + ": " + fmt_(pl.rincian[t], 0); }).join("; ");
    sd.appendRow([idPr, lot, pl.kg, pl.ka, cat]);
  });
  terapkanRumus_("Proses Detail", awalD, sd.getLastRow());
  terapkanRumus_("Proses", r, r);                    // pasang lagi: daftar lot dan tongkol bergantung pada baris Proses Detail

  diambil.forEach(function (x) {
    var s = x.seg;
    if (x.kg >= s.kg - 0.001) {
      spn.getRange(s.row, 5, 1, 2).setValues([["Diambil", idPr]]);
    } else {
      spn.getRange(s.row, 3).setValue(s.kg - x.kg);
      spn.appendRow([s.lot, s.tempat, x.kg, s.waktu, "Diambil", idPr, "Sebagian dari " + s.tempat]);
      terapkanRumus_("Penempatan", spn.getLastRow(), spn.getLastRow());
    }
  });

  var rl = sl.getLastRow() + 1;
  sl.getRange(rl, 1).setValue(idPr);
  terapkanRumus_("Lot Pipil", rl, rl);               // tanggal, asal, hasil, KA, terkirim, sisa = rumus
  SpreadsheetApp.flush();

  var sisaStok = 0;
  daftarSisaTongkol_().forEach(function (x) { if (x.sisa > 0) sisaStok += x.sisa; });
  var rend = total ? pipil / total * 100 : 0, rendKering = kering ? pipil / kering * 100 : 0, susut = total - pipil - bonggol;
  var pesan = "🏭 *PROSES SELESAI*\n━━━━━━━━━━━━━━━━\n" +
    "🆔 Lot pipil: *" + idPr + "*\n📍 Diambil dari: *" + pilihan.join(" + ") + "*\n" +
    "🌽 Tongkol (estimasi dari pencatatan, tidak ditimbang): *" + fmt_(total, 0) + " kg*\n" +
    "💧 KA tongkol: " + fmt_(kaMasuk) + "% → *" + fmt_(kaTk) + "%* " + (kaInput !== "" ? "(diukur)" : "(estimasi dryer)") + "\n" +
    "⚖️ Tongkol setelah dryer (est.): " + fmt_(kering, 0) + " kg" + (kaInput === "" && cfg.susutBerat > 0 ? " (susut dryer " + fmt_(cfg.susutBerat) + "%)" : "") + "\n" +
    "🌾 Pipil (ditimbang): *" + fmt_(pipil, 0) + " kg* | KA pipil: *" + fmt_(kaP) + "%*\n" +
    "🪵 Bonggol: " + fmt_(bonggol, 0) + " kg | Susut: " + fmt_(susut, 0) + " kg\n" +
    "📈 Rendemen: *" + fmt_(rend) + "%* (terhadap tongkol masuk) | " + fmt_(rendKering) + "% (terhadap setelah dryer)\n━━━━━━━━━━━━━━━━\n" +
    "ℹ️ Asal lot (estimasi):\n" +
    urutLot.map(function (lot) {
      var pl = perLot[lot];
      return "• " + lot + ": " + fmt_(pl.kg, 0) + " kg (" +
        Object.keys(pl.rincian).map(function (t) { return t + " " + fmt_(pl.rincian[t], 0); }).join(", ") + ")";
    }).join("\n") +
    "\n━━━━━━━━━━━━━━━━\nSisa stok tongkol: *" + fmt_(sisaStok, 0) + " kg*";
  peringatan.forEach(function (w) { pesan += "\n⚠️ " + w; });
  if (susut < 0) pesan += "\n⚠️ *Pipil + bonggol melebihi estimasi tongkol, cek pencatatan dryer*";
  var rMin = Number(setting_("RENDEMEN_MIN", 0)), rMax = Number(setting_("RENDEMEN_MAX", 0));
  if ((rMin && rend < rMin) || (rMax && rend > rMax)) pesan += "\n⚠️ *Rendemen di luar rentang normal*";
  var kaMax = Number(setting_("KA_MAX_PIPIL", 0));
  if (kaMax && kaP > kaMax) pesan += "\n⚠️ *KA pipil di atas batas (" + kaMax + "%)*";
  wa_(pesan);
}

// ---------- FORM 3: KIRIM (satu truk; pipil tercampur -> lot dialokasikan FIFO sebagai estimasi) ----------
function onKirim(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);                       // cegah dua DO mengambil stok yang sama
  try { kirimInti_(e); } finally { lock.releaseLock(); }
}

function kirimInti_(e) {
  var sdo = sh_("Outbound DO"), sdt = sh_("Outbound Detail");
  SpreadsheetApp.flush();

  var tgl = tgl_(fv_(e, "Tanggal")), customer = fv_(e, "Customer");
  var total = num_(fv_(e, "Netto timbang truk (kg)"));
  var kaInput = fv_(e, "KA pipil (%)");
  if (total <= 0) return wa_("❌ DO ditolak: berat timbang truk harus lebih dari 0.");

  var poolAwal = 0;
  daftarSisaPipil_().forEach(function (x) { if (x.sisa > 0) poolAwal += x.sisa; });
  var res = sarankanLotFIFO(total);
  if (res.kurang > 0.001)
    return wa_("❌ *DO ditolak*\nStok pipil hanya " + fmt_(poolAwal, 0) + " kg, diminta " + fmt_(total, 0) + " kg.");

  var alok = res.alokasi;
  var kaEst = kaCampuran(alok);
  var kaKirim = (kaInput !== "") ? num_(kaInput) : kaEst;

  var idDo = genId_(sdo, "DO");
  var awalDO = sdo.getLastRow() + 1, awalDT = sdt.getLastRow() + 1;
  sdo.appendRow([idDo, tgl, customer, fv_(e, "No DO"), fv_(e, "No Polisi"), total, kaKirim, "Diajukan", 0, 0]);
  alok.forEach(function (x) { sdt.appendRow([idDo, x.lot, x.kg, x.ka, "Diajukan", "Estimasi FIFO"]); });
  terapkanRumus_("Outbound DO", awalDO, awalDO);
  terapkanRumus_("Outbound Detail", awalDT, sdt.getLastRow());      // KA lot dan status mengikuti sheet lain
  SpreadsheetApp.flush();

  var pesan = "🚛 *PENGAJUAN PENGIRIMAN*\n━━━━━━━━━━━━━━━━\n" +
    "🆔 DO: *" + idDo + "*\n🏢 " + customer + " | " + fv_(e, "No Polisi") + "\n📄 No DO: " + fv_(e, "No DO") + "\n" +
    "⚖️ Netto timbang truk: *" + fmt_(total, 0) + " kg* (" + fmt_(total / 1000, 2) + " ton)\n" +
    "💧 KA kirim: *" + fmt_(kaKirim) + "%* " + (kaInput !== "" ? "(diukur)" : "(estimasi FIFO)") + "\n━━━━━━━━━━━━━━━━\n" +
    "ℹ️ Asal pipil (estimasi FIFO):\n" +
    alok.map(function (x) { return "• " + x.lot + ": " + fmt_(x.kg, 0) + " kg"; }).join("\n") +
    "\n━━━━━━━━━━━━━━━━\nSisa stok pipil: *" + fmt_(poolAwal - total, 0) + " kg*\n";
  var kaMax = Number(setting_("KA_MAX_KIRIM", 0));
  if (kaMax && kaKirim > kaMax) pesan += "⚠️ *KA kirim di atas batas customer (" + kaMax + "%)*\n";
  pesan += "\nAdmin: `!acc " + idDo + "` untuk menyetujui.";
  wa_(pesan);
}

// ---------- doPost (perintah WA gudang jagung) ----------
// Panggil dari doPost lama: var hasil = handlePerintahJagung_(pesanMasuk, pengirim); if (hasil) return hasil;
function handlePerintahJagung_(pesan, pengirim) {
  var isAdmin = ADMIN_LIST.indexOf(pengirim) > -1;
  var m;

  // !do -> ringkasan DO terdaftar
  if (pesan === "!do") {
    var ringkas = ["tetap", "pmt", "umum"].map(function (j) {
      var l = bacaDO_(j), aktif = l.filter(function (x) { return x.status.toLowerCase() !== "nonaktif"; }).length;
      return "• " + DO_JENIS[j].nama + ": " + aktif + " aktif" + (l.length !== aktif ? " (" + l.length + " terdaftar)" : "");
    });
    return json_("👤 *DO TERDAFTAR*\n━━━━━━━━━━━━━━━━\n" + ringkas.join("\n") + "\n━━━━━━━━━━━━━━━━\n_Daftar lewat form Registrasi DO (link di sheet Settings)._");
  }

  // !pmt -> total tiap DO PMT | !pmt [nama DO] -> rincian per petani/lahan | tambahkan periode: !pmt si a 01/11/2026-30/11/2026
  var pm = pesan.match(/^!pmt(?:\s+(.+?))?(?:\s+(\d{1,2}\/\d{1,2}\/\d{4})(?:\s*-\s*(\d{1,2}\/\d{1,2}\/\d{4}))?)?\s*$/);
  if (pm) {
    var dariP = null, sampaiP = null;
    if (pm[2]) { dariP = tgl_(pm[2]); sampaiP = pm[3] ? tgl_(pm[3]) : tgl_(pm[2]); sampaiP = new Date(sampaiP.getFullYear(), sampaiP.getMonth(), sampaiP.getDate(), 23, 59, 59); }
    return json_(teksPMT_(pm[1] || "", dariP, sampaiP));
  }

  // !nilai [dd/mm/yyyy[-dd/mm/yyyy]] (admin) -> nilai pembelian per DO, bawaan bulan berjalan
  var nm = pesan.match(/^!nilai(?:\s+(\d{1,2}\/\d{1,2}\/\d{4})(?:\s*-\s*(\d{1,2}\/\d{1,2}\/\d{4}))?)?\s*$/);
  if (nm) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    var sekarang = new Date(), dariN, sampaiN;
    if (nm[1]) { dariN = tgl_(nm[1]); sampaiN = nm[2] ? tgl_(nm[2]) : tgl_(nm[1]); }
    else { dariN = new Date(sekarang.getFullYear(), sekarang.getMonth(), 1); sampaiN = sekarang; }
    sampaiN = new Date(sampaiN.getFullYear(), sampaiN.getMonth(), sampaiN.getDate(), 23, 59, 59);
    return json_(teksNilaiPerDO_(dariN, sampaiN));
  }

  // !harga -> harga pembelian terakhir | !harga [harga] atau !harga [bentuk] [harga] [keterangan] (admin) -> catat dan kabarkan
  //   contoh: !harga 4400  |  !harga tongkol 4400  |  !harga tongkol pmt 4300 harga khusus PMT
  if (pesan === "!harga") return json_("💰 *HARGA PEMBELIAN PABRIK TERAKHIR*\n━━━━━━━━━━━━━━━━\n" + teksDaftarHarga_(hargaTerakhir_()));
  var hm = pesan.match(/^!harga\s+(\d+(?:[.,]\d+)?)(?:\s+(.*))?$/);
  var hl = hm ? null : pesan.match(/^!harga\s+([a-z][a-z .&-]*?)\s+(\d+(?:[.,]\d+)?)(?:\s+(.*))?$/);
  if (hm || hl) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    var shH = sh_("Harga Pabrik");
    if (!shH) return json_('❌ Sheet "Harga Pabrik" belum ada. Jalankan migrasiDO.');
    var untukH = hm ? String(setting_("HARGA_LABEL_PEMBELIAN", "Tongkol")) : judulKata_(hl[1].trim());
    var hargaBaru = num_(hm ? hm[1] : hl[2]), ketH = (hm ? hm[2] : hl[3]) || "";
    if (hargaBaru < 100) return json_("❌ Harga terbaca Rp " + fmt_(hargaBaru, 1) + "/kg, terlalu kecil. Tulis tanpa titik ribuan, contoh: !harga tongkol 4400");
    var mKa = ketH.match(/\bka\s*(?:maks\.?)?\s*(\d+(?:[.,]\d+)?)/);
    var mJam = ketH.match(/\bjam\s*(\d{1,2})[.:,](\d{1,2})/);
    var mMulai = ketH.match(/\bmulai\s*(\d{1,2}\/\d{1,2}\/\d{4})/);
    var kaH = mKa ? num_(mKa[1]) : "", jamH = mJam ? fmtJam_(mJam[1] + "." + mJam[2], "") : "";
    [mKa, mJam, mMulai].forEach(function (m) { if (m) ketH = ketH.replace(m[0], ""); });
    ketH = ketH.replace(/\s{2,}/g, " ").trim();
    var tglBerlaku = mMulai ? tgl_(mMulai[1]) : new Date();
    var barisH = shH.getLastRow() + 1;
    shH.appendRow([tglBerlaku, untukH, hargaBaru, ketH, pengirim, "", "", kaH, ""]);
    if (jamH) shH.getRange(barisH, 9).setNumberFormat("@").setValue(jamH);       // jam disimpan sebagai teks
    terapkanRumus_("Harga Pabrik", shH.getLastRow(), shH.getLastRow());
    var nH = kirimNotifHarga_();
    var rk = ringkasanKirimHarga_, tujuanTeks = [];
    if (nH && rk && rk.blokir && rk.blokir.length)
      return json_("⚠️ Harga *" + untukH + "* dicatat (Rp " + rb_(hargaBaru) + "/kg), tetapi pesan TIDAK dikirim ke DO karena templat memuat placeholder yang tidak dikenal: " +
        rk.blokir.join(" ") + ".\nPerbaiki HARGA_PESAN_BARU di Settings (menu Gudang Jagung > Cek templat pesan harga), lalu kirim ulang !harga.");
    if (nH && rk) {
      if (rk.grup) tujuanTeks.push("grup");
      if (rk.jenis.indexOf("tetap") > -1) tujuanTeks.push(rk.tetap + " DO Tetap");
      if (rk.jenis.indexOf("pmt") > -1) tujuanTeks.push(rk.pmt + " DO PMT");
    }
    return json_("✅ Harga pembelian *" + untukH + "* dicatat: Rp " + rb_(hargaBaru) + "/kg." + (mMulai ? " Berlaku mulai " + fmtTgl_(tglBerlaku) + "." : "") +
      (nH ? "\n📨 Dikabarkan ke: " + (tujuanTeks.join(", ") || "-") +
            (rk && rk.tanpaHP ? "\n⚠️ " + rk.tanpaHP + " DO aktif belum punya No HP valid, tidak menerima pesan." : "") : ""));
  }

  // !stok  -> total stok gudang
  if (pesan === "!stok") {
    var rt = ringkasTotal_();
    return json_("📊 *STOK GUDANG JAGUNG*\n━━━━━━━━━━━━━━━━\n" +
      "🌽 Tongkol: *" + fmt_(rt.tongkol, 0) + " kg* (" + fmt_(rt.tongkol / 1000, 2) + " ton) | KA " + fmt_(rt.kaTongkol) + "%\n" +
      "🌾 Pipil: *" + fmt_(rt.pipil, 0) + " kg* (" + fmt_(rt.pipil / 1000, 2) + " ton) | KA " + fmt_(rt.kaPipil) + "%\n" +
      vdAktifTeks_() + "━━━━━━━━━━━━━━━━\n_Detail: !cek tongkol / !cek pipil. Ringkasan lengkap di sheet Ringkasan Stok._");
  }

  // Vertical dryer (pipil): !vd | !vd masuk [kg] [KA awal opsional] | !vd selesai [kg hasil] [KA hasil opsional] | !vd batal (admin)
  if (pesan === "!vd" || pesan === "!vd status") {
    if (!sh_("Vertical Dryer")) return json_('❌ Sheet "Vertical Dryer" belum ada. Jalankan migrasiVerticalDryer.');
    return json_(teksVD_());
  }
  if ((m = pesan.match(/^!vd\s+masuk\s+(\d+(?:[.,]\d+)?)(?:\s+(\d+(?:[.,]\d+)?))?\s*$/))) {
    return json_(vdMasuk_(num_(m[1]), m[2] ? num_(m[2]) : null, pengirim));
  }
  if ((m = pesan.match(/^!vd\s+selesai\s+(\d+(?:[.,]\d+)?)(?:\s+(\d+(?:[.,]\d+)?))?\s*$/))) {
    return json_(vdSelesai_(num_(m[1]), m[2] ? num_(m[2]) : null, pengirim));
  }
  if (/^!vd\s+batal\s*$/.test(pesan)) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return json_(vdBatal_(pengirim));
  }

  // !bdp: pipil beli di bed dryer
  if (/^!bdp\s*$/.test(pesan)) return json_(sh_("Bed Dryer Pipil") ? teksBDP_() : '❌ Sheet "Bed Dryer Pipil" belum ada. Jalankan migrasiPipilan.');
  if ((m = pesan.match(/^!bdp\s+masuk\s+([a-z0-9]+)\s+(dryer\s*\d+)\s*$/i))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return json_(bdpMasuk_(m[1], m[2], pengirim));
  }
  if ((m = pesan.match(/^!bdp\s+selesai\s+(dryer\s*\d+|bd[a-z0-9]+)(?:\s+(\d+(?:[.,]\d+)?))?\s*$/i))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return json_(bdpSelesai_(m[1], m[2] ? num_(m[2]) : null, pengirim));
  }
  if ((m = pesan.match(/^!bdp\s+batal\s+(bd[a-z0-9]+)\s*$/i))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return json_(bdpBatal_(m[1], pengirim));
  }

  // !dryer  -> status dryer & lantai
  if (pesan === "!dryer") {
    if (!sh_("Penempatan")) return json_('❌ Sheet "Penempatan" belum ada. Jalankan migrasiDryer.');
    return json_(teksStatusTempat_() + (sh_("Vertical Dryer") ? "\n\n" + teksVD_() : "") + (bdpBatchAktif_().length ? "\n\n" + teksBDP_() : ""));
  }

  // !pindah [asal] [tujuan] [kg]   contoh: !pindah lantai dryer1 5000   (kg opsional = semua yang muat)
  if ((m = pesan.match(/^!pindah\s+(lantai|dryer\s*\d+)\s+(lantai|dryer\s*\d+)(?:\s+(\d+(?:[.,]\d+)?))?\s*$/))) {
    return json_(pindahTongkol_(m[1], m[2], m[3] ? num_(m[3]) : null, pengirim));
  }

  // Penyesuaian stok (admin)
  //  !opname tongkol [kg fisik] [catatan]        !opname pipil [kg fisik] [catatan]   (atau: pipil [ID lot] [kg fisik])
  //  !sesuai tongkol [+/-kg] [alasan]            !sesuai pipil [+/-kg] [alasan]       (atau: pipil [ID lot] [+/-kg])
  // Pipil seluruh gudang (tanpa ID lot): token pertama berupa angka
  if ((m = pesan.match(/^!opname\s+pipil\s+(\d+(?:[.,]\d+)?)(?:\s+(.*))?$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Pipil", "", num_(m[1]), "fisik", m[2] || "", pengirim);
  }
  if ((m = pesan.match(/^!sesuai\s+pipil\s+([+-]?\d+(?:[.,]\d+)?)(?:\s+(.*))?$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Pipil", "", num_(m[1]), "delta", m[2] || "", pengirim);
  }
  if ((m = pesan.match(/^!opname\s+tongkol\s+(\d+(?:[.,]\d+)?)\s*(.*)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Tongkol", "", num_(m[1]), "fisik", m[2], pengirim);
  }
  if ((m = pesan.match(/^!opname\s+pipil\s+(\S+)\s+(\d+(?:[.,]\d+)?)\s*(.*)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Pipil", m[1], num_(m[2]), "fisik", m[3], pengirim);
  }
  if ((m = pesan.match(/^!sesuai\s+tongkol\s+([+-]?\d+(?:[.,]\d+)?)\s*(.*)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Tongkol", "", num_(m[1]), "delta", m[2], pengirim);
  }
  if ((m = pesan.match(/^!sesuai\s+pipil\s+(\S+)\s+([+-]?\d+(?:[.,]\d+)?)\s*(.*)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    return prosesPenyesuaian_("Pipil", m[1], num_(m[2]), "delta", m[3], pengirim);
  }

  // !cek tongkol | !cek pipil
  if (pesan === "!cek tongkol") {
    var tot = 0, kaKg = 0, out = "";
    daftarSisaTongkol_().forEach(function (x) {
      if (x.sisa <= 0.001) return;
      tot += x.sisa; kaKg += x.sisa * x.ka;
      out += "• " + x.lot + " | " + x.asal + " | " + fmt_(x.sisa, 0) + " kg | KA " + fmt_(x.ka) + "%\n";
    });
    return json_("🌽 *STOK TONGKOL*\n━━━━━━━━━━━━━━━━\n" + (out || "_Kosong_\n") +
      "━━━━━━━━━━━━━━━━\nTotal: *" + fmt_(tot, 0) + " kg* (" + fmt_(tot / 1000, 2) + " ton)\n" +
      "KA rata-rata tertimbang: *" + fmt_(tot ? kaKg / tot : 0) + "%*\n" +
      (sh_("Penempatan") ? "📍 " + (statusTempat_().filter(function (x) { return x.kg > 0; }).map(function (x) { return x.tempat + " " + fmt_(x.kg, 0); }).join(" | ") || "-") + "\n" : "") +
      "_Total akurat. Sisa per lot adalah estimasi FIFO._");
  }
  if (pesan === "!cek pipil" || pesan === "!list") {
    var t2 = 0, k2 = 0, o2 = "";
    daftarSisaPipil_().forEach(function (x) {
      if (x.sisa <= 0.001) return;
      t2 += x.sisa; k2 += x.sisa * x.ka;
      o2 += "• " + x.lot + " | " + fmt_(x.sisa, 0) + " kg | KA " + fmt_(x.ka) + "%\n";
    });
    return json_("🌾 *STOK PIPIL*\n━━━━━━━━━━━━━━━━\n" + (o2 || "_Kosong_\n") +
      "━━━━━━━━━━━━━━━━\nTotal: *" + fmt_(t2, 0) + " kg* (" + fmt_(t2 / 1000, 2) + " ton)\n" +
      "KA rata-rata tertimbang: *" + fmt_(t2 ? k2 / t2 : 0) + "%*\n_Total akurat. Sisa per lot adalah estimasi FIFO._");
  }

  // !kirim [kg]  -> saran FIFO + KA campuran
  if ((m = pesan.match(/^!kirim\s+(\d+(?:[.,]\d+)?)$/))) {
    var butuh = num_(m[1]), saran = sarankanLotFIFO(butuh);
    if (!saran.alokasi.length) return json_("❌ Tidak ada stok pipil.");
    var txt = saran.alokasi.map(function (x) {
      return "• " + x.lot + ": " + fmt_(x.kg, 0) + " kg (KA " + fmt_(x.ka) + "%)";
    }).join("\n");
    return json_("🚛 *SARAN MUATAN (FIFO)* " + fmt_(butuh, 0) + " kg\n━━━━━━━━━━━━━━━━\n" + txt +
      "\n━━━━━━━━━━━━━━━━\n💧 KA campuran: *" + fmt_(kaCampuran(saran.alokasi)) + "%*" +
      (saran.kurang > 0 ? "\n⚠️ Stok kurang " + fmt_(saran.kurang, 0) + " kg" : "") +
      "\n_Isi Form Kirim sesuai lot yang benar-benar dimuat._");
  }

  // !status [ID DO]
  if ((m = pesan.match(/^!status\s+(\S+)$/))) {
    var doRow = cariBaris_(sh_("Outbound DO"), m[1]);
    if (!doRow) return json_("❌ DO " + m[1].toUpperCase() + " tidak ditemukan.");
    var dd = doRow.data, dt = sh_("Outbound Detail").getDataRange().getValues(), lst = [];
    for (var k = 1; k < dt.length; k++)
      if (String(dt[k][0]).toUpperCase() === String(dd[0]).toUpperCase() && dt[k][4] !== "Retur")
        lst.push("• " + dt[k][1] + ": " + fmt_(dt[k][2], 0) + " kg");
    return json_("🔍 *STATUS DO*\n━━━━━━━━━━━━━━━━\n🆔 *" + dd[0] + "* | " + dd[2] + "\n" +
      lst.join("\n") + "\n_(asal lot = estimasi FIFO)_\n━━━━━━━━━━━━━━━━\n💧 KA kirim: " + fmt_(dd[6]) + "%\n" +
      "📊 Status: *" + dd[7] + "*\n🚫 Ditolak: " + fmt_(dd[8], 0) + " kg");
  }

  // !rekap dd/mm/yyyy-dd/mm/yyyy
  if ((m = pesan.match(/^!rekap\s+(\S+)$/))) {
    var rg = m[1].split("-"), a = tgl_(rg[0]), b = tgl_(rg[rg.length - 1]);
    b.setHours(23, 59, 59);
    var masuk = 0, bayar = 0, proses = 0, pipil = 0, bong = 0, kirim = 0, tolak = 0;
    sh_("Inbound Tongkol").getDataRange().getValues().slice(1).forEach(function (r) {
      if (r[1] >= a && r[1] <= b) { masuk += Number(r[3]) || 0; bayar += (r[8] !== "" && r[8] !== undefined) ? Number(r[8]) || 0 : Number(r[3]) || 0; } });
    sh_("Proses").getDataRange().getValues().slice(1).forEach(function (r) {
      if (r[1] >= a && r[1] <= b) { proses += Number(r[3]) || 0; pipil += Number(r[6]) || 0; bong += Number(r[7]) || 0; } });
    sh_("Outbound DO").getDataRange().getValues().slice(1).forEach(function (r) {
      if (r[1] >= a && r[1] <= b && r[7] !== "Batal") { kirim += Number(r[5]) || 0; tolak += Number(r[8]) || 0; } });
    return json_("📊 *REKAP " + m[1] + "*\n━━━━━━━━━━━━━━━━\n" +
      "📥 Tongkol masuk (fisik): *" + fmt_(masuk, 0) + " kg*\n💰 Dasar bayar (setelah refraksi): " + fmt_(bayar, 0) + " kg\n🏭 Diproses: " + fmt_(proses, 0) + " kg\n" +
      "🌾 Pipil hasil: *" + fmt_(pipil, 0) + " kg*\n🪵 Bonggol: " + fmt_(bong, 0) + " kg\n" +
      "📈 Rendemen: *" + fmt_(proses ? pipil / proses * 100 : 0) + "%*\n" +
      "🚛 Dikirim: *" + fmt_(kirim, 0) + " kg*\n🚫 Ditolak: " + fmt_(tolak, 0) + " kg\n━━━━━━━━━━━━━━━━");
  }

  // !acc [ID DO]  (admin)
  if ((m = pesan.match(/^!acc\s+(\S+)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    var id = m[1].toUpperCase(), r1 = cariBaris_(sh_("Outbound DO"), id);
    if (!r1) return json_("❌ DO " + id + " tidak ditemukan.");
    if (r1.data[7] !== "Diajukan") return json_("⚠️ DO " + id + " berstatus " + r1.data[7] + ".");
    sh_("Outbound DO").getRange(r1.row, 8).setValue("Dikirim");
    return json_("✅ DO " + id + " disetujui dan berstatus *Dikirim*.");
  }

  // !undo [ID DO]  (admin) -> batal, stok lot kembali
  if ((m = pesan.match(/^!undo\s+(\S+)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    var id2 = m[1].toUpperCase(), r2 = cariBaris_(sh_("Outbound DO"), id2);
    if (!r2) return json_("❌ DO " + id2 + " tidak ditemukan.");
    sh_("Outbound DO").getRange(r2.row, 8).setValue("Batal");
    return json_("⏪ DO " + id2 + " dibatalkan, stok lot dikembalikan.");
  }

  // !tolak [ID DO] [kg]  (admin) -> retur proporsional ke tiap lot
  if ((m = pesan.match(/^!tolak\s+(\S+)\s+(\d+(?:[.,]\d+)?)$/))) {
    if (!isAdmin) return json_("🚫 *AKSES DITOLAK*");
    var id3 = m[1].toUpperCase(), kgTolak = num_(m[2]), r3 = cariBaris_(sh_("Outbound DO"), id3);
    if (!r3) return json_("❌ DO " + id3 + " tidak ditemukan.");
    var sdt = sh_("Outbound Detail"), dt3 = sdt.getDataRange().getValues(), isi = [], total = 0;
    for (var q = 1; q < dt3.length; q++)
      if (String(dt3[q][0]).toUpperCase() === id3 && dt3[q][4] === "Dikirim") { isi.push(dt3[q]); total += Number(dt3[q][2]); }
    if (!isi.length) return json_("⚠️ DO " + id3 + " belum berstatus Dikirim.");
    if (kgTolak > total) return json_("❌ Berat ditolak melebihi muatan (" + fmt_(total, 0) + " kg).");
    var awalR = sdt.getLastRow() + 1;
    isi.forEach(function (x) {
      sdt.appendRow([id3, x[1], -(kgTolak * Number(x[2]) / total), x[3], "Retur"]);
    });
    terapkanRumus_("Outbound Detail", awalR, sdt.getLastRow());      // "Ditolak (kg)" di Outbound DO = rumus dari baris retur
    return json_("🚫 DO " + id3 + ": " + fmt_(kgTolak, 0) + " kg ditolak, dikembalikan ke stok lot secara proporsional.");
  }

  return null;   // bukan perintah gudang jagung
}

function setStatusDetail_(idDo, dari, ke) {
  var s = sh_("Outbound Detail"), d = s.getDataRange().getValues();
  for (var i = 1; i < d.length; i++)
    if (String(d[i][0]).toUpperCase() === idDo && d[i][4] !== "Retur" && (dari === null || d[i][4] === dari))
      s.getRange(i + 1, 5).setValue(ke);
}

// ---------- FIFO & KA campuran ----------
function sarankanLotFIFO(kgButuh) {
  var d = daftarSisaPipil_().filter(function (x) { return x.sisa > 0.001; })
    .sort(function (a, b) { return (new Date(a.tgl) - new Date(b.tgl)) || (a.idx - b.idx); });
  var hasil = [], sisaButuh = kgButuh;
  for (var i = 0; i < d.length && sisaButuh > 0.0001; i++) {
    var ambil = Math.min(d[i].sisa, sisaButuh);
    hasil.push({ lot: d[i].lot, kg: ambil, ka: d[i].ka });
    sisaButuh -= ambil;
  }
  return { alokasi: hasil, kurang: sisaButuh > 0.001 ? sisaButuh : 0 };
}

function kaCampuran(detail) {
  var kg = 0, kaKg = 0;
  detail.forEach(function (x) { kg += x.kg; kaKg += x.kg * x.ka; });
  return kg ? kaKg / kg : 0;
}

// ---------- Trace klaim: DO -> lot pipil -> daftar lot tongkol -> asal ----------
function telusuriDO(idDo) {
  var detail = sh_("Outbound Detail").getDataRange().getValues();
  var lp = sh_("Lot Pipil").getDataRange().getValues();
  var tk = sh_("Inbound Tongkol").getDataRange().getValues();
  var hasil = [];
  detail.slice(1).forEach(function (r) {
    if (String(r[0]).toUpperCase() !== String(idDo).toUpperCase() || r[4] === "Retur") return;
    var pipil = lp.filter(function (x) { return x[0] === r[1]; })[0];
    var asal = pipil ? String(pipil[2]).split(/\s*,\s*/).map(function (id) {
      var t = tk.filter(function (x) { return x[0] === id; })[0];
      return id + (t ? " (" + t[2] + ")" : " (?)");
    }).join(" + ") : "?";
    hasil.push(r[1] + " <- " + asal + " [asal lot pipil & tongkol = estimasi FIFO]");
  });
  Logger.log(hasil.join("\n"));
  return hasil;
}


// ==========================================================
// PENYESUAIAN STOK
// Sheet "Penyesuaian": A ID | B Tanggal | C Jenis (Tongkol/Pipil) | D ID Lot | E Kg (+/-) | F Alasan
//                      G Dicatat oleh | H Stok sebelum | I Stok sesudah
// Penyesuaian TIDAK menghapus data lama. Koreksi kesalahan = catat penyesuaian lawannya.
// ==========================================================
// Semua lot pipil beserta sisanya (kolom G sheet Lot Pipil)
function lotPipil_() { return daftarSisaPipil_(); }

// jenis "Tongkol": seluruh gudang. jenis "Pipil" tanpa lot: seluruh gudang. "Pipil" dengan lot: satu lot.
function stokSistem_(jenis, lot) {
  if (jenis === "Tongkol") {
    var t = 0;
    daftarSisaTongkol_().forEach(function (x) { t += x.sisa; });
    return t;
  }
  if (!lot) {
    var tp = 0;
    lotPipil_().forEach(function (x) { if (x.sisa > 0) tp += x.sisa; });
    return tp;
  }
  var cari = String(lot).trim().toUpperCase();
  var ketemu = daftarSisaPipil_().filter(function (x) { return x.lot.toUpperCase() === cari; })[0];
  if (!ketemu) throw new Error("Lot pipil " + cari + " tidak ditemukan.");
  return ketemu.sisa;
}

// mode "fisik": nilai = stok hasil hitung fisik (selisih dihitung otomatis); "delta": nilai = +/- kg
// Pipil tanpa lot (gabungan): selisih dialokasikan ke lot secara FIFO (negatif -> lot tertua, positif -> lot terbaru)
// dan dicatat satu baris per lot, supaya sisa per lot tetap terhitung.
function catatPenyesuaian_(jenis, lot, nilai, mode, alasan, pengirim) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var gabung = (jenis === "Pipil" && !lot);
    var sebelum = stokSistem_(jenis, lot);
    var kg = (mode === "fisik") ? nilai - sebelum : nilai;
    if (Math.abs(kg) < 0.001) return { tanpa: true, sebelum: sebelum };
    var sesudah = sebelum + kg;
    if (sesudah < -0.001)
      throw new Error("Penyesuaian membuat stok negatif. Stok sistem saat ini " + fmt_(sebelum, 0) + " kg.");
    var s = sh_("Penyesuaian");
    if (!s) throw new Error('Sheet "Penyesuaian" belum ada. Jalankan migrasiStok.');

    if (gabung) {
      var lots = lotPipil_();
      if (!lots.length) throw new Error("Belum ada lot pipil.");
      var urut = lots.slice().sort(function (x, y) { return (new Date(x.tgl) - new Date(y.tgl)) || (x.idx - y.idx); });
      var alok = [];
      if (kg < 0) {
        var butuh = -kg;
        urut.forEach(function (x) {
          if (butuh <= 0.0001 || x.sisa <= 0.001) return;
          var amb = Math.min(x.sisa, butuh);
          alok.push({ lot: x.lot, kg: -amb, sebelum: x.sisa });
          butuh -= amb;
        });
      } else {
        var terbaru = urut[urut.length - 1];
        alok.push({ lot: terbaru.lot, kg: kg, sebelum: terbaru.sisa });
      }
      var ids = [];
      alok.forEach(function (a) {
        var id = genId_(s, "AJ");
        s.appendRow([id, new Date(), "Pipil", a.lot, a.kg, alasan + " (alokasi FIFO gudang)", pengirim, a.sebelum, a.sebelum + a.kg]);
        ids.push(id);
      });
      SpreadsheetApp.flush();
      return { id: ids.join(", "), kg: kg, sebelum: sebelum, sesudah: sesudah, lot: "", gabung: true, alok: alok };
    }

    var id1 = genId_(s, "AJ");
    var lotId = (jenis === "Pipil") ? String(cariBaris_(sh_("Lot Pipil"), lot).data[0]) : "-";
    s.appendRow([id1, new Date(), jenis, lotId, kg, alasan, pengirim, sebelum, sesudah]);
    SpreadsheetApp.flush();
    return { id: id1, kg: kg, sebelum: sebelum, sesudah: sesudah, lot: lotId };
  } finally { lock.releaseLock(); }
}

function prosesPenyesuaian_(jenis, lot, nilai, mode, catatan, pengirim) {
  try {
    var fisik = (mode === "fisik");
    var alasan = fisik ? "Opname" + (catatan ? ": " + catatan : "") : (catatan || "Penyesuaian manual");
    var h = catatPenyesuaian_(jenis, lot, nilai, mode, alasan, pengirim);
    if (h.tanpa) return json_("✅ Stok fisik sama dengan sistem (" + fmt_(h.sebelum, 0) + " kg). Tidak ada penyesuaian.");
    var objek = (jenis === "Tongkol") ? "Tongkol (seluruh gudang)"
              : (h.gabung ? "Pipil (seluruh gudang)" : "Pipil, lot " + h.lot);
    var rincian = h.gabung
      ? "📌 Dialokasikan ke lot (estimasi FIFO):\n" + h.alok.map(function (a) {
          return "• " + a.lot + ": " + (a.kg > 0 ? "+" : "") + fmt_(a.kg, 0) + " kg";
        }).join("\n") + "\n"
      : "";
    return json_("⚖️ *PENYESUAIAN STOK*\n━━━━━━━━━━━━━━━━\n" +
      "🆔 *" + h.id + "*\n📦 " + objek + "\n" +
      "📊 Stok sistem sebelumnya: " + fmt_(h.sebelum, 0) + " kg\n" +
      (fisik ? "📏 Stok fisik: " + fmt_(nilai, 0) + " kg\n" : "") +
      (h.kg > 0 ? "➕ " : "➖ ") + "Penyesuaian: *" + (h.kg > 0 ? "+" : "") + fmt_(h.kg, 0) + " kg*\n" +
      rincian +
      "✅ Stok sekarang: *" + fmt_(h.sesudah, 0) + " kg*\n📝 " + alasan + "\n━━━━━━━━━━━━━━━━\n" +
      "_Salah input? Catat penyesuaian lawannya dengan !sesuai._");
  } catch (err) {
    return json_("❌ " + err.message);
  }
}

// ==========================================================
// RINGKASAN STOK (sheet "Ringkasan Stok", ditulis ulang oleh skrip)
// ==========================================================
function ringkasTotal_() {
  var tT = 0, kT = 0;
  daftarSisaTongkol_().forEach(function (x) { if (x.sisa > 0.001) { tT += x.sisa; kT += x.sisa * x.ka; } });
  var tP = 0, kP = 0;
  daftarSisaPipil_().forEach(function (x) { if (x.sisa > 0.001) { tP += x.sisa; kP += x.sisa * x.ka; } });
  return { tongkol: tT, kaTongkol: tT ? kT / tT : 0, pipil: tP, kaPipil: tP ? kP / tP : 0 };
}

// Ringkasan Stok berisi RUMUS: ikut berubah saat data di sheet lain diubah (nama, berat, KA, dll).
// Fungsi ini hanya membangun tata letak dan rumusnya. Rincian per lot ada di sheet Lot Pipil, Penempatan, dan Denah Dryer.
function perbaruiRingkasan_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName("Ringkasan Stok") || ss.insertSheet("Ringkasan Stok");
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (e) {}
  sh.clear();
  var cfg = dryerCfg_();
  var IN = function (k) { return rg_("Inbound Tongkol", k); }, PR = function (k) { return rg_("Proses", k); };
  var PD = function (k) { return rg_("Proses Detail", k); }, LP = function (k) { return rg_("Lot Pipil", k); };
  var PN = function (k) { return rg_("Penyesuaian", k); }, VD = function (k) { return rg_("Vertical Dryer", k); };
  var PT = function (k) { return rg_("Penempatan", k); };

  var B = [], judul = [], head = [], tebal = [], fm = [];
  var tambah = function (arr) { arr = arr || []; while (arr.length < 8) arr.push(""); B.push(arr); return B.length; };

  tambah(["RINGKASAN STOK GUDANG JAGUNG"]);
  tambah(["Semua angka di sheet ini adalah rumus dan ikut berubah saat data di sheet lain diubah. Denah: menu Gudang Jagung > Update Denah."]);
  tambah();

  // --- tongkol ---
  judul.push(tambah(["STOK TONGKOL (fisik, sebelum refraksi)"]));
  var rMasuk = tambah(["Total masuk (kg)", "=SUM(" + IN("D") + ")"]);
  // Hanya lot yang ADA di Inbound yang dihitung (sama dengan hitungan per lot di !stok). Selisihnya ditandai di kolom C.
  var totalDetail = "SUM(" + PD("C") + ")";
  var rProses = tambah(["Total diproses (kg)", "=SUMPRODUCT(--(COUNTIF(" + IN("A") + "," + PD("B") + ")>0)," + PD("C") + ")", ""]);
  B[rProses - 1][2] = '=IF(' + totalDetail + '-B' + rProses + '>0.5,"Perhatian: "&ROUND(' + totalDetail + '-B' + rProses +
    ',0)&" kg tercatat di Proses Detail pada lot yang tidak ada di Inbound (menu Gudang Jagung > Periksa data tongkol)","")';
  var rAdjT = tambah(["Penyesuaian stok (kg)", '=SUMIFS(' + PN("E") + ',' + PN("C") + ',"Tongkol")']);
  var rStokT = tambah(["Stok tongkol (kg)", "=B" + rMasuk + "-B" + rProses + "+B" + rAdjT]);
  tebal.push(rStokT);
  tambah(["Stok tongkol (ton)", "=B" + rStokT + "/1000"]);
  var S = "(" + IN("D") + "-SUMIFS(" + PD("C") + "," + PD("B") + "," + IN("A") + "))";
  tambah(["KA rata-rata stok (%) - estimasi",
    "=IFERROR(ARRAYFORMULA(SUMPRODUCT((" + S + ">0)*" + S + "*" + IN("E") + ")/SUMPRODUCT((" + S + ">0)*" + S + ")),0)"]);
  var akhirT = B.length;
  tambah();

  // --- pipil ---
  judul.push(tambah(["STOK PIPIL"]));
  var awalPipil = B.length + 1;
  var rHasilP = tambah(["Total hasil pipil (kg)", '=SUMIFS(' + LP("D") + ',' + LP("A") + ',"<>VD*",' + LP("A") + ',"<>BD*")', ""]);
  if (adaInboundPipil_())
    B[rHasilP - 1][2] = '=IF(SUM(' + rg_("Inbound Pipil", "D") + ')>0,"termasuk "&ROUND(SUM(' + rg_("Inbound Pipil", "D") + '),0)&" kg pipil dibeli (sheet Inbound Pipil)","")';
  tambah(["Total terkirim, setelah retur (kg)", "=SUM(" + LP("F") + ")"]);
  tambah(["Penyesuaian stok (kg)", '=SUMIFS(' + PN("E") + ',' + PN("C") + ',"Pipil",' + PN("F") + ',"<>Masuk vertical dryer*",' + PN("F") + ',"<>Batal vertical dryer*",' + PN("F") + ',"<>Masuk bed dryer*",' + PN("F") + ',"<>Batal bed dryer*")']);
  tambah(["Masuk vertical dryer (kg)", '=-(SUMIFS(' + PN("E") + ',' + PN("C") + ',"Pipil",' + PN("F") + ',"Masuk vertical dryer*")+SUMIFS(' + PN("E") + ',' + PN("C") + ',"Pipil",' + PN("F") + ',"Batal vertical dryer*"))']);
  tambah(["Keluar vertical dryer, ditimbang (kg)", '=SUMIFS(' + LP("D") + ',' + LP("A") + ',"VD*")']);
  tambah(["Sedang di vertical dryer (kg)", '=SUMIFS(' + VD("C") + ',' + VD("G") + ',"Mengeringkan")']);
  var rStokP = tambah(["Stok pipil (kg)", "=SUM(" + LP("G") + ")", ""]);
  if (sh_("Bed Dryer Pipil")) {
    var BP = function (k) { return rg_("Bed Dryer Pipil", k); };
    B[rStokP - 1][2] = '=IF(SUMIFS(' + BP("E") + ',' + BP("G") + ',"Mengeringkan")>0,"tidak termasuk "&ROUND(SUMIFS(' + BP("E") + ',' + BP("G") + ',"Mengeringkan"),0)&" kg pipil yang sedang di bed dryer","")';
  }
  tebal.push(rStokP);
  tambah(["Stok pipil (ton)", "=B" + rStokP + "/1000"]);
  tambah(["KA rata-rata stok (%)",
    "=IFERROR(ARRAYFORMULA(SUMPRODUCT((" + LP("G") + ">0)*" + LP("G") + "*" + LP("E") + ")/SUMPRODUCT((" + LP("G") + ">0)*" + LP("G") + ")),0)"]);
  var akhirP = B.length;
  tambah();

  // --- aliran proses ---
  judul.push(tambah(["ALIRAN PROSES (seluruh periode)"]));
  var awalAliran = B.length + 1;
  tambah(["Rendemen tongkol ke pipil (%)", "=IFERROR(SUM(" + PR("G") + ")/SUM(" + PR("D") + ")*100,0)"]);
  tambah(["Bonggol (kg)", "=SUM(" + PR("H") + ")"]);
  tambah(["Susut (kg)", "=SUM(" + PR("I") + ")"]);
  var akhirAliran = B.length;
  tambah();

  // --- dryer & lantai ---
  judul.push(tambah(["STATUS DRYER & LANTAI (tonase = estimasi dari pencatatan di sheet Penempatan)"]));
  head.push(tambah(["Tempat", "Terisi (kg)", "Kapasitas (kg)", "Sisa Kapasitas (kg)", "Terakhir Masuk", "Selesai Kering (est.)", "KA Masuk (%)", "KA Setelah Dryer (est. %)"]));
  var rD0 = B.length + 1;
  namaTempat_().forEach(function (t) {
    var r = B.length + 1, lantai = (t === "Lantai");
    var terisi = '=SUMIFS(' + PT("C") + ',' + PT("B") + ',A' + r + ',' + PT("E") + ',"Di Tempat")';
    var terakhir = '=IF(B' + r + '=0,"",MAXIFS(' + PT("D") + ',' + PT("B") + ',A' + r + ',' + PT("E") + ',"Di Tempat"))';
    var kaMasuk = '=IF(B' + r + '=0,"",SUMPRODUCT((' + PT("B") + '=A' + r + ')*(' + PT("E") + '="Di Tempat")*' + PT("C") + '*' + PT("I") + ')/B' + r + ')';
    tambah([t, terisi,
      lantai ? "-" : "=" + pg_("DRYER_KAPASITAS_KG", 10000),
      lantai ? "-" : "=MAX(0,C" + r + "-B" + r + ")",
      terakhir,
      lantai ? "" : '=IF(E' + r + '="","",E' + r + '+' + pg_("DRYER_JAM", 8) + '/24)',
      kaMasuk,
      lantai ? '=IF(B' + r + '=0,"",G' + r + ')' : '=IF(B' + r + '=0,"",MAX(0,G' + r + '-' + pg_("DRYER_PENURUNAN_KA", 4) + '))']);
  });
  var rD1 = B.length;
  tambah();

  // --- per asal (dasar bayar), paling bawah karena hasilnya meluas ke bawah ---
  judul.push(tambah(["TONGKOL MASUK PER ASAL (dasar bayar dan nilai pembelian)"]));
  head.push(tambah(["Asal", "Jumlah Kiriman", "Total Timbang (kg)", "Berat Bayar (kg)", "Potongan (%)", "Nilai Pembelian (Rp)"]));
  var r0 = B.length + 1;
  tambah(['=IFERROR(UNIQUE(FILTER(' + IN("C") + ',' + IN("C") + '<>"")),"")',
    '=ARRAYFORMULA(IF(A' + r0 + ':A="","",COUNTIF(' + IN("C") + ',A' + r0 + ':A)))',
    '=ARRAYFORMULA(IF(A' + r0 + ':A="","",SUMIF(' + IN("C") + ',A' + r0 + ':A,' + IN("D") + ')))',
    '=ARRAYFORMULA(IF(A' + r0 + ':A="","",SUMIF(' + IN("C") + ',A' + r0 + ':A,' + IN("I") + ')))',
    '=ARRAYFORMULA(IF(A' + r0 + ':A="","",IF(C' + r0 + ':C=0,0,(C' + r0 + ':C-D' + r0 + ':D)/C' + r0 + ':C*100)))',
    '=ARRAYFORMULA(IF(A' + r0 + ':A="","",SUMIF(' + IN("C") + ',A' + r0 + ':A,' + IN("M") + ')))']);

  // --- tulis ---
  var rows = B.map(function (r) { return r.map(function (v) { return (typeof v === "string" && v.charAt(0) === "=") ? rumus_(v) : v; }); });
  var perluBaris = r0 + 300;
  if (sh.getMaxRows() < perluBaris) sh.insertRowsAfter(sh.getMaxRows(), perluBaris - sh.getMaxRows());
  sh.getRange(1, 1, rows.length, 8).setValues(rows);

  sh.getRange(1, 1).setFontSize(14).setFontWeight("bold");
  sh.getRange(2, 1).setFontColor("#5F5E5A");
  judul.forEach(function (r) { sh.getRange(r, 1, 1, 8).setFontWeight("bold").setBackground("#d9ead3"); });
  head.forEach(function (r) { sh.getRange(r, 1, 1, 8).setFontWeight("bold").setBackground("#f3f3f3").setWrap(true); });
  tebal.forEach(function (r) { sh.getRange(r, 1, 1, 2).setFontWeight("bold"); });
  sh.getRange(rMasuk, 2, akhirT - rMasuk + 1, 1).setNumberFormat("#,##0.##");
  sh.getRange(awalPipil, 2, akhirP - awalPipil + 1, 1).setNumberFormat("#,##0.##");
  sh.getRange(awalAliran, 2, akhirAliran - awalAliran + 1, 1).setNumberFormat("#,##0.##");
  sh.getRange(rD0, 2, rD1 - rD0 + 1, 3).setNumberFormat("#,##0.##");
  sh.getRange(rD0, 5, rD1 - rD0 + 1, 2).setNumberFormat("dd/MM HH:mm");
  sh.getRange(rD0, 7, rD1 - rD0 + 1, 2).setNumberFormat("0.0");
  sh.getRange(r0, 2, 300, 3).setNumberFormat("#,##0.##");
  sh.getRange(r0, 5, 300, 1).setNumberFormat("0.00");
  sh.getRange(r0, 6, 300, 1).setNumberFormat("#,##0");
  sh.setColumnWidth(1, 250);
  for (var c = 2; c <= 8; c++) sh.setColumnWidth(c, 130);
}

// ==========================================================
// VERTICAL DRYER (pipil): pengeringan ulang pipil setelah tresler, kadang-kadang saja
// Sheet "Vertical Dryer": A ID batch | B Waktu masuk | C Kg masuk | D KA masuk | E KA target | F Lot asal (estimasi FIFO)
//   G Status (Mengeringkan/Selesai/Batal) | H Waktu selesai | I KA hasil | J Kg hasil (ditimbang) | K Susut | L ID lot hasil | M Catatan
// Masuk: pipil diambil FIFO dari stok (dicatat sebagai Penyesuaian negatif per lot). Selesai: terbentuk lot pipil baru (ID = ID batch).
// Settings: VD_KAPASITAS_KG (10000), VD_JAM (8), VD_PENURUNAN_KA (7), VD_TARGET_KA (15)
// ==========================================================
function vdCfg_() {
  return {
    kapasitas: Number(setting_("VD_KAPASITAS_KG", 10000)) || 10000,
    jam: Number(setting_("VD_JAM", 8)) || 8,
    turunKa: Number(setting_("VD_PENURUNAN_KA", 7)) || 7,
    target: Number(setting_("VD_TARGET_KA", 15)) || 15
  };
}

function bacaVD_() {
  var sv = sh_("Vertical Dryer");
  if (!sv) throw new Error('Sheet "Vertical Dryer" belum ada. Jalankan migrasiVerticalDryer.');
  var d = sv.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    out.push({ row: i + 1, id: String(d[i][0]).trim(), masuk: d[i][1], kg: Number(d[i][2]) || 0, kaMasuk: Number(d[i][3]) || 0,
               target: Number(d[i][4]) || 0, lots: d[i][5], status: String(d[i][6]).trim(), kaHasil: Number(d[i][8]) || 0,
               kgHasil: Number(d[i][9]) || 0 });
  }
  return out;
}

function batchAktifVD_() {
  return bacaVD_().filter(function (b) { return b.status === "Mengeringkan"; })[0] || null;
}

// KA perkiraan: turun proporsional terhadap waktu, maksimal turunKa poin, tidak melewati target
function kaPerkiraanVD_(b, now) {
  var cfg = vdCfg_();
  var jam = (now.getTime() - new Date(b.masuk).getTime()) / 3600000;
  var frak = Math.min(1, Math.max(0, jam) / cfg.jam);
  var batasTurun = Math.max(0, b.kaMasuk - b.target);
  return {
    jam: jam,
    ka: b.kaMasuk - Math.min(cfg.turunKa * frak, batasTurun),
    kaAkhir: b.kaMasuk - Math.min(cfg.turunKa, batasTurun)        // setelah pengeringan penuh
  };
}

function teksVD_() {
  var cfg = vdCfg_(), b = batchAktifVD_();
  if (!b) return "🌀 *Vertical dryer*: kosong (kapasitas " + fmt_(cfg.kapasitas, 0) + " kg)";
  var e = kaPerkiraanVD_(b, new Date()), selesai = new Date(new Date(b.masuk).getTime() + cfg.jam * 3600000);
  var status = e.jam >= cfg.jam ? "✅ siap diambil (" + fmt_(e.jam) + " jam)"
                               : "⏳ " + fmt_(Math.max(0, cfg.jam - e.jam)) + " jam lagi (selesai " + fmtWaktu_(selesai) + ")";
  return "🌀 *Vertical dryer*: " + fmt_(b.kg, 0) + "/" + fmt_(cfg.kapasitas, 0) + " kg (batch " + b.id + ")\n" +
         "   KA " + fmt_(b.kaMasuk) + "% → ~" + fmt_(e.kaAkhir) + "% (target " + fmt_(b.target) + "%) | " + status + "\n" +
         "   Selesai: !vd selesai [kg hasil timbang] [KA hasil]";
}

function vdAktifTeks_() {
  if (!sh_("Vertical Dryer")) return "";
  var b = batchAktifVD_();
  return b ? "🌀 Dalam vertical dryer: " + fmt_(b.kg, 0) + " kg (belum termasuk stok siap kirim)\n" : "";
}

function vdMasuk_(kg, kaManual, pengirim) {
  var cfg = vdCfg_();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var sv = sh_("Vertical Dryer"), sp = sh_("Penyesuaian");
    if (!sv || !sp) return '❌ Sheet "Vertical Dryer" / "Penyesuaian" belum ada. Jalankan migrasiVerticalDryer.';
    var aktif = batchAktifVD_();
    if (aktif) return "❌ Vertical dryer sedang dipakai (batch " + aktif.id + "). Selesaikan dulu dengan !vd selesai.";
    if (kg <= 0) return "❌ Berat harus lebih dari 0.";
    if (kg > cfg.kapasitas + 0.001) return "❌ Melebihi kapasitas vertical dryer (" + fmt_(cfg.kapasitas, 0) + " kg).";

    var pool = 0;
    daftarSisaPipil_().forEach(function (x) { if (x.sisa > 0) pool += x.sisa; });
    var res = sarankanLotFIFO(kg);
    if (res.kurang > 0.001) return "❌ Stok pipil hanya " + fmt_(pool, 0) + " kg, diminta " + fmt_(kg, 0) + " kg.";

    var alok = res.alokasi, now = new Date();
    var kaMasuk = (kaManual !== null) ? kaManual : kaCampuran(alok);
    var id = genId_(sv, "VD");
    var sisaMap = {};
    daftarSisaPipil_().forEach(function (x) { sisaMap[x.lot] = x.sisa; });
    alok.forEach(function (a) {
      var idA = genId_(sp, "AJ");
      sp.appendRow([idA, now, "Pipil", a.lot, -a.kg, "Masuk vertical dryer " + id, pengirim, sisaMap[a.lot], sisaMap[a.lot] - a.kg]);
    });
    var lots = alok.map(function (a) { return a.lot; }).join(", ");
    sv.appendRow([id, now, kg, kaMasuk, cfg.target, lots, "Mengeringkan", "", "", "", "", "", "Dicatat oleh " + pengirim]);
    terapkanRumus_("Vertical Dryer", sv.getLastRow(), sv.getLastRow());
    SpreadsheetApp.flush();

    var kaAkhir = kaMasuk - Math.min(cfg.turunKa, Math.max(0, kaMasuk - cfg.target));
    return "🌀 *MASUK VERTICAL DRYER*\n━━━━━━━━━━━━━━━━\n🆔 Batch: *" + id + "*\n" +
      "📦 Pipil masuk: *" + fmt_(kg, 0) + " kg*\n" +
      "💧 KA masuk: " + fmt_(kaMasuk) + "% " + (kaManual !== null ? "(diisi manual)" : "(estimasi stok)") + " → target " + fmt_(cfg.target) + "% (perkiraan ~" + fmt_(kaAkhir) + "%)\n" +
      "⏱️ Perkiraan selesai: " + fmtWaktu_(new Date(now.getTime() + cfg.jam * 3600000)) + " (" + cfg.jam + " jam)\n" +
      "ℹ️ Diambil FIFO dari stok (estimasi):\n" +
      alok.map(function (a) { return "• " + a.lot + ": " + fmt_(a.kg, 0) + " kg"; }).join("\n") + "\n━━━━━━━━━━━━━━━━\n" +
      (kaMasuk <= cfg.target ? "⚠️ KA masuk sudah di bawah target, pengeringan mungkin tidak diperlukan.\n" : "") +
      "Setelah selesai: !vd selesai [kg hasil timbang] [KA hasil]";
  } finally { lock.releaseLock(); }
}

function vdSelesai_(kgHasil, kaManual, pengirim) {
  var cfg = vdCfg_();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var sv = sh_("Vertical Dryer"), sl = sh_("Lot Pipil");
    if (!sv || !sl) return '❌ Sheet "Vertical Dryer" belum ada. Jalankan migrasiVerticalDryer.';
    var b = batchAktifVD_();
    if (!b) return "❌ Tidak ada batch yang sedang mengering.";
    if (kgHasil <= 0) return "❌ Berat hasil timbang harus lebih dari 0.";
    if (kgHasil > b.kg + 0.001) return "❌ Berat hasil (" + fmt_(kgHasil, 0) + " kg) melebihi berat masuk (" + fmt_(b.kg, 0) + " kg). Cek angkanya.";
    if (kgHasil < b.kg * 0.5)
      return "❌ Berat hasil terlalu kecil (" + fmt_(kgHasil, 0) + " kg dari " + fmt_(b.kg, 0) + " kg masuk). Tulis tanpa titik ribuan, contoh: 7400.";

    var now = new Date(), e = kaPerkiraanVD_(b, now);
    var kaHasil = (kaManual !== null) ? kaManual : e.ka;
    var susut = b.kg - kgHasil;

    sv.getRange(b.row, 7, 1, 4).setValues([["Selesai", now, kaHasil, kgHasil]]);
    terapkanRumus_("Vertical Dryer", b.row, b.row);                 // susut dan ID lot hasil = rumus
    var rl = sl.getLastRow() + 1;
    sl.getRange(rl, 1).setValue(b.id);
    terapkanRumus_("Lot Pipil", rl, rl);
    SpreadsheetApp.flush();

    var pctSusut = b.kg ? susut / b.kg * 100 : 0;
    var pesan = "✅ *VERTICAL DRYER SELESAI*\n━━━━━━━━━━━━━━━━\n🆔 Batch: *" + b.id + "* (lot pipil baru: *" + b.id + "*)\n" +
      "📦 Masuk: " + fmt_(b.kg, 0) + " kg → hasil timbang: *" + fmt_(kgHasil, 0) + " kg*\n" +
      "📉 Susut: " + fmt_(susut, 0) + " kg (" + fmt_(pctSusut) + "%)\n" +
      "💧 KA: " + fmt_(b.kaMasuk) + "% → *" + fmt_(kaHasil) + "%* " + (kaManual !== null ? "(diukur)" : "(estimasi)") + "\n━━━━━━━━━━━━━━━━";
    if (e.jam < cfg.jam) pesan += "\n⚠️ Baru " + fmt_(e.jam) + " jam di vertical dryer (butuh " + cfg.jam + " jam). KA diperkirakan proporsional.";
    if (kaHasil > b.target + 0.5) pesan += "\n⚠️ KA hasil (" + fmt_(kaHasil) + "%) masih di atas target " + fmt_(b.target) + "%.";
    if (pctSusut > 20) pesan += "\n⚠️ Susut " + fmt_(pctSusut) + "% tampak besar, cek berat timbang.";
    return pesan;
  } finally { lock.releaseLock(); }
}

function vdBatal_(pengirim) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    SpreadsheetApp.flush();
    var sv = sh_("Vertical Dryer"), sp = sh_("Penyesuaian");
    var b = batchAktifVD_();
    if (!b) return "❌ Tidak ada batch yang sedang mengering.";
    var d = sp.getDataRange().getValues(), now = new Date(), kembali = [];
    for (var i = 1; i < d.length; i++) {
      if (String(d[i][5]) === "Masuk vertical dryer " + b.id && Number(d[i][4]) < 0) {
        var kg = -Number(d[i][4]);
        sp.appendRow([genId_(sp, "AJ"), now, "Pipil", d[i][3], kg, "Batal vertical dryer " + b.id, pengirim, "", ""]);
        kembali.push("• " + d[i][3] + ": " + fmt_(kg, 0) + " kg");
      }
    }
    sv.getRange(b.row, 7).setValue("Batal");
    SpreadsheetApp.flush();
    return "⏪ *BATCH VERTICAL DRYER DIBATALKAN*\n━━━━━━━━━━━━━━━━\n🆔 " + b.id + "\nPipil dikembalikan ke stok:\n" + (kembali.join("\n") || "-") + "\n━━━━━━━━━━━━━━━━";
  } finally { lock.releaseLock(); }
}

// ==========================================================
// DENAH DRYER (sheet "Denah Dryer"): tabung per dryer + lantai, blok = 1/10 kapasitas dryer
// Warna menunjukkan status (siap / mengering / lantai), label menunjukkan lot. Tonase = estimasi.
// ==========================================================
function fmtTon_(kg) { return String(Math.round(kg / 100) / 10).replace(".", ","); }
function rb_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, "."); }

// Bagi jumlah blok ke tiap lot (metode sisa terbesar, minimal 1 blok untuk tiap lot yang ada)
function bagiBlok_(items, total, N, blok) {
  var tb = total > 0 ? Math.min(N, Math.max(1, Math.round(total / blok))) : 0;
  var cnt = items.map(function () { return 0; });
  if (!tb) return cnt;
  var skala = tb / (total / blok);
  var raw = items.map(function (x) { return x.kg / blok * skala; });
  var sisa = tb;
  raw.forEach(function (v, i) { cnt[i] = Math.floor(v); sisa -= cnt[i]; });
  var urut = raw.map(function (v, i) { return { i: i, f: v - Math.floor(v) }; }).sort(function (a, b) { return b.f - a.f; });
  for (var k = 0; k < urut.length && sisa > 0; k++) { cnt[urut[k].i]++; sisa--; }
  items.forEach(function (x, i) {
    if (cnt[i] === 0 && x.kg > 0.001) {
      var maks = 1, mi = -1;
      cnt.forEach(function (c, j) { if (c > maks) { maks = c; mi = j; } });
      if (mi >= 0) { cnt[mi]--; cnt[i] = 1; }
    }
  });
  return cnt;
}

function perbaruiDenahDryer_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName("Denah Dryer") || ss.insertSheet("Denah Dryer");
  SpreadsheetApp.flush();

  var cfg = dryerCfg_(), nD = cfg.jumlah, N = 10, blok = cfg.kapasitas / N;
  var segs = bacaPenempatan_().filter(function (s) { return s.status === "Di Tempat"; }).sort(urutWaktu_);
  var info = infoLotTongkol_(), st = statusTempat_();
  var WARNA = { siap: ["#9FE1CB", "#085041"], kering: ["#FAC775", "#633806"], lantai: ["#D3D1C7", "#2C2C2A"], kosong: ["#FFFFFF", "#888780"],
                pipilSiap: ["#85B7EB", "#042C53"], pipilKering: ["#B5D4F4", "#0C447C"] };
  var lastCol = 2 * nD;
  var R = { judul: 1, info: 2, nama: 4, kap: 5, blok0: 6 };
  R.ka = R.blok0 + N; R.status = R.ka + 1; R.detail = R.status + 1; R.catatan = R.detail + 1; R.lantai = R.catatan + 2;

  // kelompokkan isi lantai per lot
  var lantai = [], pl = {};
  segs.filter(function (x) { return x.tempat === "Lantai"; }).forEach(function (x) {
    if (!pl[x.lot]) { pl[x.lot] = { lot: x.lot, kg: 0 }; lantai.push(pl[x.lot]); }
    pl[x.lot].kg += x.kg;
  });

  // siapkan lembar
  var perluBaris = R.lantai + Math.max(lantai.length, 1) + 9, perluKolom = Math.max(lastCol, 6) + 1;
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (e) {}
  sh.clear();
  if (sh.getMaxRows() < perluBaris) sh.insertRowsAfter(sh.getMaxRows(), perluBaris - sh.getMaxRows());
  if (sh.getMaxColumns() < perluKolom) sh.insertColumnsAfter(sh.getMaxColumns(), perluKolom - sh.getMaxColumns());
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 15);
  for (var d0 = 1; d0 <= nD; d0++) {
    sh.setColumnWidth(2 + (d0 - 1) * 2, 175);
    if (d0 < nD) sh.setColumnWidth(3 + (d0 - 1) * 2, 15);
  }
  sh.setRowHeights(R.blok0, N, 32);
  sh.setRowHeight(R.detail, 48);

  var gaya = function (rng, w, tebal, rata) {
    rng.setBackground(w[0]).setFontColor(w[1]).setHorizontalAlignment(rata || "center").setVerticalAlignment("middle")
       .setWrap(true).setFontWeight(tebal ? "bold" : "normal");
  };
  var garis = function (rng) { rng.setBorder(true, true, true, true, false, false, "#888780", SpreadsheetApp.BorderStyle.SOLID); };
  var teks = function (baris, kol, nilai, tebal) {
    sh.getRange(baris, kol).setValue(nilai).setHorizontalAlignment("center").setVerticalAlignment("middle")
      .setWrap(true).setFontWeight(tebal ? "bold" : "normal");
  };

  sh.getRange(R.judul, 2, 1, lastCol - 1).merge().setValue("DENAH DRYER & LANTAI").setFontSize(14).setFontWeight("bold");
  sh.getRange(R.info, 2, 1, lastCol - 1).merge()
    .setValue("Diperbarui " + fmtWaktu_(new Date()) + "  |  tonase = estimasi dari pencatatan dan kapasitas dryer, 1 blok = " + rb_(blok) + " kg")
    .setFontColor("#5F5E5A");

  // --- dryer ---
  for (var d = 1; d <= nD; d++) {
    var col = 2 + (d - 1) * 2, nama = "Dryer " + d;
    var x = st.filter(function (t) { return t.tempat === nama; })[0];
    var order = [], peta = {};
    segs.filter(function (s) { return s.tempat === nama; }).forEach(function (s) {
      if (!peta[s.lot]) { peta[s.lot] = { lot: s.lot, kg: 0 }; order.push(peta[s.lot]); }
      peta[s.lot].kg += s.kg;
    });
    // dryer berisi pipil beli (bed dryer pipil): tampil dengan warna biru; tongkol dan pipil tidak boleh bercampur
    var px = (typeof bdpInfoDryer_ === "function") ? bdpInfoDryer_(nama) : null, campur = "";
    if (px) {
      if (x.kg > 0) campur = "⚠️ Dryer berisi tongkol DAN pipil (" + rb_(px.kg) + " kg pipil)";
      else {
        x = px;
        order = px.items.map(function (b) { return { lot: b.id + " (" + b.lot + ")", kg: b.kg }; });
      }
    }
    var cnt = bagiBlok_(order, x.kg, N, blok);
    var warna = !x.kg ? WARNA.kosong : (x.pipil ? (x.siap ? WARNA.pipilSiap : WARNA.pipilKering) : (x.siap ? WARNA.siap : WARNA.kering));

    teks(R.nama, col, nama, true);
    teks(R.kap, col, fmtTon_(x.kg) + " dari " + fmtTon_(cfg.kapasitas) + " ton", false);

    var bawah = R.blok0 + N - 1, terpakai = 0, kecil = [];
    order.forEach(function (it, i) {
      if (!cnt[i]) { kecil.push(it.lot + " " + rb_(it.kg) + " kg"); return; }
      var atas = bawah - terpakai - cnt[i] + 1;
      var rng = sh.getRange(atas, col, cnt[i], 1);
      if (cnt[i] > 1) rng.merge();
      var lahan = info[it.lot] ? String(info[it.lot].asal) : "";
      rng.setValue(it.lot + " · " + fmtTon_(it.kg) + " ton" + (cnt[i] >= 2 && lahan ? "\n" + lahan : ""));
      gaya(rng, warna, true); garis(rng);
      terpakai += cnt[i];
    });
    var kosongN = N - terpakai;
    if (kosongN > 0) {
      var rk = sh.getRange(R.blok0, col, kosongN, 1);
      if (kosongN > 1) rk.merge();
      rk.setValue(x.kg ? "Kosong " + fmtTon_(x.bebas) + " ton" : "Kosong");
      gaya(rk, WARNA.kosong, false); garis(rk);
    }

    teks(R.ka, col, x.kg ? "KA " + fmt_(x.kaMasuk) + "% → ~" + fmt_(x.kaAkhir) + "%" : "", false);
    teks(R.status, col, !x.kg ? "Kosong" : (x.pipil ? "PIPIL · " : "") + (x.siap ? "Siap diambil" : "Mengering"), true);
    teks(R.detail, col, !x.kg ? "" :
      (x.siap ? "sudah " + fmt_(x.jam) + " jam" : fmt_(Math.max(0, cfg.jam - x.jam)) + " jam lagi (selesai " + fmtWaktu_(x.selesai) + ")") +
      "\n±" + rb_(x.beratAkhir) + " kg setelah kering", false);
    if (kecil.length || campur) teks(R.catatan, col, (campur ? campur + (kecil.length ? "\n" : "") : "") + (kecil.length ? "Lot kecil: " + kecil.join(", ") : ""), false);
  }

  // --- lantai ---
  var hl = sh.getRange(R.lantai, 2, 1, lastCol - 1); hl.merge();
  hl.setValue("LANTAI  |  tanpa batas kapasitas, tidak dikeringkan");
  gaya(hl, WARNA.lantai, true, "left");
  var baris = R.lantai + 1;
  if (!lantai.length) {
    var r0 = sh.getRange(baris, 2, 1, lastCol - 1); r0.merge(); r0.setValue("(kosong)");
    gaya(r0, WARNA.kosong, false, "left"); garis(r0); baris++;
  }
  lantai.forEach(function (it) {
    var ri = info[it.lot] || { asal: "", ka: 0 };
    var r1 = sh.getRange(baris, 2, 1, lastCol - 1); r1.merge();
    r1.setValue(it.lot + " · " + ri.asal + " · " + rb_(it.kg) + " kg · KA " + fmt_(ri.ka) + "%");
    gaya(r1, WARNA.lantai, false, "left"); garis(r1); baris++;
  });

  // --- vertical dryer (pipil) ---
  baris++;
  if (sh_("Vertical Dryer")) {
    var vc = vdCfg_(), vb = batchAktifVD_(), hv = sh.getRange(baris, 2, 1, lastCol - 1);
    hv.merge();
    if (vb) {
      var ve = kaPerkiraanVD_(vb, new Date()), vSiap = ve.jam >= vc.jam;
      hv.setValue("VERTICAL DRYER (pipil)  |  " + rb_(vb.kg) + " dari " + rb_(vc.kapasitas) + " kg  |  KA " + fmt_(vb.kaMasuk) + "% → ~" + fmt_(ve.kaAkhir) + "%  |  " +
        (vSiap ? "Siap diambil" : "Mengering, " + fmt_(Math.max(0, vc.jam - ve.jam)) + " jam lagi (selesai " + fmtWaktu_(new Date(new Date(vb.masuk).getTime() + vc.jam * 3600000)) + ")"));
      gaya(hv, vSiap ? WARNA.siap : WARNA.kering, true, "left");
    } else {
      hv.setValue("VERTICAL DRYER (pipil)  |  kosong");
      gaya(hv, WARNA.kosong, false, "left");
    }
    garis(hv);
    baris++;
  }

  // --- legenda ---
  baris++;
  [["Siap diambil", WARNA.siap], ["Masih mengering", WARNA.kering], ["Lantai", WARNA.lantai], ["Pipil di bed dryer", WARNA.pipilKering]].forEach(function (l, k) {
    var c = sh.getRange(baris, 2 + k * 2); c.setValue(l[0]); gaya(c, l[1], false); garis(c);
  });
}

function perbaruiRingkasanStok() {
  try { perbaruiRingkasan_(); }
  catch (err) {
    Logger.log("Ringkasan gagal: " + err.message);
    try { catatError_("Ringkasan Stok", err); } catch (x) {}
  }
}

// Menu: Gudang Jagung > Update Denah (denah tidak diperbarui otomatis)
function updateDenah() {
  try {
    if (!sh_("Penempatan")) throw new Error('Sheet "Penempatan" belum ada. Jalankan migrasiDryer dulu.');
    perbaruiDenahDryer_();
    try { SpreadsheetApp.getUi().alert("Denah Dryer sudah diperbarui."); } catch (x) {}
  } catch (err) {
    Logger.log("Denah gagal: " + err.message);
    try { catatError_("Denah Dryer", err); } catch (x) {}
    try { SpreadsheetApp.getUi().alert("Denah gagal diperbarui: " + err.message); } catch (x) {}
  }
}
