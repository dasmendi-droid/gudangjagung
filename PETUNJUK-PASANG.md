# Petunjuk pasang (sekali jalan)

Ada dua proyek Apps Script. Kerjakan A dulu, lalu B.

## A. Spreadsheet "Gudang Jagung" (Extensions > Apps Script)

| Berkas | Tindakan |
|---|---|
| `GudangJagung.gs` | ganti seluruh isi (Ctrl+A, tempel) |
| `SetupGudang.gs` | ganti seluruh isi |
| `Pipilan.gs` | **file baru**: tombol + > Script, beri nama `Pipilan`, tempel |
| `PipilDryer.gs` | **file baru**: beri nama `PipilDryer`, tempel |

1. Cadangkan dulu: File > Make a copy.
2. Klik **Save** setelah semua berkas terpasang. Pastikan akhir `SetupGudang.gs` masih utuh (ada fungsi `migrasiPembulatan` paling bawah). Kalau terpotong, tempel ulang.
3. Pilih fungsi **`migrasiPipilan`** di dropdown lalu **Run**. Izinkan akses bila diminta. Fungsi ini membuat sheet Inbound Pipil, Tabel Refraksi Pipil, Bed Dryer Pipil, setelan (Settings), form Timbang Pipil (termasuk "Ditaruh di"), memasang rumus, dan membangun ulang Ringkasan Stok. Bila muncul "form belum lengkap" (timeout), jalankan sekali lagi. Aman diulang.
4. **Deploy ulang Web App**: Deploy > Manage deployments > Edit > New version (supaya `!bdp`, `!harga pipil` memakai kode baru).
5. Di spreadsheet: menu **Gudang Jagung > Update Denah**.

## B. Dashboard (proyek Apps Script dashboard)

| Berkas | Tindakan |
|---|---|
| `DashboardAPI.gs` | ganti seluruh isi |
| `Dashboard.html` | ganti seluruh isi (nama berkas HTML harus `Dashboard`) |

1. Save, lalu jalankan fungsi **`testDashboard`** dan lihat Execution log (harus tampil `pipilBeli=... lot`).
2. Deploy > Manage deployments > Edit > New version, lalu muat ulang dashboard.

## Cek cepat setelah pasang (±10 menit)

1. Settings: `HARGA_KA_MAKS_PIPIL` = 30, `BDP_*` terisi. Sheet **Tabel Refraksi Pipil**: baris terakhir (KA di atas 30%) berisi 20 = dugaan, ubah sesuai kebijakan.
2. Ubah sementara `HARGA_KIRIM_KE` menjadi `GRUP`, kirim `!harga pipil 5800 ka 30 jam 16.30`, pastikan pesannya benar, lalu kembalikan `HARGA_KIRIM_KE` ke `GRUP,DO_TETAP,DO_PMT`.
3. Isi form Timbang Pipil dengan angka kecil (Ditaruh di = Gudang / Lantai). Cek baris di Inbound Pipil dan Lot Pipil.
4. Uji bed dryer: form kedua dengan Ditaruh di = Dryer 1 (KA di atas 17), `!bdp`, lalu `!bdp selesai dryer 1`.
5. Dashboard: tab Stok Jagung (kartu Pipil dibeli, Bed Dryer & Lantai) dan tab Laporan.
