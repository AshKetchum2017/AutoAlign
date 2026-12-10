# Rancangan Finishing AutoAlign

**Status rancangan · 8 Desember 2026.** Tombol **Finishing** direncanakan untuk mengambil alih pengelompokan akhir dari **Process**. Tujuannya agar susunan dapat disunting sebelum Design disinkronkan ke pola dan hasil dibentuk menjadi grup produksi. Catatan pengembang di luar repo ditulis sebagai path relatif dari folder AutoAlign. Catatan awal ada di `../TombolBaru.md` dan pertimbangan lanjutan ada di `../PertimbanganTombolBaru.md`.

## Alur dari Process ke Finishing

| Tahap | Alur yang direncanakan |
| --- | --- |
| **Process** | Hitung dan tempatkan instance Design dan Cut Line sambil mempertahankan aturan planner, Quantity, pairing, dan suppression Cut bersama. Catat susunan serta pasangan yang dihasilkan. Hasil masuk tahap edit sebelum pengelompokan akhir. |
| **Edit manual** | Pengguna dapat menyesuaikan posisi atau rotasi sesuai workflow. Dalam opsi edit ringan, pengguna memindahkan Cut Line atau proxy sebagai acuan dan Design aktual menyusul saat Finishing. Preview pada mode ini menampilkan acuan yang sudah bergerak. |
| **Optimize dan Refill** bila digunakan | Dalam alur Finishing, operasi ini membaca `Editable Draft` terbaru. Refill memvalidasi geometri yang relevan sebelum menambah objek dan mengikuti kontrak sumber, orientasi, serta gerak lokal yang sudah direncanakan. [Rancangan Optimize dan Refill](ROADMAP-Optimize.md). |
| **Finishing** | Cocokkan kembali instance aktual, hitung transformasi akhir, dan periksa susunan yang akan diterapkan. Tangani hasil pemeriksaan sesuai pilihan pengguna, lalu sinkronkan pasangan yang berubah dalam satu batch. Bentuk grup Design dan Cut Line per area sesuai layer dan aturan urutan hasil. |

Pada source saat ini, `AAProcessEngine` memanggil `AAResultBuilder.Build` untuk membuat dan menempatkan instance, membentuk subgroup sumber dan container per role, menata urutan objek, serta menyiapkan laporan produksi. Optimize dan Periksa Susunan membaca hierarki hasil tersebut. Rancangan perlu menentukan cara kedua fitur membaca draft sebelum grup dibentuk dan kapan laporan produksi diperbarui. [Process](src/classes/AAProcessEngine.cls) · [Builder](src/classes/AAResultBuilder.cls) · [Optimize](src/classes/AAOptimizeLayout.cls) · [Periksa Susunan](src/classes/AAInspectionEngine.cls).

## Siklus draft

| Status | Peralihan |
| --- | --- |
| `Idle` | Process yang berhasil membuat `Editable Draft`. |
| `Editable Draft` | Pengguna dapat mengedit susunan. Finishing masuk ke `Validating` dengan snapshot draft terbaru. |
| `Validating` | Hasil tanpa warning atau error masuk ke `Ready to Apply`. Warning atau error yang menghalangi Apply masuk ke `Needs Correction`. |
| `Needs Correction` | Koreksi manual atau otomatis kembali ke `Editable Draft` dan memerlukan validasi ulang. Konfirmasi override hanya untuk warning dan membawa snapshot yang sama ke `Ready to Apply`. |
| `Ready to Apply` | Apply masuk ke `Applying` setelah snapshot dan referensi dikonfirmasi masih sesuai. Perubahan setelah validasi membatalkan hasil dan mengembalikan draft ke `Editable Draft`. |
| `Applying` | Sinkronisasi dan grouping yang berhasil membawa draft ke `Finalized`. Kegagalan setelah mutasi masuk ke `Recovery Required`. |
| `Recovery Required` | Pulihkan atau rekonsiliasi perubahan parsial dan verifikasi objek aktual sebelum draft bisa diedit kembali. CommandGroup menyediakan satu unit Undo. Prosedur recovery perlu diuji tersendiri. |
| `Finalized` | Draft ini sudah selesai. Klik ulang dicegah agar sinkronisasi dan grouping hanya diterapkan sekali. |

Pembatalan sebelum Apply mengembalikan kontrol ke draft yang bisa diedit. Setelah Undo/Redo, periksa ulang kecocokan status draft dengan objek aktual sebelum mengizinkan operasi lanjutan. Referensi diagram lokal R1 ada di `../R1_Gambar ChatGPT 8 Des 2026, 11.47.41.svg`.

## Relasi Design dan Cut Line

`PairID` adalah identitas satu relasi antara instance Design dan slot Cut yang diikutinya. Satu Cut fisik dapat dirujuk oleh beberapa relasi. Untuk template Cut bersama antar area, draft perlu membedakan ID Cut fisik dari identitas slot pada masing-masing area atau container. Simpan identitas job, dokumen, halaman, peran, sumber, dan layer agar grup bisa direkonstruksi. [Suppression template Cut](src/classes/AAProcessEngine.cls).

Pada tahap awal, edit independen yang membuat kaitan Design dengan slot Cut ambigu menjadi `Blocking Error`. Pemisahan relasi merupakan tindakan eksplisit karena dapat menambah Cut fisik. Referensi diagram lokal R2 ada di `../R2_Gambar ChatGPT 8 Des 2026, 11.48.03.svg`.

### Transformasi relatif dan sinkronisasi tertunda

- Untuk Design yang mengikuti Cut, simpan pose awal dan akhir dalam kerangka koordinat yang sama. Dengan konvensi vektor kolom dan matriks dari koordinat lokal ke kerangka tersebut, gunakan `T_DesignAkhir = T_CutAkhir × inverse(T_CutAwal) × T_DesignAwal` agar offset relatif tetap. Uji urutan komposisi dan pivot di CorelDRAW dengan Design yang jauh dari pivot Cut setelah beberapa translasi dan rotasi.
- Pada mode edit ringan, gerakan berulang cukup memperbarui pose acuan. Terapkan hasil komposisi sekali saat Apply. Design standalone mengikuti posisinya sendiri.
- Gunakan status perubahan untuk membedakan pose yang bergeser dari geometri yang berubah. Geometri lokal hasil Process dapat dipakai ulang setelah pose rigid terverifikasi. Jika node atau bentuk berubah, perbarui cache yang terdampak. Verifikasi ulang referensi sebelum Apply jika pengguna menghapus, mengganti, mengelompokkan, atau menjalankan Undo/Redo pada objek.
- Ukur waktu edit, validasi, pemindahan Design, dan grouping secara terpisah. Bandingkan juga waktu sampai hasil siap produksi agar biaya yang berpindah dari Process ke Finishing terlihat.

## Pemeriksaan dan keputusan pengguna

| Kapan | Pemeriksaan yang direncanakan |
| --- | --- |
| Saat dragging | Bounding box ringan sebagai opsi. Mode ini dapat dimatikan jika komunikasi dengan CorelDRAW mengganggu respons edit. |
| Setelah edit | Jika susunan awal sudah tervalidasi, periksa instance yang berubah terhadap tetangga, termasuk sesama instance yang berubah. Perbarui temuan lama dan periksa aturan area atau mark yang terdampak. Jika snapshot sudah tidak dapat dipercaya, baca ulang geometri yang diperlukan. |
| Sebelum Refill | Validasi bagian yang terlibat dalam penambahan dan pergeseran lokal menurut kontrak Refill. |
| Sebelum Apply Finishing | Periksa pose akhir aktual atau pose yang direncanakan untuk Design yang belum mengikuti proxy. Ringkas collision, gap minimum, pelanggaran batas area, dan mark yang berlaku. |

| Tingkat temuan | Contoh | Dampak pada Apply |
| --- | --- | --- |
| `Information` | Perubahan utilisasi area. | Tampil sebagai informasi dan tidak memerlukan konfirmasi. |
| `Warning` | Collision, gap minimum, batas area, atau mark. | Pengguna dapat memperbaiki atau melanjutkan dengan konfirmasi. |
| `Blocking Error` | Referensi tidak valid, relasi hilang atau ambigu, atau transformasi gagal. | Hentikan Apply sampai masalah diselesaikan. |

Untuk warning, pengguna memilih salah satu tindakan berikut.

- **Koreksi manual.** Kembali ke draft dan tandai posisi bermasalah.
- **Koreksi otomatis.** Coba perbaikan lokal pada objek bermasalah dan tetangga yang perlu digeser. Pertahankan bagian susunan lain, lalu periksa ulang hasil. Perhitungan ulang penuh menjadi opsi terpisah.
- **Lanjutkan dengan peringatan.** Pertahankan penempatan pilihan pengguna dan catat warning yang dikonfirmasi sebagai pengecualian. Jika ada blocking error, draft tetap memerlukan koreksi.

## Fase implementasi

| Fase | Sasaran | Kriteria awal |
| --- | --- | --- |
| 1 · Pemisahan Process–Finishing | Pisahkan penempatan dan grouping pada builder. | Finishing langsung setelah Process menghasilkan susunan, hierarki, layer, Z-order, dan alokasi Cut yang setara dengan hasil saat ini. |
| 2 · Pelacakan draft dan relasi | Tetapkan identitas, pose, dan metadata untuk rekonstruksi grup. | Standalone, Design/Cut satu-per-satu, dan template Cut bersama antar area atau container dapat dikenali dan dipetakan ulang. |
| 3 · Edit manual | Baca perubahan aktual dan sinkronkan pose akhir. | Uji translasi dan rotasi dengan pivot berbeda, pembatalan, kegagalan parsial, serta Undo/Redo terpisah untuk Process dan Finishing. Usulan awalnya satu langkah Undo untuk Apply Finishing. |
| 4 · Validasi dan resolusi | Terapkan tingkat temuan, koreksi lokal, dan override warning. | Uji koreksi dan validasi ulang, snapshot kedaluwarsa saat Apply, blocking error, serta pencegahan Apply ganda. |
| 5 · Edit ringan | Tambahkan proxy, sinkronisasi tertunda, dan validasi inkremental. | Uji kesetaraan hasil dan waktu sampai output siap produksi pada pasangan dengan banyak Design kompleks. |
| 6 · Integrasi Refill dan Optimize | Gunakan `Editable Draft` terbaru sebagai input dalam alur Finishing. | Uji pembaruan draft dan relasi setelah Refill atau Optimize. Tetapkan perilaku Periksa Susunan dan pembaruan laporan produksi. |

Keputusan terbuka mencakup target Finishing (job aktif atau selection), umur draft setelah form atau dokumen ditutup, bentuk proxy, operasi edit yang didukung (duplikasi, hapus, edit node, dan regroup), cara pemisahan relasi Cut bersama, serta kapan grup akhir dianggap siap produksi.

## Tindak lanjut AutomatonStudio

`config_state` menjadi usulan lanjutan untuk Studio. Simpan `BestValidatedState` untuk susunan terbaik yang memenuhi semua constraint aktif dan `UserPreferredState` untuk pilihan pengguna, termasuk override. Bila relevan, rekam delta antara susunan planner dan hasil koreksi beserta konteks constraint. Riwayat itu dapat dipakai untuk analisis statistik sebelum mempertimbangkan adaptasi heuristik. Susunan dengan override tetap tercatat sebagai preferensi pada konteksnya.
