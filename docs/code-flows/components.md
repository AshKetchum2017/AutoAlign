# Indeks komponen AutoAlign

Cari nama yang muncul di VBE atau log pada kolom **Komponen**. Kolom **Relasi utama** menunjukkan pemanggil, pemilik data, atau komponen yang menerima hasilnya. Untuk menelusuri satu operasi dari awal hingga selesai, buka [peta alur](index.md).

## Form utama, sesi, dan pendaftaran objek

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AutoAlignMenu](../../src/forms/AutoAlignMenu.vba) | Menangani tombol, input, progres, dan dialog. Tombol Process beralih ke Finalize ketika draft aktif. | Meneruskan perintah ke `AAPresenter` dan menerima pembaruan dari `AAProgress` melalui `AAProgressRender`. |
| [AAPresenter](../../src/classes/AAPresenter.cls) | Menyimpan daftar Objects, pengaturan sesi, dan engine yang mengelola draft aktif. | Menghubungkan form ke `AAObjectStore`, `AAProcessEngine`, `AAOptimizeEngine`, dan `AAInspectionEngine`. |
| [AAObjectStore](../../src/classes/AAObjectStore.cls) | Mencatat dokumen dan halaman sumber, identitas Design/Cut Line, pasangan, Quantity, dan pilihan rotasi per Design. | `AAPresenter` mendaftarkan seleksi. `AAProcessEngine` membaca pemetaan melalui `BuildProcessPairing`. |
| [MRTargetBridge](../../src/modules/MRTargetBridge.bas) | Membuka form dari antrean MacroRunner melalui `OpenMacro`. | Menghubungkan form ke runner melalui `MRBindRunner` agar form dapat mengirim callback. |
| `src/wizard/AutoAlignWizard.bas` | Titik masuk lokal untuk membuka form langsung dari CorelDRAW. File ini diabaikan Git. | `AutoAlignWizard` memanggil `AutoAlignMenu.Show vbModeless`. |

## Pengaturan area dan preset

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AASettings](../../src/classes/AASettings.cls) | Menentukan dimensi, gap, batas, dan posisi area efektif untuk satu operasi. | Memadukan input form, default model, `AAJobPreset`, dan `AACustomArea`. Process, Optimize, dan pemeriksaan membaca hasilnya. |
| [AADefaultPreferences](../../src/classes/AADefaultPreferences.cls) | Membaca dan menyimpan default area dan gap per model di registry. | `DefaultSettings` mengubah nilainya. `AASettings` membaca default dan `AAJobPreset` memakai parser angka tersimpannya. |
| [DefaultSettings](../../src/forms/DefaultSettings.vba) | Mengedit default model melalui dialog pengaturan. | Dibuka dari `AutoAlignMenu` dan menyimpan pilihan melalui `AADefaultPreferences`. |
| [AACustomArea](../../src/classes/AACustomArea.cls) | Menyimpan margin, geometri zona terlarang, dan pilihan menghindarkan Design dari zona pada dokumen dan halaman terkait. | `CustomMarginSettings` mengedit profil. `AASettings.ApplyCustomArea` menerapkannya. |
| [CustomMarginSettings](../../src/forms/CustomMarginSettings.vba) | Mengedit margin dan mengambil zona terlarang dari seleksi di lembar kerja. | Mengedit salinan kerja `AACustomArea` dan mengembalikan pilihan ke `AutoAlignMenu` saat diterapkan. |
| [AAJobPreset](../../src/classes/AAJobPreset.cls) | Menangkap, memvalidasi, dan melakukan serialisasi nilai preset pekerjaan, termasuk mode, area, gap, dan margin Custom. | `AAJobPresetStore` menyimpan representasinya. `AutoAlignMenu` menerapkan nilai preset ke pengaturan pekerjaan. |
| [AAJobPresetStore](../../src/classes/AAJobPresetStore.cls) | Mengelola daftar, isi, dan penghapusan preset bernama di registry. | `JobPresets` memakai store untuk membaca dan menyimpan `AAJobPreset`. |
| [JobPresets](../../src/forms/JobPresets.vba) | Menampilkan dan mengelola preset pekerjaan bernama. | Memakai `AAJobPresetStore` untuk penyimpanan serta `AutoAlignMenu` untuk mengambil atau menerapkan pengaturan. |

## Planner, Quantity, dan penempatan

Urutan di bawah mengikuti data dari bentuk sumber sampai rencana per kontainer. Alasan pemilihan pola dan strategi refill dibahas di [referensi perencanaan susunan](../algorithm-references.md#perencanaan-susunan).

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AAModel](../../src/classes/AAModel.cls) | Menyiapkan geometri Design/Cut, batas rotasi, langkah penempatan, dan cache orientasi untuk satu sumber. | Dibangun saat Process. Planner meminta `AARotationVariant` dari model saat mencoba orientasi. |
| [AARotationVariant](../../src/classes/AARotationVariant.cls) | Menyediakan geometri, kontur, dan ukuran pada satu orientasi. | Disimpan oleh `AAModel`. Planner memakai `MakePlacement` untuk membuat slot pada posisi tertentu. |
| [AAPlacement](../../src/classes/AAPlacement.cls) | Mewakili satu slot, termasuk sumber Design/Cut, posisi, orientasi, area, dan penggunaan template Cut bersama. | Disimpan dalam `AALayoutPlan`. `HasClearance` memeriksa jarak terhadap placement lain. |
| [AALayoutPlan](../../src/classes/AALayoutPlan.cls) | Mengumpulkan placement dan menyediakan jumlah objek serta area untuk membandingkan hasil trial. | Planner menghasilkan plan. `AAProcessEngine` meneruskannya ke `AAResultBuilder`. |
| [AAPlanner](../../src/classes/AAPlanner.cls) | Membentuk kandidat Minimum, membandingkan pola, dan menghitung zona terlarang serta pergeseran susunan terhadap mark. | `AAProcessEngine` dan planner Quantity memakai jalur ini. `BuildMedium` melibatkan `AAMediumPlanner`. |
| [AAMediumPlanner](../../src/classes/AAMediumPlanner.cls) | Mencoba pola dan orientasi, menyempurnakan kandidat, serta mengisi ruang tersisa untuk Medium. | Dipakai oleh `AAPlanner` dan `AAQuantityPlanner`. Memakai `AAOccupiedIndex` untuk mencari tetangga. |
| [AAQuantityFlow](../../src/classes/AAQuantityFlow.cls) | Mengatur pembagian antarkelompok, penerusan sisa, dan pengisian sesuai token kelompok atau modifier Quantity. | Meminta trial satu kontainer melalui `AAQuantityPlanner.BuildAllocatedGroup`. |
| [AAQuantityPlanner](../../src/classes/AAQuantityPlanner.cls) | Menguji kuota yang muat dalam satu kontainer dan memakai kembali hasil trial selama Process. | Melayani `AAProcessEngine` dan `AAQuantityFlow` dengan kandidat dari planner Minimum atau Medium. |

## Geometri dan pencarian tetangga

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AAGeometry](../../src/classes/AAGeometry.cls) | Mengambil bentuk sumber, mentransformasikan geometri, serta memeriksa batas dan overlap. | `AAModel` memakai geometri ini sebagai acuan bentuk. `AAContour` mengambil kurvanya untuk pemeriksaan gap. |
| [AAContour](../../src/classes/AAContour.cls) | Mengubah kurva Bézier menjadi segmen dan menghitung jarak antarkontur. | `AARotationVariant` menyiapkan kontur per orientasi. Pemeriksaan clearance pada placement memakai hasilnya. |
| [AAOccupiedIndex](../../src/classes/AAOccupiedIndex.cls) | Mengindeks placement dalam grid agar pencarian calon tetangga cukup memeriksa area sekitar. | Dipakai oleh planner Medium, validasi draft, Optimize, dan pemeriksaan susunan sebelum uji geometri terperinci. |

## Process, draft, Finalize, dan hasil produksi

Untuk urutan pembuatan draft, peringatan, Apply, grouping, dan pemulihan, lihat [Process → Finalize](process-finalize.md).

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AAProcessEngine](../../src/classes/AAProcessEngine.cls) | Memegang dokumen, pengaturan, dan rencana sepanjang Process, Undo Process, dan Finalize. | Dipertahankan oleh `AAPresenter` selama draft aktif. Memanggil planner, `AADraftValidation`, dan `AAResultBuilder`. |
| [AAResultBuilder](../../src/classes/AAResultBuilder.cls) | Membuat objek perwakilan di draft, menghubungkannya ke sumber, lalu menerapkan posisi, rotasi, duplikat, dan grouping di dokumen produksi. | Dipanggil oleh `AAProcessEngine`. Memakai `AADraftCatalog` untuk identitas katalog, `AADraftOutline` untuk bentuk, dan `AAGroupBucket` untuk grouping. |
| [AADraftCatalog](../../src/classes/AADraftCatalog.cls) | Membuat thumbnail Design di samping kanvas dan mencatat identitas setiap item katalog. | `AAResultBuilder` memakai pemetaan thumbnail untuk Lihat Pasangan dan untuk mengenali item katalog saat membaca draft. |
| [AADraftOutline](../../src/classes/AADraftOutline.cls) | Menyimpan bentuk awal kontur dan membandingkan subpath, node, serta control point setelah memperhitungkan translasi dan rotasi. | `AAResultBuilder` memakai `Capture` dan `Matches` untuk mendeteksi edit bentuk sebelum Apply. |
| [AADraftValidation](../../src/classes/AADraftValidation.cls) | Memeriksa batas area, mark, dan jarak ke tetangga pada posisi yang akan diterapkan. | `AAProcessEngine.FinalizeDraft` meminta pemeriksaan dan dapat memanggil `SelectFirstWarning` agar operator menemukan objek terkait. |
| [AAGroupBucket](../../src/classes/AAGroupBucket.cls) | Mengumpulkan hasil per area, sumber, peran, dan layer, lalu membentuk grup dan mengatur urutan anggotanya. | `AAResultBuilder` mengisi bucket. `Finish` memakai pengurutan posisi dari `AAAlgorithm` bila diperlukan. |
| [AAProductionReport](../../src/classes/AAProductionReport.cls) | Menyimpan hitungan Design, Cut Line fisik, dan area untuk ringkasan produksi. | Diisi oleh `AAResultBuilder` dan tersedia melalui `AAProcessEngine.ProductionReport` untuk ditampilkan. |
| [ProductionSummary](../../src/forms/ProductionSummary.vba) | Menampilkan jumlah hasil per area dan sumber serta menyalin ringkasan ke clipboard. | `AutoAlignMenu` membuka form dengan data dari `AAProductionReport`. |

## Optimize dan pemeriksaan susunan

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AAOptimizeEngine](../../src/classes/AAOptimizeEngine.cls) | Membaca susunan yang sudah ada, memilih jalur Optimize, memvalidasi hasil, dan menerapkan pergeseran. | Dipanggil oleh `AAPresenter`. Memakai `AAOptimizeMinimum` untuk alignment Minimum dan mengatur pemadatan Medium pada `AAOptimizeLayout`. |
| [AAOptimizeLayout](../../src/classes/AAOptimizeLayout.cls) | Menyimpan geometri dan posisi satu kontainer, menguji perpindahan, serta menerapkan atau memulihkan posisi objek. | `AAOptimizeEngine` dan `AAOptimizeMinimum` memakai konteks ini untuk menguji gap, mark, dan batas. |
| [AAOptimizeMinimum](../../src/classes/AAOptimizeMinimum.cls) | Mengenali baris dan kolom berdasarkan objek acuan, lalu mencoba menyelaraskan anggotanya. | `AAOptimizeEngine` memanggil `Align`. Posisi kandidat diuji melalui `AAOptimizeLayout`. |
| [AAInspectionEngine](../../src/classes/AAInspectionEngine.cls) | Memeriksa kelompok yang terdaftar, pasangan Cut, gap, mark, dan batas pada susunan yang ada. | `AAPresenter.CheckLayout` menjalankan pemeriksaan. Temuan dikumpulkan dalam `AAInspectionReport`. |
| [AAInspectionReport](../../src/classes/AAInspectionReport.cls) | Mengumpulkan temuan, merangkum cakupan pemeriksaan, dan memilih objek terkait di dokumen serta halaman asal. | Menyimpan `AAInspectionIssue`. Form `InspectionResults` meminta pemilihan objek melalui `SelectIssue`. |
| [AAInspectionIssue](../../src/classes/AAInspectionIssue.cls) | Mewakili satu temuan berisi kategori, area, ID objek, dan detail. | Dibuat oleh `AAInspectionReport` dan dibaca oleh `InspectionResults` untuk menampilkan temuan. |
| [InspectionResults](../../src/forms/InspectionResults.vba) | Menampilkan daftar dan detail temuan serta menyediakan tombol Pilih Objek. | Dibuka oleh `AutoAlignMenu` dengan `AAInspectionReport` hasil pemeriksaan. |

## Pengurutan, progres, dan diagnostik

| Komponen | Tanggung jawab | Relasi utama |
| --- | --- | --- |
| [AAAlgorithm](../../src/modules/AAAlgorithm.bas) | Menyediakan konstanta bersama, pilihan rotasi, pengurutan baris, serta aturan layer dan Z-order. | `AAObjectStore` memakai urutan posisi saat mendaftar objek. `AAGroupBucket` dan `AAResultBuilder` memakai aturan pengurutan saat membentuk hasil. |
| [AAProgress](../../src/modules/AAProgress.bas) | Mengelola progres, permintaan Cancel, dan penguncian sementara jendela dokumen. | Engine dan planner melaporkan tahap atau memeriksa Cancel. Module memperbarui form melalui `AAProgressRender`. |
| [AADebug](../../src/modules/AADebug.bas) | Menulis diagnostik opsional dan mengumpulkan metrik waktu, trial, serta strategi refill. | Engine dan planner mengirim kejadian ke module ini. Detail keluaran diatur melalui [mode debug](../../README.md#debug-opsional). |
| [AAExperimentLog](../../src/modules/AAExperimentLog.bas) | Menulis ID pekerjaan, waktu, dan status Process/Finalize ke TSV secara independen dari mode debug. | `AAProcessEngine` mencatat tahapan pekerjaan dengan ID yang sama. Lihat [log eksperimen](../../README.md#log-eksperimen). |
| [AAGapBenchmark](../../src/modules/AAGapBenchmark.bas) | Membandingkan dua rumus jarak segmen dengan data sintetis untuk menilai biaya perhitungan gap. | Pengembang menjalankan `AADebugBenchmarkGap` dari Immediate Window. Module memeriksa `AAProgressRunning` sebelum mulai. |
