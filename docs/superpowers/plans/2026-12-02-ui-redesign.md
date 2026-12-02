# Redesign UI/UX Timesheet Attendance Tool — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [x]`) syntax for tracking.

**Goal:** Mengganti UI WinForms lama dengan aplikasi WPF bertema terang/gelap yang dinamis (drop zone, segmented mode, progress determinate, validasi inline), plus installer dan uninstaller WPF yang konsisten.

**Architecture:** Satu file `TimesheetAttendanceTool.ps1` memuat XAML saat runtime lewat `XamlReader.Parse`, lalu menyambungkan event PowerShell ke kontrol bernama. Logika konversi tetap di tiga worker script terpisah yang dipanggil `powershell.exe` lewat `AsyncProcessRunner`. Installer/uninstaller ditulis ulang sebagai C# WPF code-only karena `csc.exe` tidak bisa mengompilasi XAML.

**Tech Stack:** PowerShell 5.1, WPF (.NET 4.8), C# untuk `AsyncProcessRunner` + installer, `csc.exe`, `ps2exe` untuk app exe.

**Spec:** `docs/superpowers/specs/2026-12-02-ui-redesign-design.md`

## Global Constraints

- Runtime PowerShell 5.1 (.NET 4.8). Tidak boleh memakai sintaks PowerShell 7 (`??`, `?.`, `-Parallel`).
- `Set-StrictMode -Version Latest` tetap aktif di semua script.
- UI thread tidak boleh diblokir: worker tetap proses terpisah + polling `DoEvents`.
- Excel COM tetap satu-satunya cara baca/tulis workbook.
- Versi produk: `1.0.2`.
- Warna dan radius persis mengikuti tabel token di spec §5.1.
- Semua event handler PowerShell memakai `Add_<Event>` dan variabel `$script:`.
- Setiap field wajib punya label terlihat; tidak ada placeholder-only label.
- Tidak ada `MessageBox` untuk validasi; hanya banner inline dan state error per field.

## Review Focus

- **Source .xls rusak atau bukan workbook timesheet** → worker melempar error; UI harus menampilkan banner error berisi pesan asli dan tombol `Lihat log`, bukan crash atau dialog kosong.
- **NIK tidak ada di source** saat mode Single → chip `⚠ NIK tidak ditemukan`, tombol Convert disabled, dan fokus pindah ke field NIK.
- **User menekan Batal di tengah proses** → worker berhenti di batas karyawan, tidak ada `EXCEL.EXE` yatim, file output setengah jadi dihapus, banner `Dibatalkan · n dari m selesai`.
- **File output sedang dibuka di Excel** → pesan error dari worker ditampilkan utuh dengan saran menutup file, bukan "Convert gagal" generik.
- **Path dengan spasi / karakter non-ASCII** (mis. `D:\Data HR\Tsheet Okt.xls`) → argumen worker dan path output tetap benar.

---

### Task 1: Worker scripts — progress + pembatalan

**Files:**
- Modify: `dist/TimesheetAttendanceTool/scripts/convert-timesheet-upload-batch.ps1`
- Modify: `dist/TimesheetAttendanceTool/scripts/convert-timesheet-upload.ps1`
- Modify: `dist/TimesheetAttendanceTool/scripts/list-timesheet-employees.ps1`

**Interfaces:**
- Produces: baris stdout `PROGRESS: <done>/<total>` dan parameter opsional `-StopFile <path>` pada ketiga worker.

- [x] **Step 1:** Tambah `[string]$StopFile = ''` ke blok `param` batch, single, dan list.
- [x] **Step 2:** Di batch, di awal loop `foreach ($block in $blocks)`, emit `PROGRESS: $employeeIndex/$($blocks.Count)` dan `break` bila `$StopFile` ada dan `Test-Path -LiteralPath $StopFile`; set `$script:Cancelled = $true` dan `$processedCount = $employeeIndex - 1`.
- [x] **Step 3:** Di batch, emit `PROGRESS: 100` sebelum `STATUS: Batch convert selesai`; di blok `finally`, hapus file per-karyawan yang sudah dibuat bila `$Cancelled`.
- [x] **Step 4:** Di single, emit `PROGRESS: 20` setelah copy template, `40` setelah workbook dibuka, `70` setelah baris disusun, `90` sebelum simpan, `100` sebelum `STATUS: Convert selesai`; cek stop sebelum menulis dan hapus output bila dibatalkan.
- [x] **Step 5:** Di list, emit `PROGRESS: 50` setelah struktur workbook dibaca dan `PROGRESS: 100` sebelum `STATUS: Preview selesai`.
- [x] **Step 6:** Verifikasi: `powershell -NoProfile -ExecutionPolicy Bypass -File dist\TimesheetAttendanceTool\scripts\list-timesheet-employees.ps1 -SourcePath <file.xls>` mencetak baris `PROGRESS:` tanpa error parser.

### Task 2: Jendela utama WPF

**Files:**
- Modify (tulis ulang): `dist/TimesheetAttendanceTool/TimesheetAttendanceTool.ps1`

**Interfaces:**
- Consumes: `PROGRESS:`/`STATUS:` dari Task 1; `AsyncProcessRunner` (dipertahankan, ditambah `Kill()`).
- Produces: `Show-MainWindow` (implisit, script top-level), `$script:UserState`, `$script:Config`.

- [x] **Step 1:** Ganti blok `$form = New-Object ...` sampai `[void]$form.ShowDialog()` dengan XAML jendela + pemuatan tema.
- [x] **Step 2:** Implement `New-ThemeDictionary -Name Light|Dark` yang mengembalikan `ResourceDictionary` berisi 14 brush token; `Set-AppTheme -Name` menukar entri `MergedDictionaries[0]`.
- [x] **Step 3:** Implement drop zone generik `Initialize-DropZone -Border -Kind Source|Template -Filter` (klik → dialog, `DragOver` → border primary, `Drop` → validasi ekstensi).
- [x] **Step 4:** Implement segmented mode: 4 `ToggleButton`, `Update-ModeUi` baru yang mengatur `Visibility` panel NIK/Output File/Output Dir + teks hint.
- [x] **Step 5:** Implement validasi inline: `Test-FormState` mengembalikan daftar error per field; `Convert` disabled selama error; fokus ke field pertama yang salah.
- [x] **Step 6:** Implement run pipeline: `Start-Run -Kind Convert|Preview` membuat stop file, menjalankan worker, mem-parse `PROGRESS:`, memperbarui `ProgressBar`, menampilkan banner hasil, menulis log ke `%LocalAppData%\TimesheetAttendanceTool\logs\yyyy-MM-dd.log`.
- [x] **Step 7:** Implement dialog Info dan Preview sebagai `Window` WPF terpisah dengan token yang sama; Preview memakai `DataGrid` + search box.
- [x] **Step 8:** Implement `$SelfTest` yang memuat XAML tanpa menampilkan jendela dan mencetak `SelfTest OK`.
- [x] **Step 9:** Verifikasi: `powershell -NoProfile -ExecutionPolicy Bypass -File dist\TimesheetAttendanceTool\TimesheetAttendanceTool.ps1 -SelfTest` → `SelfTest OK`; lalu jalankan aplikasi, ambil screenshot, cek kedua tema.

### Task 3: Installer & uninstaller WPF

**Files:**
- Modify (tulis ulang): `InstallerPackageStub.cs`
- Modify (tulis ulang): `UninstallerStub.cs`

**Interfaces:**
- Consumes: resource `PayloadToolExe`, `PayloadToolScript`, `PayloadContext`, `PayloadGuide`, `PayloadSingleConvertScript`, `PayloadBatchConvertScript`, `PayloadPreviewScript`, `PayloadUninstallerExe` (nama tidak berubah).
- Produces: `Program.Main` → `InstallerForm.Run()`, exit code 0/1.

- [x] **Step 1:** Tulis `InstallerForm` WPF code-only: window 760×520 tanpa chrome OS, header, 3 panel (welcome/install/finish), footer dengan 3 tombol.
- [x] **Step 2:** Implement `Install()`: ekstrak payload (0–70%), shortcut (70–85%), registry (85–95%), verifikasi (95–100%), dengan `IProgress<int>` ke `ProgressBar` dan label per langkah.
- [x] **Step 3:** Implement penulisan `context.json` hanya bila belum ada, dan tulis `user-state.json` default di `%LocalAppData%` bila belum ada.
- [x] **Step 4:** Tulis ulang uninstaller WPF: konfirmasi, hapus file/shortcut/registry, progress singkat.
- [x] **Step 5:** Verifikasi: `csc.exe` mengompilasi kedua file tanpa warning error; jalankan installer, pasang ke folder temp, cek shortcut + registry, lalu uninstall.

### Task 4: Build pipeline

**Files:**
- Modify: `Build-InstallerPackage.ps1`

**Interfaces:**
- Consumes: `ps2exe` (modul PowerShell Gallery), `csc.exe` .NET Framework 4.8.
- Produces: `release/TimesheetAttendanceTool-Setup-v1.0.2.exe`.

- [x] **Step 1:** Ganti semua default path `C:\Users\RifkyAwalulHuda\...` menjadi turunan `$PSScriptRoot`.
- [x] **Step 2:** Tambah langkah build app exe via `Invoke-ps2exe -inputFile ... -outputFile dist\TimesheetAttendanceTool\TimesheetAttendanceTool.exe -noConsole -sta -iconFile <ico>`; bila modul tidak ada, throw dengan instruksi `Install-Module ps2exe -Scope CurrentUser`.
- [x] **Step 3:** Ambil ikon dari `release/TimesheetAttendanceTool-Setup-v1.0.1.exe`; bila gagal, lanjut tanpa ikon dan tulis peringatan.
- [x] **Step 4:** Tambah referensi `PresentationFramework.dll`, `PresentationCore.dll`, `WindowsBase.dll`, `System.Xaml.dll` saat compile installer dan uninstaller.
- [x] **Step 5:** Set nama output default `release/TimesheetAttendanceTool-Setup-v1.0.2.exe`.
- [x] **Step 6:** Verifikasi: jalankan build end-to-end; hasilkan exe installer; jalankan `TimesheetAttendanceTool.exe -SelfTest`.

### Task 5: Dokumentasi

**Files:**
- Modify: `dist/TimesheetAttendanceTool/TimesheetAttendanceTool-Guide.md`
- Modify: `README.md`

- [x] **Step 1:** Tulis ulang Guide mengikuti alur baru: drop zone, segmented mode, banner hasil, tombol Batal, shortcut, lokasi log.
- [x] **Step 2:** Perbarui README: stack UI WPF, path relatif (bukan `C:\Users\RifkyAwalulHuda\...`), versi 1.0.2, lokasi `user-state.json`, perintah build baru.
- [x] **Step 3:** Verifikasi: tidak ada lagi path absolut laptop developer di README dan Guide.

### Task 6: Verifikasi menyeluruh

- [x] **Step 1:** Jalankan `-SelfTest` untuk app dan exe hasil build.
- [x] **Step 2:** Jalankan alur nyata dengan file timesheet contoh: Preview, Single, Per Employee, Batal di tengah proses.
- [x] **Step 3:** Pastikan tidak ada `EXCEL.EXE` tersisa setelah setiap skenario (`Get-Process EXCEL`).
- [x] **Step 4:** Cek tema terang dan gelap, serta tampilan pada skala 125%.
- [x] **Step 5:** Commit.
