# timesheet-attendance-tool
Tool for Reformating Timesheet to Spissy Template

# Timesheet Attendance Tool Full Context

## Ringkasan

Tool ini adalah aplikasi lokal/offline untuk mengubah workbook timesheet Sankyu ke format upload attendance template Spissy.

Fungsi utamanya:
- membaca file source timesheet `.xls` atau `.xlsx`
- membaca template upload `.xlsx`
- mengubah data tanggal dan jam menjadi format `Tanggal Jam (dd/MM/yyyy HH:mm)`
- menyimpan kolom tanggal-jam sebagai `Text`, bukan serial date Excel
- mendukung mode satu karyawan, gabungan semua karyawan, file per karyawan, atau keduanya
- hanya memproses sheet yang terlihat; sheet berstatus Hidden atau VeryHidden dilewati

Project ini dibangun terutama dengan:
- `PowerShell` + `WPF` untuk GUI utama dan logika integrasi
- `Excel COM Automation` untuk baca/tulis workbook Excel
- `C# WPF` untuk membuat installer wizard dan uninstaller
- `ps2exe` untuk membungkus script PowerShell menjadi `TimesheetAttendanceTool.exe`

---

## Tujuan Bisnis

Tool ini dipakai untuk kebutuhan internal PT. Sankyu Indonesia agar proses reformat timesheet ke template attendance upload lebih cepat, konsisten, dan tidak manual.

Manfaat utama:
- mengurangi edit manual Excel
- menjaga format output tetap konsisten
- mempercepat proses bulanan
- menyediakan packaging lokal yang bisa didistribusikan ke user internal

---

## Lokasi File Penting

### Root Project

- [Build-InstallerPackage.ps1](Build-InstallerPackage.ps1)
- [InstallerPackageStub.cs](InstallerPackageStub.cs)
- [UninstallerStub.cs](UninstallerStub.cs)
- [TimesheetAttendanceTool-Full-Context.md](TimesheetAttendanceTool-Full-Context.md)
- [docs/superpowers/specs/2026-12-02-ui-redesign-design.md](docs/superpowers/specs/2026-12-02-ui-redesign-design.md)
- [docs/superpowers/plans/2026-12-02-ui-redesign.md](docs/superpowers/plans/2026-12-02-ui-redesign.md)

### App Publish Folder

- [TimesheetAttendanceTool.exe](dist/TimesheetAttendanceTool/TimesheetAttendanceTool.exe)
- [TimesheetAttendanceTool.ps1](dist/TimesheetAttendanceTool/TimesheetAttendanceTool.ps1)
- [TimesheetAttendanceTool.context.json](dist/TimesheetAttendanceTool/TimesheetAttendanceTool.context.json)
- [TimesheetAttendanceTool-Guide.md](dist/TimesheetAttendanceTool/TimesheetAttendanceTool-Guide.md)

### Helper Scripts Yang Dibundel ke App

- [convert-timesheet-upload.ps1](dist/TimesheetAttendanceTool/scripts/convert-timesheet-upload.ps1)
- [convert-timesheet-upload-batch.ps1](dist/TimesheetAttendanceTool/scripts/convert-timesheet-upload-batch.ps1)
- [list-timesheet-employees.ps1](dist/TimesheetAttendanceTool/scripts/list-timesheet-employees.ps1)

### Release

- [TimesheetAttendanceTool-Setup-v1.0.2.exe](release/TimesheetAttendanceTool-Setup-v1.0.2.exe)

---

## Arsitektur Tool

Tool ini terdiri dari 3 lapisan utama:

1. GUI App
   File utama:
   [TimesheetAttendanceTool.ps1](dist/TimesheetAttendanceTool/TimesheetAttendanceTool.ps1)

2. Worker Scripts
   Menjalankan proses preview dan convert:
   - single employee
   - batch combined
   - batch per employee
   - list employee preview

3. Installer / Uninstaller
   Dibuat dalam C# WPF:
   - [InstallerPackageStub.cs](InstallerPackageStub.cs)
   - [UninstallerStub.cs](UninstallerStub.cs)

---

## Cara Kerja Aplikasi

### GUI Utama

GUI utama dijalankan melalui:
- `TimesheetAttendanceTool.exe`
- yang menjalankan `TimesheetAttendanceTool.ps1`

GUI ini memakai:
- `WPF` (XAML dimuat lewat `XamlReader`)
- tema terang/gelap dengan token warna di resource dictionary
- worker process async berbasis `powershell.exe`

### Worker Script

GUI tidak melakukan semua proses convert langsung di thread utama. Sebaliknya:
- GUI membuat request
- GUI menjalankan worker script terpisah via `powershell.exe`
- worker mengirim status lewat dua jenis baris output:
  - `STATUS: <teks>` untuk tahap yang sedang dikerjakan
  - `PROGRESS: <selesai>/<total>` untuk posisi progress bar
- GUI membaca baris tersebut, memperbarui status dan progress bar sungguhan
- output lain ditampilkan di panel log

Tujuannya:
- UI tidak freeze
- progress/status bisa tampil real-time
- logic convert tetap modular

### Excel Processing

Worker script memakai:
- `New-Object -ComObject Excel.Application`
- `Workbooks.Open(...)`

Artinya tool ini bergantung pada `Microsoft Excel desktop` yang benar-benar terpasang di komputer.

---

## Fitur yang Sudah Ada

### 1. Mode Convert

Mode yang tersedia di GUI (segmented control dengan label Indonesia):
- `Satu` (`Single Employee`)
- `Gabung` (`Combined`)
- `Per Karyawan` (`Per Employee`)
- `Keduanya` (`Both`)

Penjelasan:
- `Satu`: convert hanya 1 NIK
- `Gabung`: semua employee digabung ke satu workbook output
- `Per Karyawan`: satu file output per karyawan
- `Keduanya`: membuat combined output dan per-employee output sekaligus

### 2. Preview Employee List

Fungsi ini membaca daftar employee dari source timesheet sebelum convert.

Data yang ditampilkan:
- NIK
- Name
- Period
- Sheet

### 3. Status dan Progress

GUI memiliki:
- status teks per tahap (`Membaca source`, `Menulis <NIK>`, dan seterusnya)
- progress bar determinate yang mengikuti `PROGRESS:` dari worker
- persentase di samping progress bar
- tombol `Membatalkan` selama proses berjalan
- panel log yang bisa dibuka/tutup dan disalin

### 4. Skip Empty Dates

Checkbox:
- `Lewati tanggal kosong di source timesheet`

Behavior:
- jika dicentang: tanggal yang `IN` dan `OUT` kosong tidak dimasukkan ke output
- jika tidak dicentang: tanggal kosong diisi `00:00`

### 5. Auto Name by NIK

Pada mode `Satu`:
- input wajib hanya `NIK`
- nama karyawan muncul otomatis di chip di samping kolom NIK
- lookup nama diambil dari source timesheet saat fokus pindah dari kolom NIK

### 6. Application Info

Terdapat tombol `Info` di header GUI (atau tekan `F1`).

Isi info:
- Company: PT. Sankyu Indonesia
- Product: Timesheet Re Formatter to Spissy Template
- Version
- Description/support contacts

### 7. Tema dan Riwayat File

- Tombol tema di header mengganti terang/gelap seketika
- Riwayat file source dan template disimpan dan bisa dipakai ulang dengan satu klik
- Ukuran dan posisi jendela terakhir dipulihkan saat aplikasi dibuka lagi

---

## Aturan Transformasi Data

### Sumber Data

Sumber timesheet berbentuk blok employee dengan pola umum:
- `NAME`
- `NIK`
- `PERIOD`
- tabel harian berisi `DATE`, `IN`, `OUT`, `SHIFT`

### Target Output

Template target adalah workbook upload attendance.

Kolom utama:
- `Tanggal Jam (dd/MM/yyyy HH:mm)`
- `NIK`

### Rule Penting

1. Kolom `Tanggal Jam` disimpan sebagai `Text`
2. Format datetime output: `dd/MM/yyyy HH:mm`
3. Jika hari kosong dan skip tidak aktif:
   - tulis `00:00`
4. Jika `OUT` punya offset next day:
   - offset hari tetap dihormati
5. Template workbook dipakai sebagai base workbook, bukan sumber jam kerja

---

## Dependency dan Requirement

### Wajib di Perangkat User

1. Windows
2. Microsoft Excel desktop terinstall
3. PowerShell Windows bawaan

### Tidak Perlu

User tidak perlu:
- internet
- Python
- Git
- Visual Studio

### Catatan Penting

Tanpa `Microsoft Excel desktop`, fitur preview dan convert tidak akan bekerja karena logika worker memakai COM automation Excel.

---

## Struktur Installer

### Installer Wizard

Installer dibuat agar user cukup double-click file setup.

Flow:
- Welcome
- Review tujuan instalasi
- Progress instalasi
- Finish

Fitur installer:
- pilih folder install custom
- copy file app dan helper scripts
- buat shortcut Desktop
- buat shortcut Start Menu
- tawarkan launch app setelah install
- tema installer mengikuti tema aplikasi terakhir (bila ada)

### Uninstaller

Installer juga membuat:
- `TimesheetAttendanceToolUninstall.exe`

Lalu mendaftarkan entry uninstall ke registry user:
- `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool`

Entry ini dipakai agar aplikasi muncul di:
- Windows Apps / Programs

Uninstaller punya opsi menghapus pengaturan dan riwayat file sekaligus.

### Icon

Logo aplikasi disimpan sebagai aset sumber di folder `assets\`:

| File | Dipakai untuk |
| --- | --- |
| `assets\TimesheetAttendanceTool-1024.png` | master logo 1024px (sumber) |
| `assets\TimesheetAttendanceTool-logo.png` | logo 128px di header jendela aplikasi |
| `assets\TimesheetAttendanceTool.ico` | icon EXE, shortcut desktop, Start Menu, dan installer (16–256px) |

Build script otomatis menyalin kedua file ke `dist\TimesheetAttendanceTool\` dan
membundelkannya ke installer, jadi icon tetap muncul setelah instalasi di perangkat
lain. Shortcut memakai `TimesheetAttendanceTool.ico` langsung agar tajam di semua
ukuran; bila file itu tidak ada, shortcut jatuh ke icon bawaan EXE.

Catatan: decoder WPF tidak bisa membaca frame `.ico` yang dikompres PNG, jadi logo
di dalam aplikasi memakai `.png`, sedangkan `.ico` khusus untuk shell Windows.

Untuk membuat ulang `.ico` dari master PNG, generate frame 16/20/24/32/40/48/64/128/256
lalu bungkus sebagai ICO (format PNG-in-ICO).

---

## Issue Penting Yang Pernah Terjadi

Berikut rangkuman issue utama selama pengembangan:

### 1. UI `Not Responding`

Penyebab:
- proses worker memblokir UI thread

Perbaikan:
- pindah ke runner async berbasis process terpisah
- polling output dan error tanpa memblokir UI

### 2. Progress Bar Tidak Terlihat

Penyebab:
- renderer `ProgressBar` native WinForms tidak konsisten di mesin tertentu

Perbaikan:
- diganti ke indicator progress custom berbasis panel/timer

### 3. Error Runspace Saat BackgroundWorker

Penyebab:
- event berjalan tanpa runspace PowerShell yang valid

Perbaikan:
- tidak lagi mengandalkan script block worker di thread UI
- diganti ke `powershell.exe` child process

### 4. Boolean Switch `SkipEmptyDates`

Penyebab:
- GUI sempat mengirim `-SkipEmptyDates True`
- worker mendefinisikan parameter sebagai `[switch]`

Perbaikan:
- boolean switch hanya dikirim jika `true`

### 5. Installer Missing Resource

Penyebab:
- build installer sempat hanya membundel sebagian resource
- response file compiler salah ditulis

Perbaikan:
- build script diubah agar resource ditulis satu per satu secara benar
- semua resource diverifikasi kembali

### 6. Installer Gagal Menulis ke Subfolder `scripts`

Penyebab:
- folder parent belum dibuat sebelum `File.Create()`

Perbaikan:
- `Directory.CreateDirectory(destinationDirectory)` ditambahkan sebelum write file

### 7. App di Perangkat Lain Tidak Jalan

Penyebab:
- app sempat mencari helper scripts di path absolut laptop developer:
  `C:\Users\RifkyAwalulHuda\.codex\...`
- setelah dipindah ke `$PSScriptRoot`, exe hasil `ps2exe` masih gagal karena
  `$PSScriptRoot` dan `$PSCommandPath` kosong saat script dibungkus

Perbaikan:
- path helper script diubah menjadi relatif ke folder install, dengan fallback
  ke folder exe (`[System.Reflection.Assembly]::GetEntryAssembly()`) dan
  `[Environment]::ProcessPath` bila `$PSScriptRoot` kosong
- helper scripts dibundel ke folder app dan installer

### 8. UI WinForms Tidak Konsisten di Berbagai Skala DPI

Penyebab:
- kontrol WinForms dengan posisi absolut dan font tetap
- progress bar native tidak tampil di sebagian mesin

Perbaikan:
- GUI utama ditulis ulang memakai WPF: layout Grid/StackPanel, vector icon,
  tema terang/gelap, progress bar determinate, dan penskalaan DPI bawaan WPF

---

## Build dan Packaging

### Build Installer

Script utama build:
[Build-InstallerPackage.ps1](Build-InstallerPackage.ps1)

Tugas script ini:
- build `TimesheetAttendanceTool.exe` dari script PowerShell memakai `ps2exe`
- memakai `assets\TimesheetAttendanceTool.ico` sebagai icon EXE dan installer
- menyalin aset logo (`TimesheetAttendanceTool.ico`, `TimesheetAttendanceTool-logo.png`) ke folder app
- compile uninstaller (WPF)
- compile installer wizard (WPF)
- embed resource app dan scripts
- hasilkan file installer release

### Installer Sources

- [InstallerPackageStub.cs](InstallerPackageStub.cs)
- [UninstallerStub.cs](UninstallerStub.cs)

### Command Build

Contoh:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Build-InstallerPackage.ps1"
```

---

## Cara Pakai Aplikasi

### Workflow Bulanan

1. Pilih file source timesheet (klik atau tarik ke drop zone)
2. Pilih template upload `.xlsx`
3. Pilih mode (`Satu`, `Gabung`, `Per Karyawan`, `Keduanya`)
4. Jika perlu, klik `Preview` untuk cek daftar karyawan
5. Jika mode `Satu`, isi `NIK`
6. Atur `Berkas output` atau `Folder output`
7. Tentukan apakah tanggal kosong dilewati
8. Klik `Convert`

### Rekomendasi Praktis

- gunakan `Preview` dulu untuk cek NIK
- tutup Excel output jika ingin overwrite file yang sama
- simpan template upload yang stabil untuk setiap periode
- file terakhir tersimpan di riwayat, jadi bulan berikutnya cukup klik dari daftar

---

## Data Persisten

Ada dua tempat penyimpanan:

1. `%LocalAppData%\TimesheetAttendanceTool\user-state.json`
   - tema terang/gelap
   - ukuran dan posisi jendela
   - riwayat file source dan template

2. `TimesheetAttendanceTool.context.json` (folder aplikasi)
   - source path terakhir
   - template path terakhir
   - mode terakhir
   - output path terakhir
   - NIK terakhir
   - status checkbox skip empty dates

3. `%LocalAppData%\TimesheetAttendanceTool\logs\`
   - satu file log per hari (`yyyy-MM-dd.log`), file lebih tua dari 30 hari dihapus otomatis saat aplikasi dibuka
   - isi sama dengan panel Log, berguna saat user melaporkan masalah

Catatan: `user-state.json` tidak tertimpa saat aplikasi di-upgrade; file ini dihapus hanya bila dipilih saat uninstall.

---

## Catatan Distribusi

Untuk distribusi internal, file yang direkomendasikan adalah:
- [TimesheetAttendanceTool-Setup-v1.0.2.exe](release/TimesheetAttendanceTool-Setup-v1.0.2.exe)

Catatan:
- hindari memakai installer lama tanpa versi, karena berisiko tertukar dengan build sebelumnya
- untuk device lain, pastikan `Microsoft Excel desktop` terinstall

---

## Saran Lanjutan

Pengembangan berikutnya yang layak dipertimbangkan:
- tambahkan pengecekan otomatis apakah Excel terinstall
- tampilkan pesan error startup yang lebih informatif jika dependency tidak lengkap
- tambahkan mode diagnostic untuk troubleshooting user
- tambahkan validasi template sebelum convert
- tambahkan penanda versi di metadata file exe aplikasi
- tandatangani installer (code signing) agar tidak memicu peringatan SmartScreen

---

## Metadata Internal

Company:
`PT. Sankyu Indonesia`

Product:
`Timesheet Re Formatter to Spissy Template`

Support:
- `rifki@sankyu.co.id`
- `rifkyawalulhuda@gmail.com`
- `wa.me/6281385368629`

---

## Context Singkat Untuk Developer Berikutnya

Jika melanjutkan project ini, pahami 4 titik terpenting:

1. GUI utama ada di PowerShell:
   [TimesheetAttendanceTool.ps1](dist/TimesheetAttendanceTool/TimesheetAttendanceTool.ps1)

2. Helper convert tidak boleh memakai path absolut; resolusi folder harus tahan
   terhadap `$PSScriptRoot` yang kosong di dalam exe hasil `ps2exe`

3. Installer harus selalu membundel folder `scripts`

4. Tool ini tidak akan berfungsi penuh tanpa Microsoft Excel desktop karena semua operasi workbook mengandalkan Excel COM

5. UI memakai WPF dengan token tema di resource dictionary; hindari warna hardcode
   di dalam XAML agar terang/gelap tetap konsisten

