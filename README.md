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

Project ini dibangun terutama dengan:
- `PowerShell` untuk GUI utama dan logika integrasi
- `Excel COM Automation` untuk baca/tulis workbook Excel
- `C# WinForms` untuk membuat installer wizard dan uninstaller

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

- [Build-InstallerPackage.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\Build-InstallerPackage.ps1)
- [InstallerPackageStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\InstallerPackageStub.cs)
- [UninstallerStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\UninstallerStub.cs)
- [TimesheetAttendanceTool-Full-Context.md](C:\Users\RifkyAwalulHuda\Documents\Playground\TimesheetAttendanceTool-Full-Context.md)

### App Publish Folder

- [TimesheetAttendanceTool.exe](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.exe)
- [TimesheetAttendanceTool.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.ps1)
- [TimesheetAttendanceTool.context.json](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.context.json)
- [TimesheetAttendanceTool-Guide.md](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool-Guide.md)

### Helper Scripts Yang Dibundel ke App

- [convert-timesheet-upload.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\scripts\convert-timesheet-upload.ps1)
- [convert-timesheet-upload-batch.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\scripts\convert-timesheet-upload-batch.ps1)
- [list-timesheet-employees.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\scripts\list-timesheet-employees.ps1)

### Release

- [TimesheetAttendanceTool-InstallerPackage.exe](C:\Users\RifkyAwalulHuda\Documents\Playground\release\TimesheetAttendanceTool-InstallerPackage.exe)
- [TimesheetAttendanceTool-Setup-v1.0.1.exe](C:\Users\RifkyAwalulHuda\Documents\Playground\release\TimesheetAttendanceTool-Setup-v1.0.1.exe)

---

## Arsitektur Tool

Tool ini terdiri dari 3 lapisan utama:

1. GUI App
   File utama:
   [TimesheetAttendanceTool.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.ps1)

2. Worker Scripts
   Menjalankan proses preview dan convert:
   - single employee
   - batch combined
   - batch per employee
   - list employee preview

3. Installer / Uninstaller
   Dibuat dalam C# WinForms:
   - [InstallerPackageStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\InstallerPackageStub.cs)
   - [UninstallerStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\UninstallerStub.cs)

---

## Cara Kerja Aplikasi

### GUI Utama

GUI utama dijalankan melalui:
- `TimesheetAttendanceTool.exe`
- yang memanggil `TimesheetAttendanceTool.ps1`

GUI ini memakai:
- `System.Windows.Forms`
- `System.Drawing`
- worker process async berbasis `powershell.exe`

### Worker Script

GUI tidak melakukan semua proses convert langsung di thread utama. Sebaliknya:
- GUI membuat request
- GUI menjalankan worker script terpisah via `powershell.exe`
- worker script mengirim status text melalui output `STATUS: ...`
- GUI membaca status ini dan menampilkannya ke label status/log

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

Mode yang tersedia di GUI:
- `Single Employee`
- `Combined`
- `Per Employee`
- `Both`

Penjelasan:
- `Single Employee`: convert hanya 1 NIK
- `Combined`: semua employee digabung ke satu workbook output
- `Per Employee`: satu file output per karyawan
- `Both`: membuat combined output dan per-employee output sekaligus

### 2. Preview Employee List

Fungsi ini membaca daftar employee dari source timesheet sebelum convert.

Data yang ditampilkan:
- NIK
- Name
- Period
- Sheet

### 3. Status dan Progress

GUI memiliki:
- status text yang berubah sesuai tahap proses
- indicator progress custom
- log box untuk menampilkan jejak proses dan error

### 4. Skip Empty Dates

Checkbox:
- `Lewati tanggal kosong di source timesheet`

Behavior:
- jika dicentang: tanggal yang `IN` dan `OUT` kosong tidak dimasukkan ke output
- jika tidak dicentang: tanggal kosong diisi `00:00`

### 5. Auto Name by NIK

Pada mode `Single Employee`:
- input wajib hanya `Target NIK`
- `Target Name` dibuat otomatis
- `Target Name` bersifat read-only
- lookup nama diambil dari source timesheet

### 6. Application Info

Terdapat tombol `Info` di kanan atas GUI.

Isi info:
- Company: PT. Sankyu Indonesia
- Product: Timesheet Re Formatter to Spissy Template
- Description/support contacts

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
- Install
- Finish

Fitur installer:
- pilih folder install custom
- copy file app dan helper scripts
- buat shortcut Desktop
- buat shortcut Start Menu
- tawarkan launch app setelah install

### Uninstaller

Installer juga membuat:
- `TimesheetAttendanceToolUninstall.exe`

Lalu mendaftarkan entry uninstall ke registry user:
- `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool`

Entry ini dipakai agar aplikasi muncul di:
- Windows Apps / Programs

### Icon

Installer memakai icon yang diambil dari executable aplikasi utama.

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

Perbaikan:
- path helper script diubah menjadi relatif ke folder install:
  `Join-Path $PSScriptRoot 'scripts\...'`
- helper scripts dibundel ke folder app dan installer

---

## Build dan Packaging

### Build Installer

Script utama build:
[Build-InstallerPackage.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\Build-InstallerPackage.ps1)

Tugas script ini:
- ambil icon dari app exe
- compile uninstaller
- compile installer wizard
- embed resource app dan scripts
- hasilkan file installer release

### Installer Sources

- [InstallerPackageStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\InstallerPackageStub.cs)
- [UninstallerStub.cs](C:\Users\RifkyAwalulHuda\Documents\Playground\UninstallerStub.cs)

### Command Build

Contoh:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\Users\RifkyAwalulHuda\Documents\Playground\Build-InstallerPackage.ps1"
```

---

## Cara Pakai Aplikasi

### Workflow Bulanan

1. Pilih `Source Timesheet (.xls)`
2. Pilih `Template Upload (.xlsx)`
3. Pilih `Mode`
4. Jika perlu, klik `Preview Employee List`
5. Jika mode `Single Employee`, isi `Target NIK`
6. Atur `Output File` atau `Output Folder`
7. Pilih apakah tanggal kosong mau dilewati
8. Klik `Convert`

### Rekomendasi Praktis

- gunakan `Preview Employee List` dulu untuk cek NIK
- tutup Excel output jika ingin overwrite file yang sama
- simpan template upload yang stabil untuk setiap periode

---

## Data Persisten

App menyimpan input terakhir di:
[TimesheetAttendanceTool.context.json](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.context.json)

Contoh data yang disimpan:
- source path terakhir
- template path terakhir
- mode terakhir
- output path terakhir
- NIK terakhir
- target name terakhir
- status checkbox skip empty dates

---

## Catatan Distribusi

Untuk distribusi internal, file yang direkomendasikan adalah:
- [TimesheetAttendanceTool-Setup-v1.0.1.exe](C:\Users\RifkyAwalulHuda\Documents\Playground\release\TimesheetAttendanceTool-Setup-v1.0.1.exe)

Catatan:
- hindari memakai installer lama tanpa versi, karena berisiko tertukar dengan build sebelumnya
- untuk device lain, pastikan `Microsoft Excel desktop` terinstall

---

## Saran Lanjutan

Pengembangan berikutnya yang layak dipertimbangkan:
- tambahkan pengecekan otomatis apakah Excel terinstall
- tampilkan pesan error startup yang lebih informatif jika dependency tidak lengkap
- tambahkan nomor versi resmi ke metadata file installer dan app
- tambahkan log file ke disk, bukan hanya textbox UI
- tambahkan mode diagnostic untuk troubleshooting user
- tambahkan validasi template sebelum convert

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
   [TimesheetAttendanceTool.ps1](C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.ps1)

2. Helper convert tidak boleh lagi memakai path absolut ke `.codex`

3. Installer harus selalu membundel folder `scripts`

4. Tool ini tidak akan berfungsi penuh tanpa Microsoft Excel desktop karena semua operasi workbook mengandalkan Excel COM

