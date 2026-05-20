# Timesheet Attendance Tool

## Jalankan aplikasi
- File `.exe` hasil publish ada di:
  `C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool\TimesheetAttendanceTool.exe`
- Double-click file `.exe` tersebut untuk menjalankan aplikasi tanpa membuka PowerShell
- File installer sederhana ada di:
  `C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceToolInstaller\TimesheetAttendanceToolInstaller.exe`
- Double-click installer tersebut untuk memasang aplikasi ke `%LocalAppData%\Programs\TimesheetAttendanceTool`
- Double-click `Start-TimesheetAttendanceTool.cmd`
- Atau jalankan `TimesheetAttendanceTool.ps1` dengan PowerShell

## Fitur baru
- `Preview Employee List`: baca daftar NIK/nama/period dari source sebelum convert
- `Progress bar`: tampil saat preview atau convert sedang berjalan

## Field utama
- `Source Timesheet (.xls)`: file timesheet bulanan sumber
- `Template Upload (.xlsx)`: template format upload attendance
- `Mode`: pilih jenis proses
- `Output File (.xlsx)`: dipakai untuk `Single Employee`, `Combined`, dan `Both`
- `Output Folder`: dipakai untuk `Per Employee` dan `Both`

## Mode
- `Single Employee`: convert satu NIK saja
- `Combined`: semua karyawan digabung ke satu file upload
- `Per Employee`: satu file per karyawan
- `Both`: buat file gabungan dan file per karyawan sekaligus

## Catatan hasil
- Kolom `Tanggal Jam (dd/MM/yyyy HH:mm)` disimpan sebagai `Text`
- Hari kosong tetap ditulis sebagai `00:00`
- Shift malam tetap mempertahankan offset hari berikutnya bila ada di source

## Tips bulanan
1. Ganti `Source Timesheet (.xls)` ke file bulan baru
2. Klik `Preview Employee List` bila ingin cek daftar karyawan terlebih dahulu
3. Pastikan template upload benar
4. Pilih mode yang dibutuhkan
5. Klik `Convert`
6. Cek log jika ada error

## Penting
- Tutup file output Excel jika ingin menimpa nama file yang sama
- Aplikasi menyimpan input terakhir di `TimesheetAttendanceTool.context.json`
- Jika memindahkan `.exe`, pindahkan juga file `TimesheetAttendanceTool.ps1`, `TimesheetAttendanceTool.context.json`, dan `TimesheetAttendanceTool-Guide.md` yang ada di folder publish yang sama
- Installer membutuhkan folder `payload` yang berada di sebelah file `TimesheetAttendanceToolInstaller.exe`
