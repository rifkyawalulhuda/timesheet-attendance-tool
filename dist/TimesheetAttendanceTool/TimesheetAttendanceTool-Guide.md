# Timesheet Attendance Tool

Panduan singkat untuk mengubah timesheet bulanan menjadi file upload attendance (template Spissy).

## Memasang

1. Jalankan `TimesheetAttendanceTool-Setup-v1.0.2.exe`.
2. Pilih lokasi instalasi bila perlu (default: `%LocalAppData%\Programs\TimesheetAttendanceTool`), lalu klik **Lanjut**.
3. Klik **Pasang**, tunggu sampai selesai, lalu **Selesai**.
4. Shortcut aplikasi tersedia di Desktop dan Start Menu.

Tanpa installer, aplikasi juga bisa dijalankan langsung dari `TimesheetAttendanceTool.exe` pada folder aplikasi. Jangan pindahkan satu file saja — folder `scripts`, `TimesheetAttendanceTool.ps1`, dan `TimesheetAttendanceTool.context.json` harus tetap bersama `.exe`.

## Tampilan utama

Aplikasi dibagi menjadi tiga bagian:

| Bagian | Isi |
|---|---|
| **Input** | Drop zone untuk file timesheet (`.xls`/`.xlsx`) dan template upload (`.xlsx`) |
| **Riwayat** | Daftar file yang terakhir dipakai; klik untuk memakai ulang |
| **Konfigurasi** | Mode proses, NIK target, lokasi output, opsi tanggal kosong |
| **Catatan** | Pintasan keyboard dan pengingat singkat |

## Memilih file

- Klik drop zone, atau tarik file dari Explorer ke area tersebut.
- Tombol **Ganti** memilih file lain untuk baris yang sama.
- File terakhir otomatis tersimpan, jadi bulan berikutnya cukup klik dari daftar **Riwayat**.
- Nama file dan folder ditampilkan di bawah area; teks merah berarti file tidak ditemukan atau formatnya salah.
- Sheet yang di-hide di file source tidak ikut diproses. Kalau ada karyawan yang tidak muncul, cek apakah sheet-nya tersembunyi (klik kanan tab sheet di Excel, lalu **Unhide**).

## Mode proses

| Mode | Hasil |
|---|---|
| **Satu** | Satu NIK dari source ditulis ke satu file upload |
| **Gabung** | Semua karyawan di source digabung ke satu file upload |
| **Per Karyawan** | Satu file `.xlsx` untuk setiap karyawan |
| **Keduanya** | File gabungan sekaligus file per karyawan |

Untuk mode **Satu**, isi NIK lalu tekan Tab — nama karyawan muncul otomatis bila NIK ditemukan di source.

## Menjalankan konversi

1. Pastikan source, template, dan lokasi output sudah benar. Pesan kesalahan muncul tepat di bawah kolom yang bermasalah.
2. Klik **Preview** untuk melihat daftar NIK, nama, dan periode dari source (butuh beberapa detik).
3. Klik **Convert**. Tombol berubah menjadi **Membatalkan** selama proses berjalan; progress bar dan status menunjukkan tahap yang sedang dikerjakan.
4. Setelah selesai, muncul banner hasil dengan tombol **Buka output**.
5. Buka **Log** bila perlu melihat rincian proses per karyawan.

## Pintasan keyboard

| Pintasan | Fungsi |
|---|---|
| `Ctrl+O` | Pilih file source |
| `Ctrl+T` | Pilih file template |
| `Ctrl+Enter` | Jalankan convert |
| `Ctrl+L` | Buka/tutup panel log |
| `Ctrl+D` | Ganti tema terang/gelap |
| `F1` | Informasi aplikasi |

## Hasil konversi

- Kolom `Tanggal Jam (dd/mm/yyyy hh:mm)` ditulis sebagai teks.
- Hari tanpa data tetap ditulis `00:00`.
- Shift malam mempertahankan offset hari berikutnya bila ada di source.
- Opsi **Lewati tanggal kosong di source** melewati tanggal yang tidak memiliki baris di source.

## Hal yang perlu diperhatikan

- Microsoft Excel desktop harus terpasang di perangkat ini.
- Tutup file output di Excel sebelum menjalankan convert dengan nama file yang sama.
- Bila proses dibatalkan, tunggu beberapa detik sampai Excel menutup file sebelum menjalankan ulang.
- Pengaturan terakhir (tema, ukuran jendela, riwayat file) disimpan di `%LocalAppData%\TimesheetAttendanceTool\user-state.json`.
