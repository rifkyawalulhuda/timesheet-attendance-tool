# Redesign UI/UX Timesheet Attendance Tool

Tanggal: 2026-12-02
Status: diimplementasikan pada v1.0.2 (2 Des 2026)

## 1. Intent dan alasan

Tool ini dipakai rutin bulanan oleh admin HR (non-teknis) dan sesekali oleh tim teknis untuk
mengubah workbook timesheet Sankyu menjadi template upload attendance Spissy.

Masalah yang dilaporkan/ditemukan:

- Alur mode tidak jelas: 4 mode disajikan sebagai dropdown, dan mengganti mode hanya
  menyembunyikan baris input sehingga form berlubang dan urutan field berubah tanpa penjelasan.
- Tidak ada drag & drop, tidak ada riwayat file, padahal file yang sama dipakai setiap bulan.
- Progress hanya bar indeterminasi palsu (panel bergerak), tanpa tahu sedang di karyawan ke berapa.
- Semua umpan balik memakai `MessageBox` modal: validasi, sukses, dan error.
- Log berupa TextBox mentah yang selalu terbuka dan memakan 172px tinggi.
- Tidak ada DPI awareness, tidak ada ikon, tidak ada state hover/pressed yang konsisten.

Tujuan redesign: tampilan yang modern, jelas hierarkinya, dan dinamis mengikuti pilihan user —
tanpa mengubah logika konversi yang sudah terbukti.

Kesuksesan diukur dari: user bisa menyelesaikan satu siklus bulanan (pilih source → pilih template
→ pilih mode → convert → buka hasil) tanpa membuka satu pun `MessageBox` validasi, dan tanpa
bertanya "mode mana yang harus saya pilih".

## 2. Keputusan yang sudah diambil user

| Topik | Keputusan |
|---|---|
| Teknologi UI | Migrasi ke WPF, tetap satu file `.ps1` (tanpa dependency baru di runtime) |
| Cakupan | Jendela utama + Preview/Info + installer & uninstaller |
| Pengguna | Campuran admin HR non-teknis dan tim teknis |
| Rasa sakit prioritas | drag & drop, alur mode, progress nyata, validasi inline, log bisa disembunyikan, riwayat file, tampilan ringkas |
| Aksen | Biru/slate netral profesional |
| App exe | Build ulang memakai `ps2exe` (PowerShell Gallery) |
| Installer | WPF code-only, konsisten dengan app |
| Bahasa | Campuran seperti sekarang (label teknis tetap Inggris, kalimat bantuan Indonesia) |
| Tema | Light + dark toggle |
| Worker script | Boleh ditambah output `PROGRESS:` |

## 3. Constraint

- Runtime: Windows + PowerShell 5.1 (.NET 4.8). Tidak ada `pwsh` di mesin target.
- Semua operasi workbook tetap lewat Excel COM (`New-Object -ComObject Excel.Application`).
  Worker script tidak berubah logikanya.
- GUI tidak boleh memblokir UI thread: tetap memakai `AsyncProcessRunner` (C# yang sudah ada)
  + polling di loop `DoEvents`.
- Event handler PowerShell tetap memakai pola `Add_<Event>` pada objek WPF.
- Distribusi tetap: satu folder app + satu installer `.exe` + uninstaller.
- Build memakai `csc.exe` bawaan .NET Framework (`C:\Windows\Microsoft.NET\Framework64\v4.0.30319`).
  `csc.exe` tidak bisa mengompilasi XAML, jadi installer WPF harus ditulis 100% sebagai kode C#.

## 4. Approach yang dipertimbangkan

### A. Restyle WinForms (ditolak)
Risiko paling kecil karena logika utuh, tapi rounded corner, shadow, animasi, dan ikon vektor
tetap terbatas; HiDPI rawan blur; segmented control dan drag & drop harus digambar manual.
Tidak memenuhi ekspektasi "modern".

### B. Migrasi ke WPF dalam satu `.ps1` (dipilih)
XAML dimuat saat runtime lewat `[Windows.Markup.XamlReader]::Parse()` — tidak perlu kompilasi,
jadi tetap satu file dan tidak menambah dependency. Mendapat rounded corner, shadow, animasi,
ikon vektor (Path geometry), binding, dan DPI tajam. Biaya: lapisan view ditulis ulang, sekitar
600 baris XAML + 250 baris kode event.

### C. WebView2 + HTML/CSS (ditolak)
Paling bebas secara visual, tapi menambah runtime WebView2 dan jembatan JS↔PowerShell,
memperbesar risiko di mesin target yang dikelola IT.

## 5. Desain

### 5.1 Design token

| Token | Light | Dark |
|---|---|---|
| `Bg` | `#F1F5F9` | `#0B1220` |
| `Surface` | `#FFFFFF` | `#111A2B` |
| `Border` | `#E2E8F0` | `#1E293B` |
| `Text` | `#0F172A` | `#E2E8F0` |
| `Muted` | `#64748B` | `#94A3B8` |
| `Primary` | `#2563EB` | `#3B82F6` |
| `PrimaryHover` | `#1D4ED8` | `#60A5FA` |
| `Success` | `#16A34A` | `#22C55E` |
| `Warning` | `#D97706` | `#F59E0B` |
| `Danger` | `#DC2626` | `#EF4444` |

Tipografi: Segoe UI. Skala 11 (caption) / 12 (label) / 13 (body) / 16 (section title) / 22 (app title).
Radius: 8 (kontrol), 12 (card), 999 (chip). Spacing kelipatan 4 (8/12/16/24/32).
Elevation: satu level shadow halus untuk card, satu untuk dialog. Tidak ada gradient.

Tema disimpan di `TimesheetAttendanceTool.context.json` (`Theme: "Light" | "Dark"`), diterapkan
dengan menukar `ResourceDictionary` saat runtime, tanpa restart.

### 5.2 Layout jendela utama (1120×760, minimum 960×640)

```
┌───────────────────────────────────────────────────────────────────────────┐
│  ◈ Timesheet Attendance Tool   v1.0.2            [☾] [ⓘ] [─] [□] [✕]      │
├───────────────────────────────────────────────────────────────────────────┤
│  Input                                         Konfigurasi                │
│  ┌─────────────────────────────────┐           ┌─────────────────────────┐ │
│  │ Source Timesheet      [Ganti]   │           │ Mode                    │ │
│  │ ┌─────────────────────────────┐ │           │ ┌─────┬──────┬────┬────┐│ │
│  │ │ ⬆  Tarik file .xls ke sini  │ │           │ │Satu │Gabung│Per │Both││ │
│  │ │    atau klik untuk pilih    │ │           │ └─────┴──────┴────┴────┘│ │
│  │ └─────────────────────────────┘ │           │ Satu karyawan: NIK+Name │ │
│  │ Tsheet_Okt2026.xls · 2,4 MB     │           │ ┌─────────────────────┐ │ │
│  │ Terakhir dipakai: 3 Nov 2026    │           │ │ NIK  CLC-001        │ │ │
│  │                                 │           │ └─────────────────────┘ │ │
│  │ Template Upload       [Ganti]   │           │ DODI SUPRAPTO  ✓ cocok  │ │
│  │ ┌─────────────────────────────┐ │           │                         │ │
│  │ │ ⬆  Tarik file .xlsx ke sini │ │           │ Output File             │ │
│  │ └─────────────────────────────┘ │           │ ┌─────────────────────┐ │ │
│  │ DODI_AttendanceUpload.xlsx      │           │ │ ..._All.xlsx  [⋯]   │ │ │
│  └─────────────────────────────────┘           │ └─────────────────────┘ │ │
│                                                │ ☐ Lewati tanggal kosong │ │
│  Riwayat                                       └─────────────────────────┘ │
│  · Tsheet_Sep2026.xls   · Tsheet_Agt2026.xls                               │
├───────────────────────────────────────────────────────────────────────────┤
│  ▸ Log   ● Siap          [Preview]  [Buka Output]      [ Convert  → ]      │
└───────────────────────────────────────────────────────────────────────────┘
```

Saat berjalan, action bar berubah menjadi:

```
│  ▾ Log   Memproses karyawan 12/47 · Budi Santoso   ▓▓▓▓▓▓▓░░░░░  26%        │
│                                                        [Batal]              │
```

- `Batal` menghentikan proses worker (`Process.Kill`) dan mengembalikan state idle.
- Setelah selesai, muncul banner inline di atas action bar:
  `✓ Convert selesai · 47 file dibuat · [Buka folder] [Lihat log]` — bukan `MessageBox`.

### 5.3 Komponen dan perilaku

**Drop zone file.** Kotak dashed 1px, tinggi 88px. State: default, hover (border `Primary`),
drag-over (background `Primary` 6% + border `Primary` 2px), filled (menampilkan nama file, ukuran,
path lengkap sebagai tooltip, dan tombol `Ganti`), invalid (border `Danger` + pesan di bawah).
Klik di mana pun pada kotak membuka `OpenFileDialog`. Drag & drop menerima file tunggal dengan
ekstensi yang diizinkan; file lain ditolak dengan pesan inline, bukan popup.

**Mode selector.** Segmented control 4 segmen (bukan dropdown). Setiap segmen punya judul pendek
dan satu baris keterangan di bawah kontrol yang menjelaskan mode terpilih, mis.
`Per Employee — satu file .xlsx untuk setiap karyawan di source.` Field yang tidak relevan
disembunyikan lewat `Visibility` pada baris yang ikut mengalir (StackPanel), sehingga tidak ada
lubang kosong; perubahan dianimasikan fade 150ms.

**Target NIK.** Input teks dengan lookup otomatis (debounce 450ms, memakai
`Get-EmployeeLookupTable` yang sudah ada). Di bawahnya nama karyawan muncul sebagai chip
`✓ DODI SUPRAPTO` bila cocok, atau `⚠ NIK tidak ditemukan di source` bila tidak. Nama tetap
read-only seperti sekarang.

**Output.** Path input dengan tombol `⋯`; label berubah mengikuti mode (`Output File` untuk
Single/Combined/Both, `Output Folder` untuk Per Employee/Both). Default path dihitung dari source
seperti sekarang.

**Riwayat.** Maksimal 5 source path terakhir (dan 5 template terakhir) disimpan di context.json,
ditampilkan sebagai chip kecil di bawah drop zone. Klik chip mengisi field. Menghapus riwayat
lewat ikon kecil `×` di samping judul.

**Log.** Panel collapsible (`Expander`) di bagian bawah, default tertutup. Isinya TextBox read-only
monospace dengan warna per level (`ERROR` merah, `STDERR` amber, `STATUS` abu). Toolbar kecil:
`Copy`, `Buka folder log`. Log juga ditulis ke file
`%LocalAppData%\TimesheetAttendanceTool\logs\yyyy-MM-dd.log` (append), sesuai saran di README.

**Validasi.** Tidak ada `MessageBox` untuk validasi. Setiap field wajib punya state error sendiri:
border `Danger`, ikon `!`, dan teks penyebab + cara memperbaiki di bawah field. Validasi berjalan
saat blur dan saat menekan `Convert`; `Convert` disabled selama ada error. Fokus otomatis pindah
ke field error pertama.

**Info & Preview.** Dua dialog WPF dengan card dan token yang sama. Preview memakai `DataGrid`
read-only dengan kolom NIK/Name/Period/Sheet, search box di atas (filter instan), dan counter
`47 karyawan`.

**Aksesibilitas.** Semua kontrol punya `AutomationProperties.Name`; urutan Tab mengikuti urutan
visual; tombol utama punya `AccessKey` (Alt+C untuk Convert, Alt+P untuk Preview); kontras teks
memenuhi 4.5:1 pada kedua tema; animasi memakai `Duration 150–200ms` dan dihilangkan bila
`SystemParameters.ClientAreaAnimation` false.

**Shortcut.** `Ctrl+O` pilih source, `Ctrl+T` pilih template, `Ctrl+Enter` convert, `F1` info,
`Ctrl+L` toggle log.

### 5.4 Perubahan worker script

Tambahan output satu baris, tidak mengubah logika:

- `convert-timesheet-upload-batch.ps1`: `PROGRESS: {i}/{total}` di dalam loop blok karyawan,
  dan `PROGRESS: 100` sebelum `STATUS: Batch convert selesai`.
- `convert-timesheet-upload.ps1`: `PROGRESS: 25/50/75/100` pada tahap buka workbook, susun baris,
  tulis, simpan.
- `list-timesheet-employees.ps1`: `PROGRESS: 50` setelah baca struktur, `PROGRESS: 100` di akhir.

GUI mem-parse `PROGRESS: n/total` (determinate) dan jatuh ke mode indeterminate bila belum ada
baris progress (mis. saat membaca workbook besar).

### 5.5 Installer & uninstaller

Installer ditulis ulang di WPF, code-only C# (tanpa XAML, karena `csc.exe`), tetap 3 langkah
(Welcome → Install → Finish), jendela 720×480 tanpa border OS:

- Header dengan nama produk + versi, footer dengan `Kembali` / `Lanjut` / `Batal`.
- Welcome: pilih folder install (default `%LocalAppData%\Programs\TimesheetAttendanceTool`),
  ringkasan yang akan dipasang, catatan kebutuhan Excel.
- Install: progress determinate per langkah (ekstrak payload 0–70%, shortcut 70–85%,
  registry 85–95%, verifikasi 95–100%) + label status per langkah.
- Finish: centang `Jalankan aplikasi`, tombol `Selesai`.
- Tema mengikuti tema terakhir app bila context.json ada, jika tidak Light.

Uninstaller WPF: konfirmasi, progress singkat, hapus file + shortcut + registry, tombol
`Buka folder install` bila masih ada sisa.

### 5.6 Build pipeline

`Build-InstallerPackage.ps1` diubah:

1. Default path dihitung dari `$PSScriptRoot` (bukan `C:\Users\RifkyAwalulHuda\...`).
2. `TimesheetAttendanceTool.exe` dibangun lebih dulu lewat `ps2exe`:
   `Invoke-ps2exe -inputFile ... -outputFile ... -noConsole -sta -iconFile ...`.
   Bila modul `ps2exe` tidak ada, script berhenti dengan pesan jelas dan perintah
   `Install-Module ps2exe -Scope CurrentUser`.
3. Compile uninstaller lalu installer dengan referensi tambahan
   `PresentationFramework.dll`, `PresentationCore.dll`, `WindowsBase.dll`, `System.Xaml.dll`.
4. Resource yang dibundel tidak berubah (exe, ps1, context.json, guide, 3 script).

Risiko yang sudah diketahui: `ps2exe` harus menghasilkan host STA agar WPF jalan. Build script
memverifikasi dengan menjalankan exe `-SelfTest`; bila gagal, build berhenti dan menyarankan
fallback launcher C# kecil (≈20 KB) yang memanggil `powershell.exe -STA -File TimesheetAttendanceTool.ps1`.

## 5.7 Keputusan builder (dari builder check)

1. **Chrome jendela utama: tetap title bar OS.** Tidak ada `WindowChrome` kustom. Mockup §5.2
   disesuaikan: baris atas adalah header konten (logo, nama, versi, toggle tema, info), sedangkan
   minimize/maximize/close tetap milik OS. Alasan: drag, resize, snap, DPI, dan Alt-Tab gratis;
   risiko paling kecil untuk keuntungan visual yang kecil.

2. **State user dipisah dari config install.** Path konfigurasi pekerjaan (source, template, mode,
   output) tetap di `TimesheetAttendanceTool.context.json` di folder app. State milik user
   (`Theme`, `RecentSources`, `RecentTemplates`, `WindowBounds`) disimpan di
   `%LocalAppData%\TimesheetAttendanceTool\user-state.json`. Saat pertama jalan, nilai lama dari
   context.json dimigrasikan bila ada. Installer hanya menulis context.json bawaan bila file
   belum ada, sehingga upgrade tidak menimpa setelan user.

3. **Batal = graceful stop, lalu kill.** Worker menerima path file stop-flag lewat parameter
   `-StopFile`. Loop per karyawan memeriksa flag dan berhenti di batas karyawan; GUI menunggu
   maksimal 5 detik, lalu `Kill`. Blok `finally` di worker menutup workbook dan `Excel.Quit()`
   pada kedua jalur, sehingga tidak ada `EXCEL.EXE` yatim. File output yang belum selesai dihapus
   oleh worker saat berhenti, dan GUI menampilkan banner `Dibatalkan · 12 dari 47 selesai`.

4. **Ikon dan versi.** Ikon diambil dari `release/TimesheetAttendanceTool-Setup-v1.0.1.exe` lewat
   `Icon.ExtractAssociatedIcon` saat build; bila gagal, build memakai ikon default Windows dan
   menulis peringatan. Versi naik ke **1.0.2** dan dipakai konsisten di header, `DisplayVersion`
   registry, nama installer, dan `AssemblyInformationalVersion` ps2exe.

5. **DPI: System DPI (bawaan WPF), PerMonitorV2 bila memungkinkan.** Manifest PerMonitorV2
   ditanam lewat ps2exe bila parameter tersedia; bila tidak, aplikasi tetap tajam pada monitor
   utama dan hanya bisa blur saat dipindah antar monitor berbeda skala. Tidak ada launcher
   tambahan hanya untuk manifest.

6. **Guide ikut dirombak.** `TimesheetAttendanceTool-Guide.md` ditulis ulang mengikuti alur baru
   (drop zone, segmented mode, banner hasil, shortcut) karena file ini ikut terpasang ke user.

## 6. Non-goals

- Tidak mengubah format output Excel, aturan bisnis, atau logika COM.
- Tidak menambah database, service, atau instalasi network.
- Tidak mengubah teks/istilah bisnis yang sudah dipakai user.
- Tidak membuat auto-update.
- Tidak mendukung tema gelap untuk installer pada rilis ini (installer mengikuti tema app bila ada).

## 7. Yang diserahkan ke builder

- Susunan persis elemen XAML, nama resource, dan path geometry ikon.
- Animasi mana yang layak (fade vs slide) selama durasi 150–200ms dan bisa dimatikan.
- Nama file log dan rotasi (harian, simpan 30 hari).
- Apakah `Batal` memakai `Kill` langsung atau graceful stop setelah karyawan saat ini.

## 8. Hasil implementasi (v1.0.2)

Ukuran akhir jendela: **1120x720**, minimum **980x660** (turun dari rencana 760 karena card
Catatan dipangkas dan drawer log dibuat mengambang di atas konten, bukan mendorong layout).

Yang terpasang dan sudah diverifikasi di mesin ini:

| Area | Hasil |
|---|---|
| Jendela utama | WPF, header + 3 card, tanpa scrollbar pada ukuran default |
| Drag & drop | Drop zone per baris file, highlight saat drag, validasi ekstensi |
| Riwayat file | Chip riwayat source dan template, tombol hapus riwayat |
| Mode | Segmented control 4 opsi, hint berubah sesuai mode, field output kondisional |
| Progress | Determinate dari `PROGRESS: n/total`, persentase, status per tahap, tombol Batal |
| Validasi | Inline di bawah field, tanpa `MessageBox` |
| Banner hasil | Sukses/dibatalkan/gagal, tombol Buka output dan Salin path |
| Log | Drawer mengambang (shadow, rounded), copy, buka folder, tombol tutup |
| Tema | Light/dark, toggle di header, tersimpan di `user-state.json` |
| Preview | Dialog WPF: pencarian, urutan kolom, empty state |
| Info | Dialog WPF: versi, runtime, perusahaan, kontak support |
| Installer | WPF code-only, 780x640, stepper 3 langkah, tombol `Pasang` |
| Uninstaller | WPF, konfirmasi, progress, opsi hapus setelan user, pembersihan folder dengan retry |
| Worker | `PROGRESS:` di batch per karyawan dan preview, graceful stop lewat `-StopFile` |
| Sheet tersembunyi | Sheet berstatus Hidden/VeryHidden dilewati di preview dan convert; jumlah dan namanya dicatat di log |

Verifikasi yang sudah dijalankan: build bersih (`Build-InstallerPackage.ps1`), `-SelfTest` OK,
UI automation end-to-end (Convert mode Gabung menghasilkan file output benar), tangkapan layar
light/dark/log/Info/Preview, siklus install → aplikasi jalan dari `%LocalAppData%\Programs` →
uninstall bersih (shortcut, registry, folder hilang).
