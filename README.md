# Office Document Previewer for Antigravity

Plugin MCP App untuk membuka dan membaca berkas lokal **Microsoft Word**, **Excel/CSV**, **PDF**, dan **PowerPoint** langsung di dalam sidepanel (`aux_pane`) atau studio layar penuh (`global`) Google Antigravity, lengkap dengan rekomendasi otomatis berkas terbaru di PC, penjelajah folder lokal, pemilih berkas native Windows, serta tema macOS Light (default) dan Dark.

![Beranda Office Previewer dengan rekomendasi berkas terbaru di PC](docs/screenshots/home-picker.png)

## Fitur Utama

- **Dukungan 4 keluarga format dokumen lokal**:
  - **Word** (`.docx`, `.doc`, `.rtf`): render tata letak cetak presisi melalui Microsoft Word COM + cache PDF, peta judul (outline) bertingkat yang bisa dibuka/tutup, thumbnail halaman, seleksi teks, dan fallback teks terstruktur untuk `.docx`.
  - **Excel & Spreadsheet** (`.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`): tabel interaktif multi-sheet dengan header menempel, pemformatan angka rapi, pencarian baris, paginasi, deteksi otomatis pemisah `,` atau `;` pada CSV, serta konversi cache otomatis untuk `.xls` via Excel COM.
  - **PDF** (`.pdf`): render halaman presisi dengan PyMuPDF, lapisan teks terseleksi (`Ctrl+C`), pencarian teks penuh dengan sorotan kuning/oranye, daftar isi/bookmark, dan zoom bebas.
  - **PowerPoint** (`.pptx`, `.ppt`, `.ppsx`, `.pps`): render slide 16:9 / 4:3 presisi lewat Microsoft PowerPoint COM + cache PDF, panel kiri daftar slide & thumbnail slide memanjang, pencarian teks lintas slide, seleksi teks, serta fallback ringkasan teks XML untuk `.pptx`.
- **Rekomendasi Otomatis Berkas Terbaru di PC**: saat dibuka tanpa argumen, plugin langsung menggabungkan riwayat viewer, Windows Recent Items, dan folder lokal (`Downloads`, `Documents`, `Desktop`, `OneDrive`, serta `scratch`) lalu mengurutkannya dari yang paling baru beserta filter format (`Semua`, `Word`, `Excel`, `PDF`, `PowerPoint`).
- **3 Cara Memilih Berkas Lokal**:
  1. Klik **Pilih dari PC...** untuk membuka dialog Explorer Windows native.
  2. Pindah ke tab **Jelajahi Folder PC** untuk menelusuri drive (`C:`, `D:`, dst.), folder cepat, subfolder, dan breadcrumb di dalam Antigravity.
  3. Tempel alamat berkas lengkap pada kotak pencarian lalu tekan Enter.
- **Tema macOS Light & Dark**: membuka dalam mode terang bergaya macOS Preview & Finder secara default, dengan tombol ganti tema ke macOS Dark Mode dan rasio kontras yang memenuhi WCAG AA.

## Cuplikan Tampilan

| Pratinjau PowerPoint (`.pptx`) | Pratinjau Word (`.docx`) |
| --- | --- |
| ![Pratinjau slide PowerPoint](docs/screenshots/ppt-viewer.png) | ![Pratinjau dokumen Word](docs/screenshots/word-viewer.png) |

| Pratinjau Excel (`.xlsx`) |
| --- |
| ![Pratinjau lembar kerja Excel](docs/screenshots/excel-viewer.png) |

## Prasyarat

- **Google Antigravity** (mendukung plugin MCP App pada `~/.gemini/config/plugins/`).
- **Python 3.10+** yang tersedia pada `PATH` (atau arahkan `command` di `mcp_config.json` ke Python virtualenv pilihan Anda).
- **Microsoft Office (Word, Excel, PowerPoint)** di Windows untuk render halaman/slide presisi dan dukungan `.doc`/`.xls`/`.ppt`. Jika Microsoft Office tidak tersedia, `.pdf`, `.xlsx`, `.csv`, `.tsv` tetap berjalan penuh, sedangkan `.docx` dan `.pptx` otomatis jatuh ke mode ringkasan teks terstruktur.
- **Node.js 18+** (opsional, hanya jika ingin memodifikasi dan membangun ulang UI dari `ui/`).

## Instalasi

1. Clone repositori ini langsung ke direktori plugin Antigravity:

   ```powershell
   git clone https://github.com/Faizpi/officepreviewer-antigravity.git "$env:USERPROFILE\.gemini\config\plugins\office-previewer"
   ```

2. Pasang dependensi Python:

   ```powershell
   cd "$env:USERPROFILE\.gemini\config\plugins\office-previewer"
   pip install -r requirements.txt
   ```

3. (Opsional) Jika Anda memakai Python virtualenv tertentu, ubah nilai `"command"` di `mcp_config.json` ke lokasi `python.exe` virtualenv tersebut. Untuk menambahkan folder kustom ke daftar rekomendasi dan folder cepat, tambahkan variabel lingkungan `OFFICE_PREVIEWER_EXTRA_DIRS` (dipisahkan titik koma di Windows):

   ```json
   {
     "mcpServers": {
       "viewer": {
         "command": "python",
         "args": ["${PLUGIN_ROOT}/server.py", "--data_dir=${PLUGIN_DATA}"],
         "env": {
           "OFFICE_PREVIEWER_EXTRA_DIRS": "D:\\Kerja;D:\\Kuliah"
         }
       }
     }
   }
   ```

4. Antigravity akan mendeteksi plugin secara otomatis. Jika server MCP perlu dimuat ulang, klik **Refresh** pada pengaturan **MCP Servers** untuk `office-previewer_viewer`.

## Cara Penggunaan

### 1. Dari Sidepanel atau Sidebar Antigravity

- Klik tombol **`+`** di bagian atas sidepanel kanan lalu pilih **Office Previewer**, atau buka **Office Previewer** dari sidebar kiri untuk tampilan studio layar penuh.
- Daftar **Rekomendasi Terbaru di PC** langsung tampil dengan chip filter **Semua**, **Word**, **Excel**, **PDF**, dan **PowerPoint**.
- Klik berkas mana saja untuk langsung membukanya, klik **Pilih dari PC...** untuk membuka Windows Explorer, atau pilih tab **Jelajahi Folder PC**.

### 2. Dari Chat Agent

Anda bisa meminta agen Antigravity membuka berkas tertentu atau memanggil tool `open_preview` secara langsung:

- Membuka beranda rekomendasi berkas PC:
  `open_preview()`
- Membuka berkas Word atau PDF pada halaman tertentu:
  `open_preview(path="C:/Users/<nama>/Downloads/laporan.docx", page=3)`
- Membuka slide PowerPoint tertentu:
  `open_preview(path="C:/Users/<nama>/Downloads/pitch_deck.pptx", page=1)`
- Membuka lembar kerja Excel tertentu:
  `open_preview(path="C:/Users/<nama>/Downloads/rekap.xlsx", sheet="Ringkasan")`

### 3. Pintasan Keyboard

| Pintasan | Fungsi |
| --- | --- |
| `Ctrl + F` / `Cmd + F` | Membuka panel navigasi dan memfokuskan kotak pencarian teks |
| `Enter` / `Shift + Enter` | Berpindah ke hasil pencarian berikutnya atau sebelumnya |
| `PageUp` / `PageDown` | Berpindah halaman atau slide sebelumnya dan berikutnya |
| `ArrowLeft` / `ArrowRight` | Navigasi slide pada berkas PowerPoint |
| `Ctrl + C` / `Cmd + C` | Menyalin teks yang diblok langsung pada kanvas halaman |
| `Escape` | Menutup modal pemilihan berkas atau panel navigasi pada layar sempit |

## Arsitektur & Struktur Proyek

```text
office-previewer/
├── plugin.json                # Manifest plugin Antigravity
├── mcp_config.json            # Konfigurasi server MCP stdio
├── server.py                  # Server MCP Python (render, scan PC, folder browser, picker)
├── requirements.txt           # Dependensi Python
├── assets/
│   └── logo.svg               # Ikon plugin
├── dist/
│   └── app.html               # Bundel MCP App satu berkas siap pakai
├── ui/
│   ├── package.json           # Dependensi frontend (@modelcontextprotocol/ext-apps, esbuild)
│   ├── build.mjs              # Skrip build menjadi dist/app.html
│   └── src/
│       ├── app.js             # Logika UI dan lifecycle MCP App
│       └── styles.css         # Tema macOS Light (default) dan Dark
├── skills/
│   └── office-previewer/
│       └── SKILL.md           # Instruksi skill untuk agen Antigravity
└── docs/
    └── screenshots/           # Cuplikan antarmuka untuk dokumentasi
```

### Tool MCP yang Disediakan

- `open_preview` (publik + entrypoint `aux_pane` & `global`): membuka beranda pemilih berkas atau dokumen tertentu.
- `app_list_files` (app-only): memindai dan menyaring berkas terbaru lintas PC.
- `app_browse_directory` (app-only): menelusuri folder cepat, drive lokal, subfolder, dan berkas yang didukung.
- `app_pick_local_file` (app-only): membuka dialog pemilih berkas Windows native.
- `app_open_document`, `app_render_page`, `app_search_document`, `app_render_thumbnails`, `app_read_sheet` (app-only): memuat metadata, merender halaman/slide dengan lapisan teks, mencari teks, membuat thumbnail, dan membaca baris spreadsheet.

## Pengembangan Ulang UI

Jika Anda mengubah `ui/src/app.js` atau `ui/src/styles.css`, bangun ulang bundel satu berkas dengan:

```powershell
cd ui
npm install
npm run build
```

Perintah tersebut akan memperbarui `dist/app.html` secara otomatis.

## Pemecahan Masalah

- **Server MCP tidak jalan karena modul Python tidak ditemukan**: pastikan dependensi di `requirements.txt` terpasang pada interpreter Python yang sama dengan nilai `"command"` di `mcp_config.json`.
- **Dokumen Word atau PowerPoint tampil sebagai teks ringkasan**: pastikan Microsoft Word / PowerPoint terpasang di Windows dan tidak sedang terkunci oleh dialog modal aktif di latar belakang.
- **Berkas `.docx`/`.pptx` yang baru diedit masih tampil versi lama**: klik tombol **Muat ulang** di toolbar; cache otomatis mengenali perubahan `mtime` dan ukuran berkas.
