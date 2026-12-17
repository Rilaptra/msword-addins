# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.3.3] - 2025-02-19

### 🐛 Fixed
- ⌨️ Prevented built-in Word formatting shortcuts (`Ctrl+Shift+C`/`V`) from shadowing add-in keybindings by explicitly binding them in the `NormalTemplate` context while preserving its saved state.

## [1.3.2] - 2025-02-18

### 🐛 Bug Fixes
- 🧹 Removed duplicate `btnCopyFormat` and `btnPasteFormat` elements from the Ribbon XML layout.
- 🔒 Added a verification gate to ensure all Ribbon control `id` attributes are globally unique to prevent Word loading failures.

## [1.3.1] - 2026-12-17

### 🚀 Updated
- Continuous improvements and maintenance.

## [1.3.0] - 2026-12-17

### ✨ Added

- Added new module/feature file: src/vba/modImages.bas.

## [1.2.0] - 2025-05-18

### ✨ Added

- ☁️ Erzysh Cloud Sync & OAuth 2.1 PKCE 1-click browser authentication (`modErzyshAuth.bas`, `scripts/erzysh-auth-helper.ps1`).
- 📓 Smart Notebook integration allowing context pull, note insertion, and direct saving from Word (`modErzyshSync.bas`).
- 🤖 Enhanced AI Copilot to automatically ingest Erzysh research notes into polishing and abstract generation prompts.
- 🎨 New Ribbon tab group (`grpErzyshSync`) and updated Mod Menu HUD actions (options 52–57).
- ⌨️ New global shortcut `Ctrl + Shift + Y` for pulling Erzysh cloud context.

## [1.1.1] - 2026-12-12

### ⚡ Performance & Fixes

- **Update Semua (`modCaptions.bas`)**: Optimasi `JalankanUpdateDokumen` & `UpdateNomorCepat` dengan mengunci sementara field berat (`TOC`/`TOF`/`LINK`/`EMBED`) dan objek grafik ter-link, serta menggunakan `wdNormalView` + `Options.Pagination = False` selama update agar dokumen besar tidak hang.
- **Quick Text Caption (`capgam`, `captab`, `capgraf`, `caplam`)**: Otomatis mengganti `\r` → `\s` pada `capgraf`, langsung me-refresh `SEQ` field pada range hasil `.Insert(...)` tanpa perlu F9, serta otomatis melewati teks placeholder (`Caption`/`Grafik`) jika di sebelah kanan kursor sudah ada teks caption.
- **Smart Indentation (`Ctrl+Shift+I`)**: Otomatis memberi `SpaceBefore = 5 pt` untuk paragraf tepat di bawah tabel, mendeteksi simbol multi-kata pada blok `Keterangan:` (seperti `a atau T = ...`), iterasi tab otomatis `+0.5 cm` dari batas minimum `1 cm`, serta menghapus panggilan layout repaginate agar tetap instan.

## [1.1.0] - 2026-12-11

### ✨ Added

- **Quick Text Caption Integration (`Normal.dotm`)**: Menu **Caption & Nomor** kini menggunakan Quick Text & style kustom (`capgam`, `captab`, `capgraf`, `caplam`, `caprum`, `sumber`) secara langsung dengan fallback otomatis.
- **Tabel Rumus 3 Kolom (`caprum`)**: `Cap Rumus` kini menyisipkan tabel 1×3 tanpa border dengan semua sel rata tengah (horizontal & vertikal), nomor `(Bab.No)` ber-style `caprum`, serta input judul rumus opsional (default `Persamaan (x.y)`) berformat tersembunyi (_Hidden_) yang hanya muncul di Daftar Rumus.
- **Popup CHANGELOG Pasca-Update**: Setelah pembaruan add-in, Word otomatis menampilkan jendela daftar perubahan dari versi sebelumnya hingga versi saat ini (diambil dari `CHANGELOG.md` GitHub dengan fallback catatan rilis lokal).

### 🔧 Changed

- **Masa Aktif Lisensi 24 Jam**: Lisensi kini berlaku selama 24 jam (1 hari) dan tetap tersimpan saat Word ditutup/dibuka ulang, dilengkapi tampilan sisa masa aktif di dialog Status Lisensi.

## [1.0.10] - 2026-12-11

### 🚀 Updated

- Maintenance update and routine enhancements.

## [1.0.9] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 3 file(s) without public API additions or removals.

## [1.0.8] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 2 file(s) without public API additions or removals.

## [1.0.7] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 3 file(s) without public API additions or removals.

## [1.0.6] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 2 file(s) without public API additions or removals.

## [1.0.5] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 6 file(s) without public API additions or removals.

## [1.0.4] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 6 file(s) without public API additions or removals.

## [1.0.3] - 2026-12-11

### 🔧 Changed & Fixed

- Modified 21 file(s) without public API additions or removals.

## [1.0.2] - 2026-12-09

### 🔧 Changed & Fixed

- Modified 10 file(s) without public API additions or removals.

## [1.0.1] - 2026-11-22

### ✨ Added

- **Spasi 1.5 Baris pada Format Tabel**: Menambahkan opsi Line Spacing (default `1.5`, `1.0`, `1.15`, `2.0`, `K`) di `FormatTabelTeknik` (BJ 41) & `FormatTabelAPA`, serta macro instan `SetSpasiTabel15` / `SetSpasiTabel10` + tombol Ribbon `Spasi 1.5 Tabel`.
- **Auto-Bind Hotkey saat Startup (`AutoExec`)**: Shortcut utama (`Ctrl+Shift+T/E/L/I/R/M/C/U/A/H`) kini otomatis aktif setiap Word dibuka tanpa perlu setup manual.

### ⚡ Performance

- **Optimasi Kecepatan Format Tabel**: Beralih ke direct object manipulation (`tbl.Range` & `tbl.TopPadding`), membungkus perubahan dalam single `UndoRecord`, mematikan background pagination sementara, dan melewati `Repaginate` + scan baris jika tabel berada dalam 1 halaman.

### 🐛 Fixed

- **Parser LaTeX Inside-Out**: Mendukung struktur bersarang hingga 15 pass, proteksi kurung kurawal literal (`\{`, `\}`), `\dfrac`/`\tfrac`, `\left.`/`\right.`, perintah spasi LaTeX, pembersihan marker sel tabel `Chr(7)`, serta perbaikan penutup kurung `\begin{bmatrix}` dan `\begin{cases}`.
- **Konflik Hotkey `Normal.dotm`**: Binding hotkey kini menggunakan nama modul lengkap (`Module.Sub`) agar tidak bentrok dengan macro lokal.
- **Locale-Safe Font Size**: Parsing ukuran font tersimpan menggunakan `IsNumeric` + `CSng` agar aman untuk pemisah desimal koma/titik.

## [1.0.0] - 2026-11-07

### ✨ Added

- **Mod Menu HUD (`Ctrl+Shift+M`)**: Interactive terminal-style dashboard for accessing all features, checking HWID, licensing status, and quick macro dispatch.
- **Fluent Ribbon UI (`ERZYSH TOOLS` Tab)**: Native Office 2010-365 Ribbon bar with organized tool groups (Mod Menu, Format Tabel, Equation & LaTeX, Tata Letak & Indent, Caption & Nomor, AI Copilot, Sistem & Lisensi).
- **AutoCAD-Style Repeat Macro (`Ctrl+Shift+R`)**: Re-runs the last executed command instantly bypassing InputBox prompts.
- **Table Engineering Suite (`Ctrl+Shift+T`)**:
  - BJ 41 Technical Table Formatter with warm gold header, bold center text, and page break detection.
  - APA 7th Edition academic table format (3 horizontal lines, zero vertical borders).
  - Anti-split row protection (`AllowBreakAcrossPages = False`) & repeating headers (`HeadingFormat = True`).
  - AutoFit to page margin width & alternating zebra row shading.
- **Advanced LaTeX & Equation Engine (`Ctrl+Shift+E`, `Ctrl+Shift+L`)**:
  - High-speed cached regex parser for `$..$`, `$$..$$`, `\(..\)`, `\[..\]`.
  - Multi-line support and matrix conversion (`\begin{matrix}`, `\begin{pmatrix}`, `\begin{bmatrix}`).
  - Bidirectional font switcher: Times New Roman (Normal Text) <-> Cambria Math (Math Text) <-> Keep.
  - Smart space formatting around punctuation for inline equations.
  - Right-aligned equation numbering (`(1.1)`) with tab stop alignment.
- **Smart Typography & Document Layout (`Ctrl+Shift+I`)**:
  - Smart 1 cm indentation: Lists = Hanging 1 cm; Normal paragraphs = First Line 1 cm.
  - Indonesian Thesis / Skripsi Standard Margins (A4: Left 4cm, Top 4cm, Right 3cm, Bottom 3cm).
  - Standard 3 cm all-around margins.
  - 1.5 Line Spacing formatter with double space and punctuation cleaner.
  - Non-breaking spaces for civil engineering units (`kg`, `kN`, `MPa`, `mm`, `cm`, `m`, `m/s`, `°C`, `%`).
- **Chapter Counter & Captions (`Ctrl+Shift+C`, `Ctrl+Shift+U`)**:
  - Backward scanning BAB counter with hidden `{ SEQ Bab \h }` fields.
  - Figure caption: `Gambar [Bab].[Nomor] Judul`.
  - Table caption: `Tabel [Bab].[Nomor] Judul`.
  - Source attribution: `(Sumber: Penulis, 2026)` with italicized label and roman body text.
  - Single-click document-wide field, caption, and table of contents updater.
- **Google Gemini 3.5 Flash Lite AI Copilot (`Ctrl+Shift+A`)**:
  - Academic Tone Polisher (formal Indonesian/English academic prose).
  - Natural Language to Native LaTeX Formula Generator.
  - Academic Abstract Translator (ID <-> EN).
  - Secure registry-backed API key storage with fallback to `gemini-2.5-flash-lite`.
- **Cryptographic Security & Licensing System**:
  - Hardware-bound identification (HWID via MachineGuid / CPU).
  - Auto-unlock for Owner/Developer environment (`Rilaptra` / `goodgamerizqi@gmail.com`).
  - SHA-256 derived license verification for Pro users.
  - Community edition safety gate with owner keygen tool.
- **GitHub Auto-Updater**:
  - Connects to GitHub API (`https://api.github.com/repos/Rilaptra/msword-addins/releases/latest`).
  - Semantic version comparison and release note presentation.
  - Automatic download and hot replacement of `ErzyshVBATools.dotm` in Word STARTUP folder.
- **Automated DevOps & CI/CD Pipeline**:
  - Automated PowerShell build script (`scripts/build.ps1`) via headless Word COM.
  - One-click installer to Word STARTUP folder (`scripts/install.ps1`).
  - Pre-flight verify script (`scripts/verify.ts`).
  - AI Copilot release pipeline script (`scripts/release.ts`) powered by Gemini 3.5 Flash Lite.
  - GitHub Actions workflows for continuous integration and automated release asset bundling.
