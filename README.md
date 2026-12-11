# ⚡ Erzysh VBA Tools

> **Advanced Microsoft Word Add-in & Mod Menu** — Table Engineering (BJ 41), Math & LaTeX Engine, Smart Indentation, Academic Headings, Captioning, Google Gemini 3.5 Flash Lite AI Copilot, and Automatic GitHub Releases Updater.

[![Release](https://img.shields.io/github/v/release/Rilaptra/msword-addins?color=blue&style=flat-square)](https://github.com/Rilaptra/msword-addins/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg?style=flat-square)](LICENSE)
[![Platform: Microsoft Word](https://img.shields.io/badge/Word-2016%20%7C%202019%20%7C%202021%20%7C%20365-blue?style=flat-square&logo=microsoft-word)](https://microsoft.com)

---

## 🌟 Highlights

1. **Mod Menu HUD (`Ctrl + Shift + M`)**:
   Terminal-style floating dashboard providing instant access to all 26+ tools, live HWID display, licensing status, and rapid configuration.
2. **Native Fluent Ribbon UI (`ERZYSH TOOLS`)**:
   Seamlessly integrates into Microsoft Word's top ribbon with custom icons, categorized groups, split buttons, and descriptive tooltips.
3. **AutoCAD-Style Repeat Command (`Ctrl + Shift + R`)**:
   Instantly re-runs the last executed macro without repetitive input prompts.
4. **Table Engineering Suite (`Ctrl + Shift + T`)**:
   - BJ 41 Technical table styling with warm gold headers (`RGB(224, 198, 121)`), centered text, and automatic bottom borders across page breaks.
   - Academic APA 7th Edition format (3 clean horizontal lines, zero vertical borders).
   - Anti-split row protection (`AllowBreakAcrossPages = False`) and repeating headers (`HeadingFormat = True`).
5. **Ultra-Fast LaTeX to Equation Parser (`Ctrl + Shift + L`, `Ctrl + Shift + E`)**:
   - Converts `$..$`, `$$..$$`, `\(..\)`, `\[..\]` instantly using regex and dictionary caches.
   - Full support for multi-line environments, matrices (`\begin{matrix}`, `\begin{pmatrix}`, `\begin{bmatrix}`), fractions, roots, and Greek symbols.
   - Two-way font switcher: Times New Roman (Normal Text) <-> Cambria Math (Native Math) <-> Keep.
   - Right-aligned equation numbering with tab-stop alignment (`(1.1)`).
6. **Smart Typography & Document Layout (`Ctrl + Shift + I`)**:
   - Smart 1 cm indentation: Lists = Hanging 1 cm; Normal paragraphs = First Line 1 cm.
   - Indonesian Skripsi Standard Margins (A4: Left 4 cm, Top 4 cm, Right 3 cm, Bottom 3 cm).
   - 1.5 line spacing standardization, double space cleanup, and non-breaking spaces for engineering units (`kg`, `kN`, `MPa`, `mm`, `m/s`, etc.).
7. **Chapter Counter & Dynamic Captions (`Ctrl + Shift + C`, `Ctrl + Shift + U`)**:
   - Backward-scanning chapter heading detector inserting `{ SEQ Bab \h }`.
   - Figure, Table, and Equation captions with automatic chapter prefixes: `Gambar [Bab].[Nomor] Judul`.
   - Source attribution `(Sumber: Penulis, 2026)` with italicized label.
   - One-click document-wide field, caption, and Table of Contents refresher.
8. **AI Copilot Powered by Google Gemini 3.5 Flash Lite (`Ctrl + Shift + A`)**:
   - Academic Tone Polish (formal Indonesian & English scholarly tone).
   - Natural language description to native LaTeX equation generator.
   - Academic Abstract Translator (ID <-> EN).
9. **Hardware-Bound Security & Licensing**:
   - Auto-activates `OWNER / DEVELOPER` tier for Rilaptra.
   - Cryptographic SHA-256 derived HWID licensing for Pro users.
   - Integrated license generator for other devices.
10. **GitHub Releases Auto-Updater**:
    - Synchronizes with [https://github.com/Rilaptra/msword-addins](https://github.com/Rilaptra/msword-addins).
    - Checks release tags, presents changelog notes, downloads `ErzyshVBATools.dotm`, and safely deploys to Word's `STARTUP` directory.

---

## ⌨️ Default Keyboard Shortcuts

| Shortcut           | Action                 | Description                                                          |
| :----------------- | :--------------------- | :------------------------------------------------------------------- |
| `Ctrl + Shift + M` | **Erzysh Mod Menu**    | Buka panel Mod Menu HUD utama                                        |
| `Ctrl + Shift + T` | **Format Tabel BJ 41** | Format tabel teknik standar BJ 41 (Header emas, border split)        |
| `Ctrl + Shift + E` | **Format Equation**    | Ubah font equation (TNR / Cambria Math) & mode (Inline / Display)    |
| `Ctrl + Shift + L` | **Convert LaTeX**      | Ubah LaTeX Markdown (`$...$`, `$$...$$`, `\[...\]`) ke Equation Word |
| `Ctrl + Shift + I` | **Indentasi Pintar**   | List = Hanging 1 cm, Paragraf biasa = First line 1 cm                |
| `Ctrl + Shift + R` | **Repeat Command**     | Ulangi macro terakhir secara instan ala AutoCAD (Tanpa Prompt)       |
| `Ctrl + Shift + C` | **Caption Gambar**     | Sisipkan caption gambar otomatis dengan counter BAB                  |
| `Ctrl + Shift + U` | **Update Semua Nomor** | Segarkan seluruh nomor Gambar, Tabel, Bab, dan Daftar Isi            |
| `Ctrl + Shift + A` | **AI Copilot**         | Poles gaya bahasa kalimat menjadi formal akademik (Gemini AI)        |
| `Ctrl + Shift + H` | **Hotkey Manager**     | Konfigurasi atau ubah pintasan keyboard                              |

---

## 🚀 Installation

### Method 1: Automated 1-Click Install (Recommended)

1. Clone or download this repository:
   ```bash
   git clone https://github.com/Rilaptra/msword-addins.git
   cd msword-addins
   ```
2. Run the install script in PowerShell:
   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts/install.ps1
   ```
   _This compiles the latest VBA modules and installs `ErzyshVBATools.dotm` directly to your Microsoft Word `STARTUP` folder (`%APPDATA%\Microsoft\Word\STARTUP`)._
3. Restart Microsoft Word. The **ERZYSH TOOLS** tab will appear on your Ribbon bar automatically!

### Method 2: Manual Install from GitHub Releases

1. Download `ErzyshVBATools.dotm` from the [Latest Release](https://github.com/Rilaptra/msword-addins/releases/latest).
2. Press `Win + R`, type `%APPDATA%\Microsoft\Word\STARTUP`, and press **Enter**.
3. Paste `ErzyshVBATools.dotm` into that folder.
4. Open Microsoft Word.

---

## 🛠️ Development & Build Pipeline

The project includes an automated DevOps pipeline built with PowerShell and Bun.

```bash
# Build the .dotm template via headless Word COM
bun run build

# Build and copy directly to Word STARTUP folder
bun run install:addin

# Verify code integrity and build before commit
bun run verify

# Run automated release pipeline with Gemini AI Copilot
bun run release
```

---

## 🤖 AI Copilot Setup

1. Open Word and click **Setup API Key** on the Ribbon tab or press `Ctrl + Shift + M` > `21`.
2. Enter your Google AI Studio Gemini API Key (get one free at [https://aistudio.google.com/](https://aistudio.google.com/)).
3. The key is securely saved to your Windows Registry (`HKCU\Software\VB and VBA Program Settings\ErzyshVBA\AICopilot`).
4. Default model: `gemini-3.5-flash-lite` (with automatic fallback to `gemini-2.5-flash-lite`).

---

## 🔒 Security & Licensing

- **Owner Tier**: Automatically detected and unlocked on Rilaptra's personal machine (`DESKTOP-9TT7DET`, MachineGuid `caf503d3-...`, git user `Rilaptra`).
- **Pro Tier**: Activated by entering a hardware-bound license key generated by Rilaptra.
- **Community Tier**: Free access to technical table formatting, smart indentation, caption numbering, and repeat command.

---

## 👤 Author

- **Rilaptra**
- Email: [goodgamerizqi@gmail.com](mailto:goodgamerizqi@gmail.com)
- GitHub: [@Rilaptra](https://github.com/Rilaptra)

Licensed under the [MIT License](LICENSE).
