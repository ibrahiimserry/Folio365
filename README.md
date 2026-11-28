<div align="center">

<img src="docs/assets/folio365-logo.png" alt="Microsoft Folio 365 Logo" width="112" height="112" />

# Microsoft Folio 365
### 100% Offline Enterprise PDF, 0.00mm Word Conversion & Document Audit Suite

**Single Standalone Windows `.exe` (`49.3 MB`) • Instant `~1.4s` Launch • Zero Cloud Uploads • Bilingual Arabic RTL & English LTR**

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011%20(x64)-0078D4?style=for-the-badge&logo=windows)](https://github.com/ibrahiimserry/Folio365)
[![Package](https://img.shields.io/badge/Standalone%20EXE-49.3%20MB%20Single%20File-0E8CA3?style=for-the-badge)](https://github.com/ibrahiimserry/Folio365)
[![Startup](https://img.shields.io/badge/Cold%20Launch-~1.4s%20Instant%20Boot-107C10?style=for-the-badge)](https://github.com/ibrahiimserry/Folio365)
[![Privacy](https://img.shields.io/badge/Processing-100%25%20Local%20Offline-0A5F6F?style=for-the-badge)](https://github.com/ibrahiimserry/Folio365)
[![License](https://img.shields.io/badge/License-Proprietary%20Showcase-C50F1F?style=for-the-badge)](LICENSE)

</div>

---

> **Showcase Notice / ملاحظة هامة**  
> This repository is an **official product showcase** featuring live screenshots, system architecture, and engineering benchmarks for **Microsoft Folio 365**. To protect intellectual property, the proprietary source code and compiled `Folio365.exe` binary are intentionally not published publicly. For live demos or licensing inquiries, see [Contact & Licensing](#-contact--licensing).

---

## ✨ Why Folio 365?

Most online PDF converters upload confidential contracts to third-party servers, distort complex Word/Arabic layouts, and charge monthly subscriptions. **Folio 365** solves all of this inside **one single `49.3 MB` offline Windows desktop application** with an authentic **Office 365 / Fluent 2** interface:

- 🎯 **0.00mm Layout-Shift Word → PDF**: Drives native **Microsoft Word COM Automation** with automatic document repair (`OpenAndRepair`) and an OOXML + Edge Vector fallback engine.
- 🧠 **Smart Multi-Engine PDF → Word**: Automatically detects document type and routes to the best engine:
  - **Exact-Layout Editable Mode (0.00mm)** — Preserves complex CVs, Type3 vector fonts, columns, icons, and badges on a crisp 200-DPI text-free graphic canvas overlaid with exact-coordinate, 1.00× editable Word text boxes.
  - **Precision Reflow Mode (`pdf2docx` + Split-Line Engine)** — Reconstructs native Word tables, right-aligned tab splits, and normalized Arabic (`NFKC`) text cleanly.
  - **Offline Windows 11 WinRT OCR (`ar-SA` + `en-US`)** — Turns scanned Arabic & English PDFs into editable Word documents completely offline.
- ⚖️ **Smart Document Compare & Audit Studio**: Compares **Word, PDF, Excel (values + hidden formulas), PowerPoint, and cross-format Word ↔ PDF** with redline diffs, **Visual Pixel-Shift Heatmaps**, and exportable **Audit Reports (PDF / Word / HTML)**.
- 🛡️ **Strict File-Type Guard**: Client-side and server-side validation immediately blocks mismatched file formats (e.g., dropping a PDF into a Word-only tool) with clear visual feedback.
- ⚡ **Instant-Boot Ultra-Compressed Single EXE**: Engineered down from `152.9 MB` (10–14s launch) to **`49.3 MB`** (**68% smaller**) with **`~1.4s` startup** using a native C# self-caching launcher, lazy engine imports, and solid `BCJ + LZMA2 (-9e)` compression.

---

## 🖼️ Product Showcase (Live Screenshots)

### 1. Office 365 Fluent Home Hub — English Light Mode
*Authentic Office 365 Ribbon, Tell Me Command Search (`Ctrl+K`), Quick Access Toolbar, and 13 curated document tools.*

![Folio 365 Home Hub — English Light Mode](docs/screenshots/01-home-en-light.png)

---

### 2. Full Native Arabic RTL Experience — Office Black Dark Mode
*Complete bidirectional RTL layout, Arabic typography, and seamless Light/Dark Office theme switching.*

![Folio 365 Home Hub — Arabic RTL Dark Mode](docs/screenshots/02-home-ar-dark.png)

---

### 3. 0.00mm Word → PDF Conversion Engine
*Native Microsoft Word COM integration with live conversion telemetry, inline preview, and strict file-type protection.*

![Word to PDF 0.00mm Workspace](docs/screenshots/03-word-to-pdf-0mm.png)

---

### 4. Dual-Engine PDF → Word with Smart Auto-Router & Offline OCR
*Automatic detection for complex Type3 CVs, multi-column tables, and scanned Arabic/English documents.*

![PDF to Word Smart Auto-Router — Dark Mode](docs/screenshots/04-pdf-to-word-engines.png)

---

### 5. Smart Document Compare & Audit Studio (Cross-Format Word ↔ PDF)
*Detects subtle text, numeric, date, and Excel formula changes side-by-side with similarity scoring and one-click Audit Report exports.*

![Smart Document Compare & Audit Studio](docs/screenshots/05-compare-audit-studio.png)

---

### 6. Visual Pixel-Shift Diff Heatmap
*Highlights even 1mm visual layout, signature, or stamp changes between two document versions.*

![Visual Pixel Diff Heatmap](docs/screenshots/06-compare-visual-heatmap.png)

---

## 🧰 Complete Suite — 13 Curated Tools

| Category | Tool | Engine / Technical Highlight |
| :--- | :--- | :--- |
| **Core Conversion** | **Word → PDF** | Native Microsoft Word COM (**0.00mm shift**), auto-repair fallback |
| | **PDF → Word** | Smart Auto-Router: **0.00mm Exact-Editable**, `pdf2docx` Split-Line, **Offline WinRT OCR (AR/EN)** |
| | **HTML / Markdown → PDF** | Crisp vector PDF rendering via Microsoft Edge Print Engine |
| **PDF Pages** | **Split PDF** | Custom page ranges, fixed intervals, or single-page extraction |
| | **Extract Pages** | Extract selected pages into a clean standalone PDF |
| | **Remove Pages** | Permanently delete unwanted pages without re-encoding |
| | **Rotate Pages** | Rotate all, odd, even, or targeted pages (`90° / 180° / 270°`) |
| | **Add Page Numbers** | Full Arabic RTL shaped & English LTR custom templates and positioning |
| **Optimize & Security** | **Compress PDF** | Smart image recompression + QPDF object stream optimization |
| | **Protect PDF (AES-256)** | Strong **AES-256** password encryption with granular print/copy/edit flags |
| | **Unlock PDF** | Authorized password removal for clean unlocked output |
| | **Repair Damaged PDF** | Cross-reference (`xref`) & corrupted stream reconstruction |
| **Audit & Compliance** | **Smart Compare & Audit** | Word / PDF / Excel (formulas + values) / PPTX / **Word ↔ PDF** + Pixel Heatmap + Audit Export |

---

## 🏗️ Engineering & Performance Architecture

```mermaid
flowchart LR
    A["Folio365.exe (49.3 MB)\nNative C# Win64 Launcher + Solid BCJ/LZMA2 Payload"] -->|"First run only:\nStreams via native tar.exe"| B["Cached Runtime\n%LOCALAPPDATA%/MicrosoftFolio365"]
    A -->|"Subsequent runs:\n0.04s Fluent Splash + Instant Launch"| C["FastAPI Local Engine\nLazy Imports (~1.4s Boot)"]
    C --> D["Office 365 Fluent UI\nIsolated Edge App Window"]
    C --> E["Word COM 0mm • Exact-Editable\npdf2docx • WinRT OCR • pikepdf • PyMuPDF"]
    A -->|"Win32 Job Object"| C
```

### Verified Engineering Benchmarks

| Metric | Standard PyInstaller `--onefile` | **Folio 365 Optimized Build** | Improvement |
| :--- | :---: | :---: | :---: |
| **Single Executable Size** | `152.91 MB` | **`49.30 MB`** | **-67.8% (3.1× smaller)** |
| **Splash / Visual Response** | ~8–12 seconds (blank wait) | **`~0.04 seconds`** | **Instant feedback** |
| **Ready-to-Use Startup** | `10 – 14 seconds` | **`~1.4 seconds`** | **~8× faster launch** |
| **Background Orphans on Close** | Possible stray processes | **`0` (Win32 Job Object)** | **100% clean shutdown** |
| **Cloud / Internet Dependency** | — | **`0%` (100% Local Offline)** | **Maximum data privacy** |

---

## 🇸🇦 نظرة سريعة بالعربية — Microsoft Folio 365

**Microsoft Folio 365** هو تطبيق سطح مكتب احترافي متكامل لنظام ويندوز (**ملف `.exe` واحد فقط بحجم `49.3 MB`**)، يعمل **أوفلاين 100%** بدون رفع أي مستند للإنترنت، ومصمّم بواجهة **Office 365 / Fluent 2** الأصلية مع دعم كامل للغة العربية (**RTL**) والوضعين الفاتح والداكن:

- **تحويل Word ⟷ PDF بدقة 0.00 مللي** مع الحفاظ التام على الهوامش، الجداول، الخطوط العربية، وتصاميم الـ CV المعقدة.
- **تعرّف ضوئي أوفلاين (WinRT OCR)** للملفات الممسوحة ضوئياً بالعربي والإنجليزي.
- **حزمة أدوات PDF الكاملة**: تقسيم، استخراج، حذف، تدوير، ترقيم عربي/إنجليزي، ضغط ذكي، تشفير **AES-256**، فك قفل، وإصلاح الملفات التالفة.
- **مدقق ومقارن المستندات الذكي (Compare & Audit)**: مقارنة Word و PDF و Excel (شاملة المعادلات المخفية!) و PowerPoint، ومقارنة **Word ضد PDF** بالخرائط الحرارية البصرية وتصدير تقارير التدقيق (PDF / Word / HTML).
- **تشغيل فوري في ~1.4 ثانية** بفضل مشغل ويندوز الأصلي (Native C# Launcher) والتحميل الكسول للمحركات.

---

## 📬 Contact & Licensing

Built and engineered by **Ibrahim Serry** — *AI Solutions Builder & Automation Specialist*.

- **GitHub**: [@ibrahiimserry](https://github.com/ibrahiimserry)
- **Email**: [ibrahiim.serrry@gmail.com](mailto:ibrahiim.serrry@gmail.com)
- **License**: Proprietary — All Rights Reserved ([LICENSE](LICENSE))

> Interested in a live demo, enterprise deployment, or custom document automation solution? Feel free to reach out via email!
