<p align="center">
  <img src="assets/clickshift.png" alt="ClickShift Logo" width="76" height="76">
</p>

<h1 align="center">ClickShift</h1>

<p align="center">
  <strong>Fast, local, self-healing document and image converter for Windows.</strong><br>
  One executable. Native Windows 11 right-click menu. Built-in quality verification and adaptive ML routing.
</p>

<p align="center">
  <a href="https://github.com/AceX0320/ClickShift/releases/latest/download/ClickShift.exe"><strong>Download Latest ClickShift.exe</strong></a>
  &nbsp;|&nbsp;
  <a href="https://github.com/AceX0320/ClickShift/releases/latest">Latest Release</a>
  &nbsp;|&nbsp;
  <a href="https://github.com/AceX0320/ClickShift/releases">All Releases</a>
  &nbsp;|&nbsp;
  <a href="https://github.com/AceX0320/ClickShift/actions/workflows/build.yml">CI Builds</a>
</p>

---

## Overview

ClickShift converts documents, spreadsheets, presentations, markup files, and images **100% locally** on Windows. Double-click the executable once to integrate directly into Windows File Explorer, then right-click any supported file or selection of files to convert without uploading anything to external servers.

### Core Capabilities

- **Native Windows 11 and Classic Right-Click Menus:** Installs a packaged `IExplorerCommand` shell extension (`ClickShiftShell.dll`) providing a single expandable **Convert with ClickShift** submenu directly on the Windows 11 primary context menu, with automatic cascading-menu fallback on Windows 10.
- **Built-In Quality Gate and Self-Healing:** Every converted output is verified before delivery for container validity, page/slide parity, text retention, Arabic/RTL script integrity, table reconstruction, and visual sanity. If a backend produces a defective file, ClickShift automatically retries the next eligible backend and records the defect so future routing avoids it.
- **Adaptive ML Backend Routing:** Uses a hybrid **Offline LightGBM + Online Residual Safe Two-Head Discounted Thompson Sampling (`GBDT + R-STTS`)** router (`src/clickshift/learning.py`) to choose the highest-quality, fastest backend for each file type on your hardware, protected by a consecutive-failure circuit breaker.
- **Modern Output Formats Only:** Legacy formats (`.doc`, `.xls`, `.ppt`) convert strictly to modern OOXML (`.docx`, `.xlsx`, `.pptx`), UTF-8 text, and modern image codecs (`WebP`, `AVIF`, `JPEG XL`, `PNG`, `JPG`, `ICO`).
- **Built-In OCR and Arabic/RTL Support:** Automatically detects scanned raster PDFs and outlined-vector PDFs (such as `Microsoft: Print To PDF`) and routes them through Windows native OCR (`Windows.Media.Ocr`), while using HarfBuzz/TrueType shaping and Office COM for clean Arabic and bilingual documents.
- **Low Windows Startup Impact:** Registers a `64.5 KB` native startup stub (`ClickShiftStub.exe --startup`) rather than unpacking the full application at logon, with lazy daemon initialization so Task Manager reports **Low** startup impact.
- **Silent Signed Auto-Updates:** Checks GitHub Releases every 12 hours in the background, applies blockmap delta updates when available, verifies SHA-256 checksums and ECDSA P-256 signatures, and restarts cleanly.

---

## How to Use ClickShift (Step-by-Step)

All screenshots below are real captures taken directly from Windows 11 File Explorer, Windows Terminal, and ClickShift's native windows.

### Step 1 — Download and One-Click Setup

1. Download [`ClickShift.exe`](https://github.com/AceX0320/ClickShift/releases/latest/download/ClickShift.exe).
2. Double-click `ClickShift.exe` once. Setup installs the File Explorer right-click menu, adds the lightweight `64.5 KB` startup launcher to **Task Manager > Startup apps**, creates `%USERPROFILE%\ClickShiftDrop`, and starts the system-tray daemon.

![ClickShift Setup Progress](docs/screenshots/setup-progress.png)

---

### Step 2 — Convert Any Document or Image from the Right-Click Menu

1. Right-click any supported file in Windows File Explorer and hover over **Convert with ClickShift**.
2. Choose **Auto - Convert to ... (latest format)**, pick any specific target format directly from the submenu, or select **Choose format...** to open the target picker at your cursor.

![Windows 11 Right-Click Menu with Convert with ClickShift Expanded](docs/screenshots/explorer-right-click-menu.png)

3. ClickShift displays a compact progress window while converting and running the built-in quality check, then saves the converted file directly beside the original (silent on success, with zero debug files left in your folder).

| Live Conversion Progress | Result Saved Next to Original |
| :---: | :---: |
| ![ClickShift Live Conversion Progress](docs/screenshots/conversion-progress.png) | ![Converted DOCX Created Next to Original PDF](docs/screenshots/explorer-single-result.png) |

---

### Use Case 1 — Select Multiple Images and Combine Into One Ordered PDF, DOCX, or PPTX

ClickShift lets you merge multiple images (mixing `.png`, `.jpg`, `.webp`, `.bmp`, `.tiff`, etc.) into a single multi-page document while **preserving the exact order in which you selected them**:

1. Select all images in File Explorer in the order you want them to appear (using `Ctrl+Click`, `Shift+Click`, or drag-select).
2. Right-click the selection and choose **Convert with ClickShift > Convert to PDF** (or **Convert to DOCX** / **Convert to PPTX**).
3. ClickShift combines every image into one file named after the first selected image (for example, `01_Cover.pdf`), runs the quality gate to confirm every selected image is present as a page/slide, and saves it in the same folder.

| Selected Images and Combined Output in File Explorer | Live Combine Progress Window |
| :---: | :---: |
| ![Multiple Images Selected and Combined into 01_Cover.pdf](docs/screenshots/explorer-combine-images.png) | ![ClickShift Combining 4 Images](docs/screenshots/combine-progress.png) |

Opening the resulting `01_Cover.pdf` confirms all four images appear as pages 1 through 4 in the exact selection order:

![Combined 4-Page PDF Viewed in Microsoft Edge](docs/screenshots/combined-pdf-result.png)

---

### Use Case 2 — Convert PDF, Word, or PowerPoint to Images (Auto-Organized Named Folder)

When converting any multi-page document (`PDF`, `DOCX`, `PPTX`, `XLSX`, `EPUB`) to an image format (`PNG`, `JPG`, `WEBP`, `TIFF`, `BMP`, `AVIF`, `JXL`), ClickShift keeps your working directory clean instead of scattering loose image files:

1. Right-click the document (for example, `Project_Proposal.docx` or `Lecture_Slides.pdf`) and choose **Convert with ClickShift > Convert to PNG** (or `JPG` / `WEBP`).
2. ClickShift automatically creates a **new folder with the original document's name** (`Project_Proposal\`) right beside the source file.
3. Inside that folder, every page or slide is rendered at **200 DPI** and zero-padded in sequential order (`page_001.png`, `page_002.png`, `page_003.png`, `page_004.png`, ...).

| New Folder Created Beside Original Document | Rendered Pages Inside the Named Folder |
| :---: | :---: |
| ![Project_Proposal Folder Created Next to Project_Proposal.docx](docs/screenshots/explorer-doc-to-images-parent.png) | ![page_001.png through page_004.png Inside Project_Proposal Folder](docs/screenshots/explorer-doc-to-images-folder.png) |

---

### Use Case 3 — Batch Convert Mixed Documents, Drop Folder, and CLI

- **Parallel batch conversion:** Select multiple documents (e.g., `.doc`, `.docx`, `.pptx`, `.xlsx`) in File Explorer and choose **Convert with ClickShift > Convert to PDF** to convert all of them in parallel.
- **Automatic Watch Folder:** Drop any supported file into `%USERPROFILE%\ClickShiftDrop` and ClickShift converts it automatically once the file finishes copying/downloading. Pause, resume, or open the folder anytime from the system-tray icon.
- **Command-Line Automation:** Run conversions, multi-image combines, and ML telemetry directly from PowerShell or scripts using the same `ClickShift.exe` binary.

![ClickShift Running Live in Windows Terminal](docs/screenshots/cli-overview.png)

---

## Supported Conversions and Backends

ClickShift maintains curated fallback chains per format pair and automatically adapts ordering per machine:

| Conversion Route | Primary Backends | Automatic Fallbacks |
| :--- | :--- | :--- |
| `DOCX` / `XLSX` / `PPTX` / `DOC` / `XLS` / `PPT` / `ODT` / `RTF` -> `PDF` | **Microsoft Office COM** (native Word/Excel/PowerPoint export with macro execution disabled) | LibreOffice headless -> pure-Python (`python-docx` / `python-pptx` + `PyMuPDF` with HarfBuzz/TrueType shaping) |
| `PDF` -> `DOCX` | **Microsoft Word COM** (best for Arabic/RTL & complex layouts) / **pdf2docx** (fast LTR layout reconstruction) | `PyMuPDF` + `python-docx` (with 200 DPI scanned-page fallback) -> LibreOffice Writer (`MS Word 2007 XML`) -> `pypdf` |
| `PDF` / `DOCX` -> `PPTX` | `PyMuPDF` + `python-pptx` / `python-docx` + `python-pptx` | LibreOffice Impress (`impress_pdf_import`) |
| `PPTX` -> `DOCX` | `python-pptx` + `python-docx` (titles, bullets, tables, images, speaker notes) | LibreOffice headless |
| Paged documents (`PDF`, `DOCX`, `PPTX`, `XLSX`, `EPUB`) -> Images (`PNG`, `JPG`, `WEBP`, etc.) | `PyMuPDF` + `Pillow` (renders every page/slide at 200 DPI into `<Document_Name>\page_001.<ext>`) | — |
| Legacy `.doc` / `.xls` / `.ppt` -> `.docx` / `.xlsx` / `.pptx` | Office COM (`FileFormat` 12 / 51 / 24, modern OOXML) | LibreOffice `MS * 2007 XML` filters |
| Images <-> Images / `PDF` / `DOCX` / `PPTX` | `Pillow` (EXIF orientation normalization, white-matte alpha compositing, multi-size `.ico`, lossless palette `WebP`, ordered multi-image combine) | LibreOffice headless |
| `TXT` / `MD` / `CSV` / `HTML` -> `DOCX` / `PDF` / `XLSX` | `python-docx` / `PyMuPDF` / Excel COM (UTF-8 BOM staging + AutoFit landscape for `CSV` -> `PDF`) | LibreOffice headless |
| `PDF` -> `TXT` / `MD` / `HTML` / `CSV` | `PyMuPDF` (with vector table reconstruction and `Windows.Media.Ocr` fallback on scanned or outlined-vector pages) | `pypdf` -> Office COM -> LibreOffice |
| `EPUB` -> `DOCX` / `PDF` / `HTML` / `MD` / `TXT` | Standard-library ZIP spine extraction | — |

---

## Architecture: Quality Gate, Self-Healing, and ML Routing

```mermaid
flowchart LR
    A["Input File"] --> B["Pre-Flight Triage\n(File Size, Pages, Vector/Scan, Arabic/RTL)"]
    B --> C["GBDT + R-STTS Router\n(Offline LightGBM Priors + Online Safe TS)"]
    C --> D["Execute Selected Backend\n(Office COM / PyMuPDF / pdf2docx / Pillow / OCR)"]
    D --> E{"Strict Quality Gate\n(Structure, Text/RTL, Tables, Visuals)"}
    E -- "Approved" --> F["Deliver Output & Update\nOnline Residual Model"]
    E -- "Defect Detected" --> G["Log Defect & Demote Arm\n(Circuit Breaker / Defect Memory)"]
    G --> H{"More Eligible\nBackends?"}
    H -- "Yes" --> D
    H -- "No" --> I["Return Best Valid Candidate\nor Actionable Error"]
```

### Strict Built-In Quality Gate (`src/clickshift/quality_gate.py`)

Before returning an output file to the user, ClickShift verifies:
- **Container and format validity:** Valid PDF cross-reference/page count, valid OOXML ZIP/XML parts with resolved image relationships (`rId`), valid image decoding and dimensions.
- **Content and script integrity:** Non-empty output, text-retention checks against digital sources, UTF-8 encoding checks, Arabic Presentation Forms / broken ligature detection, and NUL/control-character hygiene.
- **Visual sanity:** Blank/all-black page detection, dark-box artifact checks, page/slide parity (accounting for hidden PowerPoint slides), and EXIF orientation checks.

If a backend fails the gate, ClickShift immediately retries the next eligible backend and updates its defect-avoidance memory so the failing backend is not repeatedly selected for similar files.

### Adaptive ML Router (`src/clickshift/learning.py`)

ClickShift replaces static hardcoded rules with a two-layer contextual router:
1. **Offline Base Layer (`src/clickshift/data/gbdt_priors.json`):** Shallow LightGBM regressors trained offline across real document and image benchmarks, exported to a `56.6 KB` flat-JSON tree format evaluated in pure Python with zero ML runtime dependencies (`0 MB` extra binary bloat).
2. **Online Residual Safe Two-Head Discounted Thompson Sampling (`R-STTS`):** Adapts continuously to your machine's installed Office version, fonts, and CPU speed using separate quality and winsorized log-latency heads, an epsilon-constraint quality floor (`LCB_q >= 0.80`), Huber outlier weighting, exponential discounting (`gamma = 0.985`), and a consecutive-failure circuit breaker (`F = 2`, `cooldown = 3`).

Local state is stored in `%USERPROFILE%\.clickshift\bandit.json` and `history.jsonl`. ML routing can be toggled at any time:

```bat
ClickShift.exe config ml=off
```

---

## Privacy-Safe Community Cloud Sync

ClickShift optionally pools anonymous aggregate routing metrics via a Cloudflare Worker (`https://clickshift-cloud.clickshift.workers.dev`) so fresh installations start with accurate backend rankings instead of cold-exploring.

- **Zero document data leaves your PC:** Only aggregate covariance matrices, reward vectors, sample counts, and per-pair median latencies are exchanged. File names, paths, document contents, and user identifiers are never transmitted.
- **Resilient connectivity:** Includes automatic DNS-over-HTTPS (`8.8.8.8` / `9.9.9.9`) and multi-IP TLS-SNI fallback (`src/clickshift/cloud.py`) to route around ISP-level shared-anycast blocks without interrupting local conversions.
- **Defense in depth:** Enforces HTTPS-only allow-listed URLs, strict response size/arm/matrix validation, Byzantine client weight caps, and fail-open local behavior. Even if cloud sync is offline or disabled, local conversions and fallback chains continue unaffected.

To disable cloud sync completely:

```bat
ClickShift.exe config cloud_sync=off
```

To point ClickShift at your own self-hosted Cloudflare Worker (see [`cloud_worker/README.md`](cloud_worker/README.md)):

```bat
ClickShift.exe config cloud_url=https://<your-worker>.workers.dev cloud_sync=on
```

---

## Low-Impact Startup and Background Services

When registered in Windows Startup (`HKCU\Software\Microsoft\Windows\CurrentVersion\Run`):
1. Windows launches `%LOCALAPPDATA%\ClickShift\ClickShiftStub.exe --startup` (`64.5 KB`, pure Win32, OS-built-in DLLs only).
2. The stub exits in ~`15 ms` after spawning an `IDLE_PRIORITY_CLASS` delay helper that waits `25 s` at `0%` CPU / `0` I/O for Windows logon to settle.
3. Once logon completes, ClickShift launches `ClickShift.exe run --startup` at `BELOW_NORMAL_PRIORITY_CLASS` in lazy mode: no conversion engine, `numpy`, `cv2`, `PyMuPDF`, or network requests load until your first conversion, and background update checks are deferred.
4. Any right-click conversion before or after daemon startup works immediately (via warm loopback IPC when the daemon is active, or direct execution otherwise).

---

## Command-Line Interface

The same `ClickShift.exe` binary supports full CLI automation and batch processing:

```bat
ClickShift.exe convert report.pdf                         REM Convert to default modern target (docx)
ClickShift.exe convert report.pdf -t md                   REM Convert to a specific target format
ClickShift.exe convert report.pdf --choose                REM Open native target picker popup at cursor
ClickShift.exe convert img1.png img2.jpg -t pdf           REM Combine images in order into one PDF
ClickShift.exe convert proposal.docx -t png               REM Render all pages into proposal\page_001.png...
ClickShift.exe convert a.doc b.xls c.ppt -t pdf           REM Parallel batch conversion
ClickShift.exe status                                     REM Show detected backends and registration state
ClickShift.exe stats                                      REM Show learned per-backend speed and reliability
ClickShift.exe update --check                             REM Check GitHub Releases for a newer version
ClickShift.exe config auto_target=docx ml=on              REM Update persistent configuration
ClickShift.exe config debug=onerror                       REM Opt-in diagnostic reports in ~/.clickshift/debug/
ClickShift.exe config watch_folder=D:\ConvertDrop         REM Change automatic drop folder
ClickShift.exe uninstall                                  REM Remove startup entry and Explorer menus
```

---

## Building from Source

Windows executables must be built on Windows (`PyInstaller` does not cross-compile).

### Option 1 — Automated Local Setup

```powershell
git clone https://github.com/AceX0320/ClickShift.git
cd ClickShift
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

### Option 2 — Manual Build

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements-ci.txt
powershell -ExecutionPolicy Bypass -File .\scripts\build_shell_ext.ps1
python build.py
```

`build.py` bundles all required backends, includes `src/clickshift/data/gbdt_priors.json`, and strips unused binary bloat (such as OpenCV FFmpeg video codecs, MuPDF C++ headers/libs, unused ONNX layout weights, and test suites) to produce a compact `dist\ClickShift-v<version>.exe`.

### Option 3 — GitHub Actions CI

- Pushes and pull requests run `.github/workflows/build.yml` (Linux pytest suite + Windows EXE artifact).
- Version tags (`v*`) run `.github/workflows/release.yml`, producing `ClickShift-v<version>.exe`, `ClickShift.exe`, delta `.blockmap` files, `SHA256SUMS.txt`, and optional ECDSA `.sig` signatures.

### Running Tests

```powershell
python -m pytest -q
node cloud_worker/test_worker.mjs
```

---

## Repository Layout

```text
src/clickshift/
  formats.py            Format tables, target generation rules, and ConversionResult
  engine.py             Multi-backend conversion engine, Office COM worker isolation, OCR, and routing
  quality_gate.py       Built-in post-conversion structural, text/RTL, table, and visual quality gate
  learning.py           Hybrid Offline LightGBM (flat-JSON) + Online Residual Safe Discounted TS router
  data/gbdt_priors.json Pre-trained zero-dependency LightGBM tree priors bundled into the EXE
  cloud.py              Privacy-safe aggregate ML sync with DoH and multi-IP fallback
  monitor.py            System-tray daemon, Win32 singleton mutex, loopback IPC, startup & menu installer
  cli.py                CLI entry point and native cursor format picker
  updater.py            Signed background/interactive GitHub updater, delta blockmaps, and progress UI
  debuglog.py           Opt-in central per-conversion diagnostic reports
src/shell_ext/          Windows 11 IExplorerCommand DLL (ClickShiftShell.cpp), 64 KB startup stub
                        (ClickShiftStub.cpp + ClickShiftStub.rc), and MSIX manifests
cloud_worker/           Cloudflare Workers + SQLite Durable Object backend and unit tests
scripts/                Build, install, signing, evaluation harness, ML training, and release gate scripts
tests/                  Cross-platform unit and regression test suite
docs/                   Architecture brief, publishing guide, and real Windows 11 screenshots
.github/workflows/      CI build/test and tagged release pipelines
```

---

## Requirements

- **To run `ClickShift.exe`:** Windows 10 or Windows 11 (64-bit). No Python installation required.
- **Optional office suites:** Installing **Microsoft Office** (recommended on Windows) or **LibreOffice** unlocks highest-fidelity Office-to-PDF and PDF-to-DOCX reflow. All core pure-Python engines (`PyMuPDF`, `pdf2docx`, `python-docx`, `python-pptx`, `Pillow`, `pypdf`, `chardet`, `numpy`) and Windows native OCR support work out of the box.
- **To build from source:** Python 3.10+ and MinGW-w64 (`g++` / `windres`, optional for recompiling native C++ shell components).
