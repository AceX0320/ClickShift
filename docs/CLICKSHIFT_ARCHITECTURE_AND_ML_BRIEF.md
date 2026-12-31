# ClickShift — Complete Technical Architecture & ML Redesign Brief (For Gemini Deep Research)

> **Purpose of this document:** Provide a complete, faithful engineering specification of **ClickShift** (everything the application does, its conversion backends, its runtime and packaging constraints, its current `LinUCB` contextual bandit + Cloudflare cloud sync pool, and its real-world failure modes) so that **Gemini Deep Research** can evaluate and recommend the best **next-generation ML algorithms** to replace the current ML system.

---

## 1. What ClickShift Is (Product Overview)

**ClickShift** (currently `v1.0.32`) is a **100% local, offline-first Windows document and image conversion utility** shipped as a **single self-contained PyInstaller executable** (`ClickShift.exe`, ~147.5 MB, `--onefile --noconsole`).

### Core User Experience
1. **Explorer Context Menus (Windows 11 + Classic):**
   - Double-clicking `ClickShift.exe` self-installs without requiring admin rights (except optional one-time trust setup for the MSIX sparse package).
   - **Windows 11 Primary Menu:** Native C++ COM `IExplorerCommand` / `IEnumExplorerCommand` shell extension (`ClickShiftShell.dll`, packaged via sparse MSIX `ClickShiftShell.msix`) provides an expandable **"Convert with ClickShift →"** submenu directly in the top-level Windows 11 right-click menu.
   - **Classic Right-Click Menu & "Open With":** Registry verbs under `HKCU\Software\Classes` across 48+ extensions plus a native Win32 `--choose` target picker popup.
   - **Multi-File & Multi-Image Support:** Selecting multiple documents converts them in parallel (via UTF-8 `.filelist` response files); selecting multiple images and picking `PDF`, `DOCX`, or `PPTX` **combines them in selection order into a single document**.
2. **Always-On Tray Daemon & Watch Folder:**
   - Registers under `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` (Task Manager → Startup apps).
   - Runs a system-tray singleton daemon (`pystray`) with a **Watch Folder** (`%USERPROFILE%\ClickShiftDrop`) that safely waits for partial downloads / Win32 write locks to clear before auto-converting dropped files.
   - Runs an authenticated localhost TCP IPC server (`DaemonIPCServer`, `127.0.0.1`, HMAC-authenticated via `daemon_ipc.json`) so right-click CLI invocations hand jobs to the already-warm daemon — eliminating Python/PyInstaller cold-start and keeping Office COM + ML state warm. Streams real-time per-page progress + 10s heartbeats + `job_id` re-attachment to a branded Tk progress popup (`ConversionProgressPopup`).
3. **Zero-Config Delta Auto-Updater:**
   - Checks GitHub Releases every 12 hours, verifies ECDSA P-256 signatures (`.sig`) and SHA-256 (`SHA256SUMS.txt`), and applies binary **blockmap delta updates** (reusing ~98% of the local EXE, downloading ~1.8–3 MB instead of 147 MB). Defers restarts while conversions are active.
4. **Latest-Generation Outputs & Large-File Hardening (Up to 150 MB):**
   - Never produces legacy formats (`.doc`, `.xls`, `.ppt`) unless explicitly requested.
   - Hardened for files up to **150 MB (`157,286,400` bytes)** via streaming writers, bounded ZIP/OOXML extraction (600 MiB entry / 2.5 GiB total / 50,000 entries / 200× zip-bomb ratio check), 400 MP Pillow decompression ceiling, PDF `xref` image deduplication, Win32 Job Object subprocess tree isolation, reentrant `_MemoryBudgetGate` (1,024 MB budget), and size-scaled backend timeouts.

---

## 2. Complete Format & Backend Routing Matrix

ClickShift supports **48+ input extensions** across 5 format families:
- **Documents:** `pdf`, `docx`, `doc`, `odt`, `rtf`, `epub`, `xps`, `mht`, `wpd`
- **Presentations:** `pptx`, `ppt`, `odp`
- **Spreadsheets:** `xlsx`, `xls`, `ods`, `csv`, `tsv`
- **Text / Code / Markup:** `txt`, `md`, `markdown`, `html`, `htm`, `rst`, `json`, `xml`, `yml`, `yaml`, `ini`, `log`, `srt`, `py`, `js`, `c`, `cpp`, `h`, `java`
- **Images:** `png`, `jpg`, `jpeg`, `webp`, `avif`, `heic`, `heif`, `jxl`, `tiff`, `tif`, `bmp`, `gif`, `ico`, `jp2`, `ppm`, `pgm`, `pbm`, `wmf`, `emf`

### Candidate Backends & Static Fallback Chains (`src/clickshift/engine.py::_routes_for`)

Each `(src_ext, dst_ext)` pair has an ordered list of candidate backends with static prior weights (`0–100`). **The ML system re-orders these candidate backends before execution; it never removes fallbacks.**

| Conversion Pair | Available Candidate Backends (Static Weight, Descending) | Notes / Quality Differences |
|---|---|---|
| **`pdf → docx`** *(5 routes!)* | 1. `pdf2docx` (95)<br>2. `office-com` — Word 2013+ PDF reflow (85)<br>3. `pymupdf-docx` — PyMuPDF + python-docx + scanned page JPEG embed (75)<br>4. `libreoffice` — Writer `writer_pdf_import` (65)<br>5. `pypdf-docx` — pure-Python text-only (50) | **Highest quality variance in the entire app!** `pdf2docx` is great on clean digital tables/layouts but struggles on scanned PDFs, complex multi-column academic layouts, RTL Arabic, or >250 pages (static scale rule demotes `pdf2docx` to 55 on >250-page PDFs ≥20 MB). Word `office-com` excels at text reflow & RTL. `pymupdf-docx` preserves scanned pages visually as images. |
| **`docx / doc / odt / rtf → pdf`** | 1. `office-com` — Word `SaveAs2` (100)<br>2. `libreoffice` — Writer PDF export (70)<br>3. `python-docx-pymupdf-pdf` — pure-Python renderer (45, `docx` only) | `office-com` is pixel-perfect (fonts, tables, Arabic RTL, equations, margins). `libreoffice` is high-fidelity cross-platform. `python-docx-pymupdf-pdf` is a much simpler fallback. |
| **`pptx / ppt / odp → pdf`** | 1. `office-com` — PowerPoint COM (100)<br>2. `libreoffice` — Impress PDF export (70)<br>3. `python-pptx-pymupdf-pdf` — pure-Python slide renderer (50, `pptx` only) | `office-com` renders charts, SmartArt, gradients, Arabic RTL, animations/master slides pixel-perfectly. `python-pptx-pymupdf-pdf` is a lower-fidelity emergency fallback (fast, but misses SmartArt/charts/complex shapes). |
| **`xlsx / xls / ods / csv / tsv → pdf`** | 1. `office-com` — Excel COM (100, if Excel installed)<br>2. `libreoffice` — Calc PDF export (70)<br>3. `office-com` — Word COM (55, `csv`/`tsv` last resort on Word-only PCs) | Excel COM & Calc format grid sheets cleanly; Word COM wraps raw text poorly. |
| **`pdf → pptx`** | 1. `pymupdf-python-pptx` — positioned textboxes + extracted images + 200 DPI scanned fallback (95)<br>2. `libreoffice` — Impress import (40) | Layout-sensitive; scanned pages fall back to 200 DPI JPEG slide images. |
| **`pdf → md` / `markdown`** | 1. `pymupdf-md` — custom PyMuPDF typography/heading/list/table/code analyzer + **built-in streaming `Windows.Media.Ocr` / `tesseract` OCR fallback + vector-border table reconstructor + running browser-margin stripper** (99)<br>2. `libreoffice` (40) | Single primary backend on most machines; OCR triggers automatically on scanned or `Microsoft: Print To PDF` vector-outlined PDFs. |
| **`pdf → txt / csv / html`** | `pymupdf-html` (99, inline SVG per page), `pypdf` (`conv_pdf_to_text`, PyMuPDF + built-in OCR fallback, 90), `office-com` (60 for `html`/`txt`), `libreoffice` (40) | Huge difference between `pymupdf-html` (pixel-exact SVG) vs Word/LO reflow HTML. |
| **`pdf → odt / rtf`** | `office-com` (85, `rtf`), `libreoffice` (75) | — |
| **`docx ↔ pptx`** | `python-docx-python-pptx` / `python-pptx-python-docx` (95) → `libreoffice` (30) | Pure-Python layout & speaker-notes preservation vs LibreOffice. |
| **`txt / md / html → docx`** | `libreoffice-html` (80, for HTML), `python-docx-md` (70, streaming OOXML >8 MB), `libreoffice` (50) | HTML with complex CSS renders much better via LibreOffice/Word than basic HTML-tag parsing. |
| **`txt / md / html → pdf`** | `office-com` Word (85), `libreoffice` (60) | — |
| **`docx → txt / md / html / rtf`** | `python-docx` (90 for `txt`/`md`), `libreoffice` (50), `office-com` (45) | — |
| **`epub → docx / md / html / txt / pdf`** | `epub-extract` / `epub->docx` (80–90, OPF spine order) → `libreoffice` (30) | — |
| **Paged Docs → Images (`png`/`jpg`/`webp`…)** | `pages-to-images` (100, converts non-PDF to PDF via ranked PDF routes first, then renders every page at 200 DPI into a folder) → `libreoffice` (30, PDF only) | Uses ML-ranked intermediate PDF routes when source is `docx`/`pptx`/`xlsx`. |
| **Images ↔ Images / PDF / DOCX / PPTX** | `pillow` / `pillow-pdf` / `pillow-python-docx` / `pillow-python-pptx` (100) → `libreoffice` (20–30) | Pillow handles EXIF transpose, alpha compositing, WebP 16,383 px clamp, multi-image combine. |

### External Software Heterogeneity Across User Machines
Different users have completely different combinations of installed local software:
- Some have **Microsoft Office 365** (Word + Excel + PowerPoint COM) and **no LibreOffice** (e.g., the author's current machine).
- Some have **LibreOffice** and **no Microsoft Office**.
- Some have **Word only** (no Excel/PowerPoint) or **neither Office nor LibreOffice** (pure-Python + Pillow + PyMuPDF + Windows OCR only).
- Machine hardware ranges from slow dual-core laptops with HDDs to fast 12+ core SSD desktops.

---

## 3. Current ML System (`src/clickshift/learning.py`) & Cloud Sync (`src/clickshift/cloud.py`)

### 3.1 Current Algorithm: Discounted Linear Contextual Bandit (`LinUCB`)
- **Model:** Per-arm ridge regression UCB (`_LinearBandit`), where each arm is `"{src_ext}>{dst_ext}|{backend_name}"`.
- **Hyperparameters:** `DIM = 10`, `alpha = 1.2` (UCB exploration coefficient), `ridge = 8.0` ($A_0 = 8I_{10}$), `gamma = 0.995` (exponential forgetting applied once `n >= 50`), `MIN_SAMPLES_TO_TRUST = 6`.
- **Update Rule:**
  - For $n < 50$: $A \leftarrow A + x x^\top$, $b \leftarrow b + r x$, with cached $O(d^2)$ Sherman–Morrison rank-1 update for $A^{-1}$.
  - For $n \ge 50$: $A \leftarrow \gamma A + (1 - \gamma)\lambda I + x x^\top$, $b \leftarrow \gamma b + r x$, full `np.linalg.inv(A)`.
- **Scoring & Cold-Start Rule:**
  - If $n \ge 6$: $\text{score} = x^\top A^{-1} b + \alpha \sqrt{x^\top A^{-1} x}$.
  - If $n < 6$: blends static prior weight `(r.weight / 100) * 0.35 + ucb_if_any + 0.05 * (6 - n)/6`.
  - Routes are sorted descending by score (never dropping fallbacks).

### 3.2 Current 10-Dimensional Feature Vector (`_features`)
Probed in `< 0.5 ms` by reading the first 32 KiB and last 32 KiB (header + EOF trailer) of the source file:
1. `bias = 1.0`
2. `norm_log_bytes = min(log1p(size) / 20.0, 1.5)`
3. `is_large`: smooth log ramp from `0.0` at 1 MiB to `1.0` at 150 MiB
4. `depth = min(len(path.parts), 12) / 12.0` *(filesystem path depth)*
5. `sin_h = sin(2π * hour / 24)` *(time of day)*
6. `cos_h = cos(2π * hour / 24)` *(time of day)*
7. `structure_density` ∈ `[0, 1]` *(rough byte-marker counts: `/Type /Page`, ZIP headers `PK\x03\x04`, or newlines)*
8. `media_ratio` ∈ `[0, 1]` *(rough ratio of `/Image` vs `/Font` markers, or `media/` entries, or non-ASCII bytes)*
9. `complexity_proxy` ∈ `[0, 1]` *(rough `/AcroForm`, `/StructTreeRoot`, `/Encrypt`, XML/charts, or HTML/MD tag hits)*
10. `interaction = structure_density * media_ratio`

### 3.3 Current Reward Function
```python
norm_ms = max(elapsed_ms, 1.0) / max(1.0, (src_size / 1_048_576.0) ** 0.75)  # 1.0 if <= 1 MiB
ref = median_ms.get(pair_key, norm_ms)
speed_reward = 1.0 - 0.5 * math.log(max(norm_ms, 0.1) / max(ref, 0.1))
reward = (1.0 if ok else -1.0) + max(min(speed_reward, 1.0), -1.0) * 0.5
```
- Range: `ok=True` yields `reward ∈ [+0.5, +1.5]`; `ok=False` yields `reward ∈ [-1.5, -0.5]`.
- Notice: **There is ZERO measurement of output visual/text/structural quality in `reward`.**

### 3.4 Current Community Cloud Sync (`cloud_worker/` + `src/clickshift/cloud.py`)
- **Backend:** Cloudflare Worker + SQLite Durable Object (`CloudPoolDO`, free tier) at `https://clickshift-cloud.clickshift.workers.dev`.
- **Protocol:** `GET /state` and `PUT /state` (max `256 KiB` body, rate-limited to 30 PUTs / 10 min / IP, max 400 contributors, max 512 arms).
- **Privacy Invariant (Strict):** Only aggregate model parameters (`A`, `b`, `n`, `median_ms`) ever leave the user's PC. **Zero file names, paths, text, or document contents are ever uploaded.**
- **Anti-Poisoning / Security Validation:** Every uploaded & downloaded matrix `A` is verified for exact shape `(DIM, DIM)`, finiteness, symmetry, and strict positive-definiteness (Cholesky check); `b` is clamped to `[-2.25*n, +2.25*n]`; sample counts capped at `1,000,000`; remote prior contribution is capped at `max_prior_samples = 24` when merged with local observations (`local_bandit` kept separate from pooled `bandit` to prevent echo feedback loops).

---

## 4. Real-World Failure Modes & Weaknesses Observed in Production

From auditing the codebase and inspecting real user logs (`~/.clickshift/history.jsonl`, `~/.clickshift/bandit.json`, and failed user conversions):

### 4.1 Critical ML Weakness #1: Quality-Blindness (Real Production Smoking Gun!)
In the user's real `history.jsonl`:
- `pptx>pdf|office-com` (pixel-perfect Microsoft PowerPoint COM) hit **one** 30-second timeout (`ok=false, reward=-0.5`).
- The fallback `pptx>pdf|python-pptx-pymupdf-pdf` (a crude pure-Python renderer that drops SmartArt, charts, complex themes, and RTL shaping) succeeded in 652 ms (`ok=true, reward=+1.5`).
- Because the bandit optimizes **`ok + speed` with zero quality awareness**, it **permanently locked onto the sloppy pure-Python fallback (`n=12`) over native PowerPoint (`n=2`)** for weeks afterward!
- The same failure mode threatens `pdf → docx` (`pdf2docx` vs Word `office-com` vs `pymupdf-docx` vs `libreoffice`), `docx → pdf` (`office-com` vs `python-docx-pymupdf-pdf`), and `html → docx` (`libreoffice-html` vs basic `python-docx-md`).

### 4.2 Critical ML Weakness #2: Noisy / Under-Informative Features
- **3 of the 10 dimensions (`depth`, `sin_h`, `cos_h`) are noise** for conversion quality/reliability and waste statistical degrees of freedom in ridge regression.
- **Missing high-signal features** that actually dictate which backend produces a clean vs. broken output:
  - Whether a PDF is **scanned (image-only)** or **vector-outlined (`Microsoft: Print To PDF`, 0 fonts, thousands of Bézier paths)** vs. native digital text.
  - **Script / Language signals:** presence of **RTL scripts (Arabic/Hebrew)**, CJK, or mathematical symbol/PUA fonts (major differentiator between Word COM, `pdf2docx`, LibreOffice, and PyMuPDF!).
  - **True document scale & layout complexity:** exact page/slide count, multi-column indicator, table/border grid density, embedded charts/SmartArt/vector drawings, image megapixels & alpha/CMYK color space.
  - Note: on large compressed PDFs/OOXML files, a raw 32 KiB byte-substring scan misses compressed streams (`/FlateDecode`) and undercounts fonts, pages, and tables!

### 4.3 Critical ML Weakness #3: Linear Model Cannot Capture Non-Linear Routing Rules
- Real backend optimality is strongly **non-linear and interaction-heavy**, e.g.:
  - `pdf → docx`:
    - *Digital + tables + <50 pages + LTR* → `pdf2docx` often wins.
    - *Digital + Arabic/RTL OR dense prose* → Word `office-com` often wins.
    - *Scanned / vector-outlined PDF* → `pymupdf-docx` (or OCR-assisted path) wins while `pdf2docx` fails/empties.
    - *>250 pages* → `pdf2docx` can OOM/stall, so `office-com` / `pymupdf-docx` wins.
  - A simple linear hyperplane $\theta^\top x$ struggles to represent these regime switches cleanly without either nonlinear features/kernels, tree ensembles, or mixture/neural representations.

### 4.4 Critical ML Weakness #4: Uncalibrated Exploration & One-Off Glitch Recovery
- Fixed `alpha = 1.2` and `gamma = 0.995` only starts forgetting after `n >= 50` samples! Most users only convert 5–20 files of a given pair (like `pptx → pdf`), so a single early COM hiccup (e.g., user had a dialog open in PowerPoint) poisons that arm for months (`n = 2 < 50`, zero forgetting!).

### 4.5 Critical ML Weakness #5: Cross-Machine Latency Heterogeneity in Cloud Pooling
- Averaging raw `A` and `b` matrices across heterogeneous machines mixes speed rewards from a machine with an NVMe SSD + fast Office 365 and a slow laptop running LibreOffice, even though **relative quality rankings** are much more universal across machines than **raw speed**!

### 4.6 Scope Boundary: Multi-Backend Routing vs. Single-Backend Conversion Quality
- On pairs with **only 1 practical backend** (e.g. `pdf → md` via `pymupdf-md`, or `pdf → png` via `pages-to-images`), backend-selection ML cannot fix mistakes by itself — mistakes there come from **converter algorithms & heuristics** (heading tier thresholds, OCR line grouping, table grid detection, RTL text ordering, code-block detection).
- This raises an important second research question: **Could lightweight embedded ML models (or learned parameters/classifiers) also improve single-backend decisions inside `engine.py`** (such as PDF→Markdown block classification: heading vs. paragraph vs. list vs. header/footer vs. table vs. code block, or scanned-vs-digital routing, or optimal DPI/compression tuning)?

---

## 5. Hard Engineering Constraints & Available Training Resources

Any recommended ML architecture **MUST** respect these production constraints:

| Constraint | Requirement |
|---|---|
| **Packaging & Binary Size** | Frozen Windows `--onefile` PyInstaller EXE (currently `147.5 MB`). New ML code + artifacts should add **< 5–15 MB** ideally (hard ceiling: no 1–2 GB PyTorch/TensorFlow runtime in the EXE!). Pure Python + **NumPy** (already bundled) or tiny serialized models (JSON trees, small NumPy arrays, or optionally compact `onnxruntime` CPU only if justified by massive accuracy gain). |
| **Inference Latency & RAM** | Feature extraction + routing decision must run in **`< 5–15 ms` on CPU** (even on 150 MB files) and use `< 20 MB` RAM. Must work **100% offline** with **zero GPU required** on end-user Windows PCs. |
| **Safety & Non-Degradation** | ML may **only rank/select** among valid backends or tune safe parameters; curated fallback chains must always remain intact. |
| **Cloud Sync Compatibility** | Optional community sync runs on **Cloudflare Workers + SQLite Durable Object** (`<= 256 KiB` JSON PUT payload, fast JS validation, Byzantine/poisoning-resistant merge, strict zero-PII privacy). |
| **Offline Training Resources (Author's Setup)** | Local Windows PC: **Intel Core i5-12500H (12c/16t), 23.6 GB RAM, NVIDIA RTX 3050 (4 GB VRAM)** + **7,483 real-world local documents & images (~4.02 GB)** across `D:\`, `Downloads`, and `Pictures` (`1,001` PDFs, `197` DOCX, `167` PPTX, `44` PPT, `5` DOC, `7` XLSX, `126` CSV, `682` MD, `254` HTML, `993` TXT, `3,400+` images) + optional **Google Colab GPU (T4/L4/A100)** & **Gemini Pro** for offline training/evaluation (with offline models exported as tiny artifacts into ClickShift). |

---

## 6. Deep Research Questions for Gemini

Please conduct a deep technical comparison and give concrete, state-of-the-art yet production-practical recommendations for ClickShift across these 6 areas:

1. **Best Replacement Algorithm for Backend Routing (Algorithm Selection + Online Adaptation):**
   - Compare modern candidates against our current discounted `LinUCB`:
     - **Offline-Trained GBDT / CatBoost / LightGBM (exported to tiny pure-Python/NumPy JSON trees) + Online Bayesian Residual Bandit** (e.g., Discounted Linear Thompson Sampling / Kalman-Filter Bandit / Neural-Linear Bandit).
     - **Safe / Constrained Contextual Bandits & Lexicographic / Multi-Objective Bandits** that optimize **Conversion Fidelity FIRST and Latency SECOND** (preventing fast low-fidelity fallbacks from ever overriding pixel-perfect native converters due to speed or one-off transient failures).
     - **Non-stationary / Change-Point / Sliding-Window / Bayesian-Forgetting Bandits** that recover gracefully in 1–3 steps from transient COM timeouts (unlike our current `n >= 50` forgetting gate) and adapt immediately when a user installs/updates Office or LibreOffice.
     - **Pairwise / Listwise Learning-to-Rank (LambdaMART / Bradley-Terry / Plackett-Luce contextual rankers)** trained offline on our multi-backend benchmark matrix where every file is converted by *all* candidate backends and scored on real visual/text/structural quality.
   - Recommend the **single best concrete architecture** (with exact math, hyperparameters, update complexity, and cold-start behavior) that fits in pure NumPy + tiny JSON inside a frozen Windows EXE.

2. **Fast, High-Signal Document & Image Feature Engineering (`< 5–10 ms` on CPU, Safe up to 150 MB):**
   - What exact compact feature set (15–30 features) best predicts conversion **quality & failure risk** across PDF, DOCX, PPTX, XLSX, HTML, MD, and Images without full decoding?
   - Specifically: fast PyMuPDF/OOXML-metadata probing (sampled pages 1, mid, last) for scanned/vector-outlined detection, Arabic/RTL & script mixture detection, table/border density, multi-column layout score, embedded chart/SmartArt/XObject presence, font subsetting/ToUnicode missing-CMap detection, and image color/alpha/megapixel complexity.

3. **Zero-Human, Fast (`< 50 ms`) Post-Conversion Runtime Quality Self-Check Signals:**
   - During real user conversions (offline on end-user PCs), how can ClickShift compute a **fast, trustworthy automated quality score `q ∈ [0, 1]`** immediately after conversion so the online learner learns from **actual output quality**, not just `ok=True` + speed?
   - What cheap structural, text-retention, page/slide-count parity, rendered-thumbnail perceptual hash/SSIM (on 1–2 sampled pages), mojibake/RTL integrity, and table/image retention proxies give the highest correlation with true human visual quality while adding negligible latency?
   - How should offline **full evaluation quality scores** (computed during our closed-loop benchmark using full-page SSIM/LPIPS, text CER/F1, and Gemini Vision defect grading) be combined with cheap **runtime online quality proxies** (e.g., calibrated surrogate quality predictor / semi-supervised reward shaping)?

4. **Beyond Routing — Lightweight Embedded ML for Single-Backend Quality Improvements:**
   - For single-backend pipelines where most user-visible mistakes happen — especially **`PDF → Markdown`** (classifying blocks into H1–H4, body paragraph, bullet/numbered list, code block, table, running header/footer, figure caption, and merging OCR/multi-column reading order) and **`PDF → DOCX / PPTX`** — what lightweight ML models (e.g., tiny trained GBDT / logistic / CRF / sequence tagger over PyMuPDF/OCR block geometry features, `< 500 KB` JSON, pure NumPy, vs. compact `< 20 MB` CPU ONNX models like DocLayout-YOLO / PP-DocLayout) offer the best accuracy-per-megabyte tradeoff?

5. **Privacy-Preserving, Poisoning-Resistant Cloud Aggregation Protocol (`Cloudflare Workers`, `<= 256 KiB`):**
   - If we upgrade from a 10×10 `LinUCB` matrix to a **two-head (Quality + Speed) hybrid model** or **GBDT warm-start + online Bayesian residual bandit**, what exact parameters should be pooled globally vs. kept strictly local?
   - Specifically: how should the Cloudflare Worker aggregate **quality priors** (which generalize well across users!) separately from **latency priors** (which are hardware-dependent!), while remaining strictly privacy-safe (zero PII), compact (`<= 256 KiB`), and resistant to Sybil/poisoning attacks (e.g., coordinate-wise trimmed mean / geometric median / Huber-weighted aggregation)?

6. **Offline Closed-Loop Training & Evaluation Methodology (`Train → Test → Review → Find Mistakes → Edit`):**
   - Given our 7,483-file real-world local corpus, what is the best statistical evaluation protocol (stratified splits by document family & complexity, regret / NDCG@1 / fidelity-loss metrics, counterfactual off-policy evaluation like Doubly Robust / IPS estimators vs. full all-arms counterfactual logging, and calibration checks) to mathematically verify that the new ML algorithm strictly outperforms static weights and old `LinUCB` before shipping?

---

### Ready-to-Paste Prompt for Gemini Deep Research

> *"Read the attached technical specification (`CLICKSHIFT_ARCHITECTURE_AND_ML_BRIEF.md`) for ClickShift, a local Windows document/image conversion tool. Perform a deep technical literature and engineering analysis to design the best replacement ML architecture for ClickShift's current speed-only 10-dim `LinUCB` bandit (`src/clickshift/learning.py`) and optionally lightweight embedded ML for single-backend layout/Markdown structure prediction. Address all 6 research questions in Section 6 concretely: give exact algorithms, mathematical formulations, feature sets, fast runtime quality-reward proxies, Cloudflare-compatible poisoning-resistant aggregation, binary-size/latency tradeoffs, and a phased implementation roadmap prioritized by real-world conversion error reduction."*
