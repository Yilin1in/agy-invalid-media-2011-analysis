# Antigravity `read_file` DOCX `INVALID_MEDIA (2011)` — Root-Cause Analysis & Repair Toolkit

[中文](README.md) | **English**

A complete root-cause investigation starting from a cryptic `HTTP 400 INVALID_MEDIA (2011)` error—using **7 isolated controlled experiments** to separate **two stacked, independent bugs**—bundled with a zero-dependency Python inspection/lossless-repair CLI and minimal reproduction scripts.

> **Summary:** When Antigravity 2.43.1 calls `read_file` on local `.docx` files, it can hit two stacked defects in sequence: (1) **ZIP `CRC-32 = 0` metadata written by WPS Office** on uncompressed embedded images; and (2) **missing empty-text fallback on the backend when parsing a 0-text, image-only `.docx` with `ContentLayers=["page_text"]`**, returning HTTP 400. Worse, because the rejected media attachment remains permanently stuck in conversation history, either error **permanently bricks the entire conversation**.

---

## Repository Structure

```text
.
├── README.md                         # Project overview & quick start (Chinese)
├── README_EN.md                      # Project overview & quick start (English)
├── LICENSE                           # MIT License
├── .gitignore
├── docs/
│   ├── investigation.md              # Full walkthrough, binary ZIP/OLE2 analysis & 7-case experiment matrix (ZH)
│   └── bug-report.md                 # Sanitized official bug report template (EN + ZH)
├── scripts/
│   ├── check_and_fix_docx.py         # Pure-stdlib CLI: detect/repair bad CRC-32, detect 0-text .docx, lossless PDF export
│   ├── generate_repro_samples.py     # Generate 3 synthetic, copyright-free minimal repro .docx samples
│   └── convert_ppt_to_pptx.ps1       # Windows PowerShell: batch-convert legacy .ppt -> .pptx via PowerPoint COM
└── tests/
    └── test_repro_and_fix.py         # End-to-end unit tests (sample generation, detection, CRC repair, lossless PDF export)
```

---

## Two Stacked Bugs Discovered

| Bug | Trigger Condition | Backend Response | Root Cause |
| :--- | :--- | :--- | :--- |
| **Bug #1** | WPS Office–generated `.docx` where uncompressed (`STORED`) embedded images have `CRC-32 = 0x00000000` | `HTTP 400 INVALID_MEDIA (2011)`: `Unable to process input: the file or media data is empty, corrupted, or malformed.` | WPS omits ZIP CRC-32 checksums on `STORED` image entries; Word/WPS open the archive leniently, while strict ZIP parsers (Python `zipfile` / cloud backend) reject it |
| **Bug #2** | Any valid `.docx` (including freshly MS Word–resaved files) with **0 text / embedded images only** + `ContentLayers: ["page_text"]` | `HTTP 400 INVALID_MEDIA (2011)`: `Request contains an invalid argument.` | `.pdf` gracefully returns a `"No text was extracted"` placeholder for scanned pages in `page_text` mode, whereas `.docx` lacks this fallback and throws HTTP 400 |
| **Side Effect** | After either error occurs | Every subsequent plain-text message (even `"hello"`) repeats HTTP 400 | `read_file` already attached the binary to conversation history; once rejected, it is never evicted, **permanently bricking the session** |

> See [`docs/investigation.md`](docs/investigation.md) for the full 7-case controlled experiment matrix and binary analysis, and [`docs/bug-report.md`](docs/bug-report.md) for the bilingual bug report template.

---

## Quick Start (Python 3.9+, Zero External Dependencies)

### 1. Scan a workspace for problematic files
```bash
python scripts/check_and_fix_docx.py /path/to/your/workspace
```
Flags reported:
- `BAD_CRC(N)`: ZIP entries with invalid CRC-32 checksums (common in WPS Office `.docx` files)
- `ZERO_TEXT_IMAGE_ONLY(N imgs)`: 0-text, image-only `.docx` files that trigger the `page_text` HTTP 400 crash
- Basic structural checks for legacy OLE2 `.ppt` and `.pdf` files

### 2. One-command lossless repair
```bash
# Recalculate & repair bad ZIP CRC-32 checksums in .docx (keeps a .orig backup by default)
python scripts/check_and_fix_docx.py /path/to/file.docx --fix-crc

# Losslessly wrap JPEG images from a 0-text .docx into a multi-page PDF (DCTDecode, zero recompression)
python scripts/check_and_fix_docx.py /path/to/file.docx --to-pdf
```

### 3. Generate minimal reproduction samples & run tests
```bash
# Generate 3 synthetic minimal .docx samples into samples/
python scripts/generate_repro_samples.py -o samples

# Run the full unit test suite
python -m unittest discover -s tests -v
```

### 4. Batch-convert legacy `.ppt` to `.pptx` on Windows
```powershell
powershell -ExecutionPolicy Bypass -File scripts/convert_ppt_to_pptx.ps1 -Path "D:\slides"
# Append -DeleteOriginals to remove old .ppt files after verifying each generated .pptx
```

---

## Notes & Acknowledgments

- All test samples in this repository are programmatically synthesized 1×1-pixel JPEGs and minimal OOXML structures and **contain no private data**.
- The investigation and reproduction toolkit were completed by me in collaboration with **Gemini Neon**.
