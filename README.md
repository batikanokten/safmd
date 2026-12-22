# safmd

![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)
![Dependencies: 0](https://img.shields.io/badge/dependencies-0-2ea44f)
![Single File](https://img.shields.io/badge/architecture-single%20file-555555)
![License: MITNC-1.0](https://img.shields.io/badge/license-MITNC--1.0-blue)

Pure Python, zero-dependency `.docx` and `.pdf` to compact UTF-8 Markdown converter for LLM & RAG pipelines.

## Why safmd?

Most document converters pull in megabytes of native wheels, C extensions, or model weights. **safmd** takes the opposite route:

- **Zero `pip install`:** 100% Python standard library.
- **No external runtimes:** No Office/LibreOffice COM automation, no subprocess wrappers, no network calls.
- **Drop-in single file:** Copy `to_md_saf.py` into any air-gapped or locked-down environment and run.
- **Clean LLM/RAG output:** Compact UTF-8 (no BOM, LF line endings), normalized spacing, no decorative noise or metadata banners.

## Highlights

### DOCX Extraction
- Reads XML directly from the archive with `zipfile` and `xml.etree.ElementTree` (never extracts to disk, skips binary media).
- Resolves `word/styles.xml` inheritance (`w:basedOn`) with cycle detection and `w:outlineLvl` mapping.
- Matches both English and Turkish heading/list style names (`Heading 1–9`, `Başlık 1–9`, `Title`, `Subtitle`, `List Bullet`, `List Number`, `Liste`).
- Preserves nested ordered/unordered lists, tracked insertions (`w:ins`), hyperlink labels, and visible field results while dropping deletions (`w:del`) and field instructions (`w:instrText`).
- Emits compact Markdown tables with `gridSpan`/`vMerge` handling, escaped `|` characters, and uniform row widths.

### PDF Extraction (Best-Effort)
- Pure-stdlib indirect object index supporting PDF 1.5+ `/ObjStm` compressed object streams and bounded `/FlateDecode` decompression.
- Resolves catalog -> `/Pages` -> `/Kids` in logical reading order (with sequential fallback warning when needed).
- Font-aware Unicode decoding: per-font `/ToUnicode` CMaps (`bfchar`/`bfrange`), `/Encoding` + `/Differences` glyph maps (full Turkish `ç Ç ğ Ğ ı İ ö Ö ş Ş ü Ü` support), UTF-16 BOM, `cp1252`, and `latin-1` fallbacks.
- Parses simple-font `/Widths` and Type0 `/DescendantFonts` `/W` + `/DW` glyph metrics for accurate span positioning.
- Tracks graphics state (`q`/`Q`/`cm`) and text matrices across the page instead of splitting on `ET`:
  - Rejoins fragmented `BT...ET` kerning/font-switch runs into intact words and numbers.
  - Preserves real line vs. paragraph spacing.
  - Normalizes bullet glyphs (`▪`, `•`, etc.) to Markdown `- ` items.
  - Detects multi-column tabular rows and emits compact Markdown tables.
  - Strips identical running headers/footers repeated across multi-page documents.

### Safe I/O & UX
- Writes atomically via a temporary file in the target directory (never leaves partial `.md` files).
- Avoids accidental overwrites with automatic `_2`, `_3`, ... suffixes unless `--overwrite` is passed.
- Processes batches independently with per-file timing and character counts; exits `0` when all succeed, `1` if any fail.
- Supports Unicode paths, Turkish filenames, and paths with spaces.
- Includes a Windows drag-and-drop launcher (`to_md_saf.bat`) and a lazy `tkinter` file picker fallback when launched with no arguments.

## Usage

### CLI

```bash
python to_md_saf.py report.pdf notes.docx
python to_md_saf.py --overwrite report.pdf
python to_md_saf.py --verbose report.pdf
```

### Windows Drag-and-Drop

Drop one or more `.docx` / `.pdf` files directly onto `to_md_saf.bat`. Output `.md` files are written next to each source file.

### GUI Picker

Run with no arguments (or double-click `to_md_saf.bat`) to open a file picker via `tkinter` (never imported during CLI runs).

## Testing

The test suite generates synthetic `.docx` and `.pdf` fixtures using only the standard library:

```bash
python test_to_md_saf.py
```

## Known Limitations

- **Scanned / image-only PDFs:** No OCR is performed; files without extractable text are rejected rather than producing empty output.
- **Encrypted PDFs:** Rejected cleanly with an error message.
- **Complex layouts:** Multi-column magazine layouts, rotated text, and charts overlaid beside prose may require manual review or a heavier layout engine (e.g., `docling` / `pymupdf4llm`).

## License

MITNC-1.0 ([LICENSE](LICENSE)) © 2026 [batikanokten](https://github.com/batikanokten)
