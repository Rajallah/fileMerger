<div align="center">

# fileMerger

**Compile codebases, notebooks, office docs, and messy data exports into clean, PII-safe, LLM-ready Markdown.**

[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Core Dependencies: Zero](https://img.shields.io/badge/core%20dependencies-zero-2ea44f)](#quick-start)
[![Release](https://img.shields.io/badge/version-2.2.0-blue)](https://github.com/Rajallah/fileMerger/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-lightgrey.svg)](LICENSE)

[Quick Start](#quick-start) · [Recipes](#recipes) · [Supported Formats](#supported-formats) · [CLI Reference](#cli-reference) · [Under the Hood](#under-the-hood) · [Sample Output](#sample-output)

</div>

---

`fileMerger` is a single-file, fault-tolerant Python CLI that recursively walks a directory, extracts text and structure from mixed file types, optionally deduplicates and scrubs PII, and compiles everything into one (or size-split) searchable Markdown document.

Built for dropping entire repositories, study packs, or multi-format exports into **Claude, Gemini, ChatGPT, or local RAG pipelines**—without crashing on broken CSVs, legacy encodings, missing packages, or 500 MB raw sensor dumps.

## Why `fileMerger`?

* **Zero required dependencies.** Runs immediately on Python 3.9+ for 60+ code/config formats, plain text, JSON/JSONL, CSV/TSV, and Jupyter notebooks (`.ipynb`). Office and PDF parsers load lazily—if a package isn't installed, the script skips only that format and prints the exact `pip install` command at the end.
* **Survives real-world CSVs.** Standard parsers choke on metadata banners, trailing commas (such as Samsung Health exports), Excel `sep=` headers, semicolon delimiters, and non-UTF-8 encodings. `fileMerger` streams and normalizes them automatically without loading giant files into RAM.
* **Engineered for LLM context windows.** Ships with compact non-padded Markdown tables (50–80% smaller than padded tables), raw CSV block output, empty-column and glob-based column stripping (`--drop-cols-glob`), date filtering that works in any row order (`--csv-since`), streaming tail slicing (`--csv-tail`), size-ordered output (`--sort size-asc`), JSON minification, approximate token counts, per-file size caps, a 1 MB web-upload truncation warning, and automatic multi-part splitting (`--split-mb`).
* **Privacy-aware by default.** Detects emails, phone numbers, API keys/private keys, GPS/PII columns, and sensitive profile fields—automatically warning you if unredacted PII is found, or masking it cleanly with `--redact`.
* **Constant-memory streaming.** Writes sections to temporary buffers on disk and tracks duplicates via SHA-256 digests rather than holding gigabytes of text in memory.
* **Rich document extraction.** Preserves Word heading hierarchy and tables in document order, extracts PowerPoint tables, grouped shapes, and speaker notes, flags encrypted or scanned PDFs, and optionally includes Jupyter cell outputs.

---

## Quick Start

### 1. Clone and run (no `pip install` required)

```bash
git clone https://github.com/Rajallah/fileMerger.git
cd fileMerger

# Merge the current folder into merged.md
python fileMerger.py
```

### 2. Optional parsers (PDF, Word, PowerPoint, Excel, progress bars)

Install everything in `requirements.txt`, or cherry-pick only the formats you need:

```bash
# All optional parsers
pip install -r requirements.txt

# Or install selectively
pip install pypdf python-docx python-pptx openpyxl tqdm

# Optional: enable Microsoft MarkItDown fallback (--markitdown)
pip install markitdown
```

---

## Recipes

### Pack a codebase for Claude or Gemini
Respects `.gitignore`, prunes build/dependency folders automatically, puts compact files first, and includes an ASCII directory tree at the top:

```bash
python fileMerger.py -d ./my-project -o codebase.md \
  --respect-gitignore \
  --sort size-asc
```

### Tame large, messy data exports (e.g., Samsung Health, analytics dumps)
Skips raw sensor JSON folders, strips empty and metadata/UUID columns, keeps only rows from the given date onward, redacts phone numbers/birth dates/GPS coordinates, and outputs compact CSV blocks ordered smallest-first:

```bash
python fileMerger.py -d "./health-export" -o health.md \
  --exclude jsons \
  --drop-empty-cols \
  --drop-cols-glob "*uuid*" "*pkg_name*" "*extra_data*" "*location_data*" \
  --csv-since 2026-12-01 \
  --table-format csv \
  --sort size-asc \
  --redact \
  --no-dedup
```

To export the full history instead, replace `--csv-since 2026-12-01` with `--csv-limit 0`.

> [!NOTE]
> `--csv-tail N` keeps the last `N` rows **in file order**. Some exports, including Samsung Health's daily activity summary, aren't sorted by date, so use `--csv-since` when you want the most recent data.

### Compile a study pack or research folder
Combines lecture PDFs, PowerPoint decks (including speaker notes), Jupyter notebooks with outputs, and Markdown notes into one searchable file:

```bash
python fileMerger.py -d "./CS-Semester1" -o study_guide.md \
  --include-nb-outputs \
  --verbose
```

### Stay under web LLM upload limits with automatic splitting
Splits output cleanly on file boundaries into `archive_part1.md`, `archive_part2.md`, etc., each with its own Table of Contents and token estimate:

```bash
python fileMerger.py -d ./large-repo -o archive.md --split-mb 1
```

### Audit largest files before merging (dry run)
Lists every matched file sorted largest-first, showing raw sizes and anything that would be skipped by `--max-file-mb`—without writing to disk:

```bash
python fileMerger.py -d ./my-project --respect-gitignore --sort size-desc --dry-run
```

---

## Supported Formats

| Category | Formats | Dependency |
|---|---|---|
| **Plain text & docs** | `.txt`, `.md`, `.markdown`, `.rst`, `.org`, `.log` | None (stdlib) |
| **Source code & config** | 60+ languages & special files (`Dockerfile`, `Makefile`, etc.) | None (stdlib) |
| **Structured data** | `.csv`, `.tsv`, `.json`, `.jsonl`, `.ndjson` | None (stdlib) |
| **Jupyter notebooks** | `.ipynb` (markdown, code, raw cells, optional outputs) | None (stdlib) |
| **Excel workbooks** | `.xlsx`, `.xlsm` (multi-sheet, streaming read-only) | `openpyxl` *(optional)* |
| **PDF documents** | `.pdf` (page markers, encryption & scanned-PDF handling) | `pypdf` *(optional)* |
| **Word documents** | `.docx` (headings, paragraphs, and tables in document order) | `python-docx` *(optional)* |
| **PowerPoint decks** | `.pptx` (slides, tables, grouped shapes, speaker notes) | `python-pptx` *(optional)* |
| **Extended (`--markitdown`)** | `.xls`, `.epub`, `.msg`, `.rtf`, `.odt`, `.ods`, `.odp` | `markitdown` *(optional)* |

<details>
<summary><strong>View all 60+ built-in code, config, and special filenames</strong></summary>

* **Programming:** `.py`, `.pyw`, `.pyi`, `.js`, `.mjs`, `.cjs`, `.ts`, `.tsx`, `.jsx`, `.java`, `.c`, `.h`, `.cpp`, `.cc`, `.cxx`, `.hpp`, `.hh`, `.cs`, `.go`, `.rs`, `.rb`, `.php`, `.swift`, `.kt`, `.kts`, `.scala`, `.r`, `.lua`, `.dart`, `.zig`
* **Web & API:** `.html`, `.htm`, `.css`, `.scss`, `.sass`, `.less`, `.vue`, `.svelte`, `.xml`, `.graphql`, `.gql`, `.proto`
* **Shell, SQL & DevOps:** `.sql`, `.sh`, `.bash`, `.zsh`, `.fish`, `.ps1`, `.bat`, `.cmd`, `.dockerfile`, `.tf`, `.hcl`, `.gradle`, `.cmake`
* **Config & Academic:** `.yaml`, `.yml`, `.toml`, `.ini`, `.cfg`, `.conf`, `.env.example`, `.tex`, `.bib`
* **Extensionless / Special files:** `Dockerfile`, `Makefile`, `GNUmakefile`, `Justfile`, `Procfile`, `CMakeLists.txt`, `requirements.txt`, `LICENSE`, `README`

</details>

---

## CLI Reference

### Input & Output

| Flag | Default | Description |
|---|---|---|
| `-d`, `--directory DIR` | `.` | Root directory to scan |
| `-o`, `--output FILE` | `merged.md` | Output Markdown file path |
| `--sort ORDER` | `path` | File ordering in output & dry-run: `path`, `size-asc`, or `size-desc` |
| `--split-mb MB` | `0` | Split output into `*_partN.md` files of ~`MB` each (`0` = single file) |
| `--dry-run` | *(off)* | Preview discovered files and raw sizes without writing output |
| `--version` | — | Print `fileMerger` version and exit |

### Size & Truncation Controls

| Flag | Default | Description |
|---|---|---|
| `--csv-limit N` | `50` | Max leading rows per CSV/TSV/XLSX/JSONL file (`0` = unlimited). Defaults to unlimited with `--csv-since` |
| `--csv-tail N` | `0` | Keep only the last `N` rows per CSV/TSV/XLSX/JSONL file, in file order (overrides `--csv-limit`) |
| `--csv-since DATE` | *(off)* | Keep only CSV/TSV/XLSX/JSONL rows dated on or after `DATE` (`YYYY-MM-DD` or `"YYYY-MM-DD HH:MM"`), in any row order |
| `--csv-date-col PAT ...` | *(auto)* | Column name(s) or glob(s) to try first as the date column for `--csv-since` |
| `--json-limit N` | `50000` | Max characters per JSON file (`0` = unlimited) |
| `--max-file-mb MB` | `25` | Skip individual files larger than `MB` (`0` = unlimited) |

### Formatting, Privacy & Extraction

| Flag | Default | Description |
|---|---|---|
| `--table-format FMT` | `compact-md` | Table output style: `compact-md`, `markdown` (padded), or `csv` (smallest) |
| `--drop-empty-cols` | *(off)* | Strip columns that are 100% empty in CSV/TSV/XLSX tables |
| `--drop-cols-glob PAT ...` | *(none)* | Drop CSV/TSV/XLSX columns whose name matches any glob (e.g. `"*uuid*" "*pkg_name*"`) |
| `--compact-json` | *(off)* | Minify JSON instead of pretty-printing with indentation |
| `--include-nb-outputs` | *(off)* | Include text and error outputs from Jupyter notebook cells |
| `--redact` | *(off)* | Mask emails, phone numbers, secrets, GPS/PII columns, and sensitive profile rows |
| `--no-tree` | *(off)* | Omit the Directory Tree section at the top of the document |
| `--markitdown` | *(off)* | Use [`microsoft/markitdown`](https://github.com/microsoft/markitdown) (if installed) for extra formats & error fallbacks |

### Filtering

| Flag | Default | Description |
|---|---|---|
| `--exclude DIR ...` | *(defaults)* | Additional directory names to prune during scan |
| `--only-ext EXT ...` | *(all)* | Include only listed extensions (e.g. `--only-ext .py .md`) |
| `--exclude-ext EXT ...` | *(none)* | Skip listed extensions (e.g. `--exclude-ext .json .log`) |
| `--include-glob PAT ...` | *(all)* | Include only files matching at least one glob pattern |
| `--exclude-glob PAT ...` | *(none)* | Skip files or directories matching any glob pattern |
| `--respect-gitignore` | *(off)* | Honor ignore rules from the target root's `.gitignore` |
| `--max-depth N` | `0` | Maximum recursion depth (`0` = unlimited) |

### Deduplication & Logging

| Flag | Default | Description |
|---|---|---|
| `--no-dedup` | *(off)* | Disable duplicate content removal |
| `--dedup-min-chars N` | `40` | Minimum length for intra-document block deduplication |
| `-v`, `--verbose` | *(off)* | Print status for every discovered file |
| `-q`, `--quiet` | *(off)* | Suppress all output except errors |

<details>
<summary><strong>Default excluded directories (automatically pruned)</strong></summary>

`.git`, `.hg`, `.svn`, `__pycache__`, `.mypy_cache`, `.pytest_cache`, `.ruff_cache`, `.tox`, `.nox`, `node_modules`, `.venv`, `venv`, `env`, `.env`, `dist`, `build`, `target`, `out`, `.next`, `.nuxt`, `.cache`, `.idea`, `.vscode`, `.gradle`, `coverage`, `htmlcov`

*(Exclusion checks only apply inside the scanned `--directory`, so parent folders outside your target path won't interfere. `fileMerger.py`, the output file, and any prior `*_partN.md` split files are also excluded dynamically.)*

</details>

---

## Under the Hood

* **Streaming CSV/TSV recovery:** Sniffs delimiters across lines 2–20, honors Excel `sep=` headers, detects and skips single-line metadata banners, trims trailing-comma empty fields (when ≥80% of rows share an extra empty trailing column), normalizes ragged rows, and streams in constant memory for both `--csv-limit` (head) and `--csv-tail` (tail via `collections.deque`).
* **Date filtering:** `--csv-since` picks a date column per table (`start_time`, `day_time`, `date`, `timestamp`, and similar) and confirms that at least 80% of its sampled values parse as dates. It reads year-first dates and 10/13-digit Unix timestamps, compares them as written (no time zone conversion), and runs before `--csv-limit` or `--csv-tail`. Rows without a readable date and tables without a date column are kept and noted in the output; tables with nothing new are skipped.
* **Encoding fallback & binary guard:** Detects UTF-8/UTF-16/UTF-32 BOMs, rejects binary files via null-byte inspection, and cascades through `utf-8-sig → utf-8 → cp1252 → cp1256 → latin-1`.
* **Built-in PII detection & redaction:** Scans tabular headers for sensitive columns (`phone`, `mobile`, `email`, `birth`, `dob`, `ssn`, `passport`, `latitude`, `longitude`, `address`, `ip_address`), inspects key/value profile tables (such as `user_profile.csv`), and runs text regex passes for emails, international/local phone numbers, private key blocks, and common API tokens (`sk-`, `ghp_`, `AKIA`, `AIza`, `xox*`). Prints a passive privacy heads-up if PII is found while `--redact` is off.
* **Fast-path JSON truncation:** When `--json-limit` is active on a multi-megabyte JSON file, `fileMerger` slices the preview directly from disk instead of parsing the entire JSON tree into memory.
* **Collision-safe code fences:** Automatically widens backtick fences (` ```` `) whenever a file's contents already contain triple backticks, keeping rendered Markdown intact.
* **SHA-256 deduplication:** Lowercases and whitespace-normalizes blocks before hashing them to 32-byte digests. Intra-document extractors (Word, PowerPoint, notebooks) enforce `--dedup-min-chars` (default `40`) so short headings or repeated labels like `"Summary"` are never stripped.
* **Honest failure & size reporting:** Files that fail extraction, exceed `--max-file-mb`, or require a missing optional package are never counted as included—they are summarized cleanly in a dedicated `Warnings & Errors` section at the end of the output, and outputs exceeding `1 MB` (~250k+ tokens) trigger a web-LLM truncation heads-up.

---

## Sample Output

````markdown
# Merged Document

## Directory Tree

```text
.
├── src/
│   ├── app.py
│   └── utils.py
├── data/
│   └── metrics.csv
└── README.md
```

## Table of Contents

- [README.md](#readmemd)
- [data/metrics.csv](#datametricscsv)
- [src/app.py](#srcapppy)
- [src/utils.py](#srcutilspy)

---

## data/metrics.csv

| date | steps | avg_hr |
|---|---|---|
| 2026-12-29 | 11420 | 64 |
| 2026-12-30 | 9850 | 62 |

---

## src/app.py

```python
def main() -> None:
    print("Hello, world!")
```

---

## Statistics

- Source directory: `/path/to/project`
- Sort order: `path`
- Files discovered: 4
- Files processed: 4
- Files included (this document): 4
- Duplicate blocks removed: 0
- Estimated tokens (body): ~1,420
````

---

## Relationship to `microsoft/markitdown`

[`microsoft/markitdown`](https://github.com/microsoft/markitdown) is a dedicated **1-to-1 document converter** with broad enterprise and multimedia support (audio transcription, image captioning, Outlook `.msg`, EPUB, Azure Document Intelligence, and an MCP server).

`fileMerger` focuses on the **many-to-1 compilation layer**: fast pruned directory walking, codebase packaging, streaming fault-tolerant CSV/TSV handling, column filtering, PII redaction, deduplication, token estimation, and size splitting—with zero required dependencies. The two work together: install `markitdown` and pass `--markitdown` to unlock `.epub`, `.msg`, `.rtf`, `.xls`, and OpenDocument formats inside `fileMerger` merges.

---

## License

MIT — see [LICENSE](LICENSE) for details.
