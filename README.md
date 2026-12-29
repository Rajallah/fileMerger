# fileMerger

A fault-tolerant, zero-required-dependency Python CLI that recursively scans a directory, extracts content from code, data, notebooks, and office documents, and compiles everything into clean, LLM-ready Markdown.

Built for feeding codebases, study packs, or mixed-format exports into Gemini, Claude, or local RAG pipelines without crashing on weird encodings, ragged CSVs, missing libraries, or massive files.

---

## Highlights

- **Zero required dependencies:** Works immediately on Python 3.9+ for 45+ code/text extensions, JSON/JSONL, CSV/TSV, and Jupyter `.ipynb` notebooks. Optional parsers (`pypdf`, `python-docx`, `python-pptx`, `openpyxl`, `tqdm`, `markitdown`) load lazily on demand.
- **Fault-tolerant streaming CSV/TSV parser:** Auto-detects encodings, delimiters, `sep=` directives, metadata preamble lines (e.g., Samsung Health exports), and trailing commas without loading huge files into RAM.
- **LLM-optimized output:** Includes an ASCII directory tree, compact non-padded Markdown tables (50–80% smaller), optional raw CSV blocks, empty-column stripping, token estimates, and automatic multi-part splitting (`--split-mb`).
- **Constant-memory execution:** Streams sections to temporary files on disk and uses SHA-256 hashes for deduplication.
- **Rich Office parsing:** Extracts Word headings and tables in document order, PowerPoint tables/grouped shapes/speaker notes, encrypted/scanned PDF notices, and streaming Excel workbooks.

---

## Supported Formats

| Category | Extensions | Dependencies |
|---|---|---|
| **Plain text & docs** | `.txt`, `.md`, `.rst`, `.org`, `.log` | None (stdlib) |
| **Source code & config** | `.py`, `.js`, `.ts`, `.tsx`, `.jsx`, `.java`, `.c`, `.cpp`, `.h`, `.cs`, `.go`, `.rs`, `.rb`, `.php`, `.swift`, `.kt`, `.sql`, `.sh`, `.ps1`, `.yaml`, `.yml`, `.toml`, `.xml`, `.html`, `.css`, `Dockerfile`, `Makefile`, + more | None (stdlib) |
| **Data & notebooks** | `.json`, `.jsonl`, `.ndjson`, `.csv`, `.tsv`, `.ipynb` | None (stdlib) |
| **Spreadsheets** | `.xlsx`, `.xlsm` | `openpyxl` (optional) |
| **PDF** | `.pdf` | `pypdf` (optional) |
| **Word** | `.docx` | `python-docx` (optional) |
| **PowerPoint** | `.pptx` | `python-pptx` (optional) |
| **Extended (`--markitdown`)** | `.xls`, `.epub`, `.msg`, `.rtf`, `.odt`, `.ods`, `.odp` | `markitdown` (optional) |

---

## Installation

```bash
git clone [https://github.com/Rajallah/fileMerger.git](https://github.com/Rajallah/fileMerger.git)
cd fileMerger

# Optional: install parsers for PDF, Word, PowerPoint, Excel, and progress bars
pip install -r requirements.txt
