#!/usr/bin/env python3
"""
fileMerger v2.2 — Fault-Tolerant Universal File-to-Markdown Compiler
====================================================================
Recursively scans a directory, extracts text from code, data, notebook,
and document files, optionally deduplicates and redacts PII, and compiles
everything into one (or size-split) LLM-ready Markdown document.

Zero required third-party dependencies for text, code, JSON/JSONL, CSV/TSV,
and Jupyter notebooks (.ipynb). Optional libraries (pypdf, python-docx,
python-pptx, openpyxl, tqdm, markitdown) are loaded lazily on demand.
"""

from __future__ import annotations

import argparse
import codecs
from collections import deque
import csv
import fnmatch
import hashlib
import io
import json
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from itertools import chain, islice
from pathlib import Path
from typing import Iterable, Iterator, Optional

__version__ = "2.2.0"

# ---------------------------------------------------------------------------
# Format & Language Registry
# ---------------------------------------------------------------------------

CODE_LANGUAGES: dict[str, str] = {
    ".py": "python",
    ".pyw": "python",
    ".pyi": "python",
    ".js": "javascript",
    ".mjs": "javascript",
    ".cjs": "javascript",
    ".ts": "typescript",
    ".tsx": "tsx",
    ".jsx": "jsx",
    ".java": "java",
    ".c": "c",
    ".h": "c",
    ".cpp": "cpp",
    ".cc": "cpp",
    ".cxx": "cpp",
    ".hpp": "cpp",
    ".hh": "cpp",
    ".cs": "csharp",
    ".go": "go",
    ".rs": "rust",
    ".rb": "ruby",
    ".php": "php",
    ".swift": "swift",
    ".kt": "kotlin",
    ".kts": "kotlin",
    ".scala": "scala",
    ".r": "r",
    ".lua": "lua",
    ".dart": "dart",
    ".zig": "zig",
    ".sql": "sql",
    ".sh": "bash",
    ".bash": "bash",
    ".zsh": "zsh",
    ".fish": "fish",
    ".ps1": "powershell",
    ".bat": "batch",
    ".cmd": "batch",
    ".yaml": "yaml",
    ".yml": "yaml",
    ".toml": "toml",
    ".ini": "ini",
    ".cfg": "ini",
    ".conf": "ini",
    ".xml": "xml",
    ".html": "html",
    ".htm": "html",
    ".css": "css",
    ".scss": "scss",
    ".sass": "sass",
    ".less": "less",
    ".vue": "vue",
    ".svelte": "svelte",
    ".graphql": "graphql",
    ".gql": "graphql",
    ".proto": "protobuf",
    ".dockerfile": "dockerfile",
    ".tf": "hcl",
    ".hcl": "hcl",
    ".tex": "latex",
    ".bib": "bibtex",
    ".gradle": "groovy",
    ".cmake": "cmake",
    ".env.example": "dotenv",
}

SPECIAL_FILENAMES: dict[str, str] = {
    "dockerfile": "dockerfile",
    "makefile": "makefile",
    "gnumakefile": "makefile",
    "justfile": "make",
    "procfile": "yaml",
    "cmakelists.txt": "cmake",
    "requirements.txt": "text",
    "license": "text",
    "readme": "markdown",
}

PLAIN_TEXT_EXTENSIONS: set[str] = {
    ".txt",
    ".md",
    ".markdown",
    ".rst",
    ".org",
    ".log",
}

STRUCTURED_EXTENSIONS: set[str] = {
    ".json",
    ".jsonl",
    ".ndjson",
    ".csv",
    ".tsv",
    ".xlsx",
    ".xlsm",
    ".pdf",
    ".docx",
    ".pptx",
    ".ipynb",
}

MARKITDOWN_EXTRA_EXTENSIONS: set[str] = {
    ".xls",
    ".epub",
    ".msg",
    ".rtf",
    ".odt",
    ".ods",
    ".odp",
}

SUPPORTED_EXTENSIONS: set[str] = (
    PLAIN_TEXT_EXTENSIONS
    | STRUCTURED_EXTENSIONS
    | set(CODE_LANGUAGES.keys())
)

DEFAULT_EXCLUDE_DIRS: set[str] = {
    ".git",
    ".hg",
    ".svn",
    "__pycache__",
    ".mypy_cache",
    ".pytest_cache",
    ".ruff_cache",
    ".tox",
    ".nox",
    "node_modules",
    ".venv",
    "venv",
    "env",
    ".env",
    "dist",
    "build",
    "target",
    "out",
    ".next",
    ".nuxt",
    ".cache",
    ".idea",
    ".vscode",
    ".gradle",
    "coverage",
    "htmlcov",
}

ENCODING_CANDIDATES: tuple[str, ...] = (
    "utf-8-sig",
    "utf-8",
    "cp1252",
    "cp1256",
    "latin-1",
)

# ---------------------------------------------------------------------------
# PII Patterns & Column Keywords
# ---------------------------------------------------------------------------

PII_COL_KEYWORDS: tuple[str, ...] = (
    "phone",
    "mobile",
    "email",
    "e_mail",
    "birth",
    "dob",
    "ssn",
    "passport",
    "latitude",
    "longitude",
    "street_address",
    "home_address",
    "ip_address",
)

PII_KV_KEYWORDS: tuple[str, ...] = PII_COL_KEYWORDS + (
    "birthday",
    "full_name",
    "user_name",
    "nickname",
    "account_id",
)

_RE_PRIVATE_KEY = re.compile(
    r"-----BEGIN [A-Z0-9 ]+PRIVATE KEY-----[\s\S]*?-----END [A-Z0-9 ]+PRIVATE KEY-----"
)
_RE_SECRET_TOKEN = re.compile(
    r"\b(?:"
    r"sk-[A-Za-z0-9_-]{20,}"
    r"|gh[pousr]_[A-Za-z0-9]{30,}"
    r"|github_pat_[A-Za-z0-9_]{20,}"
    r"|AKIA[0-9A-Z]{16}"
    r"|AIza[0-9A-Za-z_-]{35}"
    r"|xox[baprs]-[0-9A-Za-z-]{10,}"
    r")\b"
)
_RE_EMAIL = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
_RE_INTL_PHONE = re.compile(
    r"(?<![\w./-])\+[1-9]\d{0,2}(?:[\s.-]?\(?\d{1,4}\)?){2,4}(?![\w.-])"
)
_RE_LOCAL_PHONE = re.compile(
    r"(?<![\w./-])(?:\(\d{3}\)\s?|\d{3}[-.])\d{3}[-.]\d{4}(?![\w.-])"
)


# ---------------------------------------------------------------------------
# Data Structures
# ---------------------------------------------------------------------------

@dataclass
class MergeConfig:
    directory: Path
    output: Path
    csv_limit: int = 50
    csv_tail: int = 0
    csv_since: Optional[datetime] = None
    csv_date_cols: list[str] = field(default_factory=list)
    json_limit: int = 50_000
    max_file_mb: float = 25.0
    split_mb: float = 0.0
    table_format: str = "compact-md"  # compact-md | markdown | csv
    drop_empty_cols: bool = False
    drop_cols_globs: list[str] = field(default_factory=list)
    compact_json: bool = False
    include_nb_outputs: bool = False
    sort_by: str = "path"  # path | size-asc | size-desc
    redact: bool = False
    exclude_dirs: set[str] = field(default_factory=set)
    only_ext: set[str] = field(default_factory=set)
    exclude_ext: set[str] = field(default_factory=set)
    include_globs: list[str] = field(default_factory=list)
    exclude_globs: list[str] = field(default_factory=list)
    respect_gitignore: bool = False
    max_depth: int = 0
    dedup_enabled: bool = True
    dedup_min_chars: int = 40
    include_tree: bool = True
    use_markitdown: bool = False
    dry_run: bool = False
    verbose: bool = False
    quiet: bool = False


@dataclass
class ExtractResult:
    content: str = ""
    status: str = "ok"  # ok | empty | duplicate | skipped_size | skipped_binary | error | missing_dep
    note: str = ""
    truncated: bool = False
    missing_package: str = ""
    redactions: int = 0
    pii_hits: dict[str, int] = field(default_factory=dict)


@dataclass
class RunStats:
    discovered: int = 0
    processed: int = 0
    included: int = 0
    empty_or_dup: int = 0
    skipped_size: int = 0
    skipped_binary: int = 0
    failed: int = 0
    truncated: int = 0
    redactions: int = 0
    pii_findings: dict[str, int] = field(default_factory=dict)
    missing_packages: set[str] = field(default_factory=set)
    errors: list[tuple[str, str]] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Deduplication (SHA-256 hashed, constant memory per block)
# ---------------------------------------------------------------------------

def _normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text.lower()).strip()


class Deduplicator:
    """Memory-efficient content deduplicator using SHA-256 digests."""

    def __init__(self, min_chars: int = 40) -> None:
        self._seen: set[bytes] = set()
        self.min_chars: int = max(0, min_chars)
        self.duplicates_removed: int = 0

    def is_new(self, text: str, *, enforce_min_len: bool = False) -> bool:
        key = _normalize(text)
        if not key:
            return False
        if enforce_min_len and len(key) < self.min_chars:
            return True
        digest = hashlib.sha256(key.encode("utf-8")).digest()
        if digest in self._seen:
            self.duplicates_removed += 1
            return False
        self._seen.add(digest)
        return True


# ---------------------------------------------------------------------------
# PII Scanning & Redaction Helpers
# ---------------------------------------------------------------------------

def _merge_hits(target: dict[str, int], extra: dict[str, int]) -> None:
    for k, v in extra.items():
        if v > 0:
            target[k] = target.get(k, 0) + v


def _is_pii_name(name: str, keywords: tuple[str, ...] = PII_COL_KEYWORDS) -> bool:
    low = name.strip().lower()
    return any(k in low for k in keywords)


def _process_table_pii(
    headers: list[str],
    rows: list[list[object]],
    redact: bool,
) -> tuple[list[list[object]], int, dict[str, int]]:
    """Detect (and optionally redact) sensitive columns and key/value PII rows."""
    redactions = 0
    hits: dict[str, int] = {}
    if not headers or not rows:
        return rows, redactions, hits

    out_rows = [list(r) for r in rows] if redact else rows

    # 1. Sensitive columns (e.g., latitude, longitude, phone, birth_date, email)
    for col_idx, col_name in enumerate(headers):
        if not _is_pii_name(col_name, PII_COL_KEYWORDS):
            continue
        non_empty = 0
        for row in out_rows:
            if col_idx < len(row) and row[col_idx] is not None and str(row[col_idx]).strip():
                non_empty += 1
                if redact:
                    row[col_idx] = "[REDACTED_FIELD]"
                    redactions += 1
        if non_empty > 0:
            hits["sensitive_columns"] = hits.get("sensitive_columns", 0) + 1

    # 2. Key-value profile tables (e.g., Samsung Health user_profile.csv)
    key_idx = next(
        (i for i, h in enumerate(headers) if h.split(".")[-1].strip().lower() == "key"),
        None,
    )
    val_idx = next(
        (
            i
            for i, h in enumerate(headers)
            if h.split(".")[-1].strip().lower() in ("value", "text_value", "string_value")
        ),
        None,
    )
    if key_idx is not None and val_idx is not None:
        for row in out_rows:
            if key_idx < len(row) and val_idx < len(row):
                k_str = str(row[key_idx] or "")
                v_str = str(row[val_idx] or "").strip()
                if v_str and _is_pii_name(k_str, PII_KV_KEYWORDS):
                    hits["sensitive_profile_fields"] = (
                        hits.get("sensitive_profile_fields", 0) + 1
                    )
                    if redact:
                        row[val_idx] = "[REDACTED_VALUE]"
                        redactions += 1

    return out_rows, redactions, hits


def scan_or_redact_text(
    text: str, redact: bool
) -> tuple[str, int, dict[str, int]]:
    """Scan text for emails, phone numbers, and secrets; redact if enabled."""
    redactions = 0
    hits: dict[str, int] = {}

    def _apply(
        pattern: re.Pattern[str],
        label: str,
        placeholder: str,
        src: str,
        validator=None,
    ) -> str:
        nonlocal redactions
        count = 0

        def _repl(match: re.Match[str]) -> str:
            nonlocal count, redactions
            matched = match.group(0)
            if validator is not None and not validator(matched):
                return matched
            count += 1
            if redact:
                redactions += 1
                return placeholder
            return matched

        updated = pattern.sub(_repl, src) if redact else src
        if not redact:
            for m in pattern.finditer(src):
                if validator is None or validator(m.group(0)):
                    count += 1
        if count > 0:
            hits[label] = hits.get(label, 0) + count
        return updated

    def _valid_intl_phone(s: str) -> bool:
        digits = sum(c.isdigit() for c in s)
        return 8 <= digits <= 15

    text = _apply(_RE_PRIVATE_KEY, "private_keys", "[REDACTED_PRIVATE_KEY]", text)
    text = _apply(_RE_SECRET_TOKEN, "secrets", "[REDACTED_SECRET]", text)
    text = _apply(_RE_EMAIL, "emails", "[REDACTED_EMAIL]", text)
    text = _apply(
        _RE_INTL_PHONE, "phones", "[REDACTED_PHONE]", text, validator=_valid_intl_phone
    )
    text = _apply(_RE_LOCAL_PHONE, "phones", "[REDACTED_PHONE]", text)

    return text, redactions, hits


# ---------------------------------------------------------------------------
# Encoding, Binary Detection & Markdown Formatting Helpers
# ---------------------------------------------------------------------------

def detect_encoding(path: Path, sample_bytes: int = 65_536) -> Optional[str]:
    """
    Detect a readable text encoding from the file header.
    Returns None if the file appears to be binary.
    """
    with open(path, "rb") as fh:
        raw = fh.read(sample_bytes)

    if not raw:
        return "utf-8"

    if raw.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"
    if raw.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        return "utf-32"
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return "utf-16"

    if b"\x00" in raw[:8192]:
        return None

    for enc in ENCODING_CANDIDATES:
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue

    return "latin-1"


def read_text_safe(
    path: Path, max_chars: int = 0
) -> tuple[Optional[str], Optional[str]]:
    enc = detect_encoding(path)
    if enc is None:
        return None, None

    with open(path, "r", encoding=enc, errors="replace") as fh:
        text = fh.read(max_chars) if max_chars > 0 else fh.read()
    return text, enc


def make_fence(content: str, lang: str = "") -> str:
    """Wrap *content* in a backtick fence guaranteed not to collide with inner backticks."""
    runs = re.findall(r"`+", content)
    fence_len = max((len(r) for r in runs), default=2) + 1
    fence_len = max(3, fence_len)
    fence = "`" * fence_len
    return f"{fence}{lang}\n{content}\n{fence}"


def _clean_md_cell(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    text = text.replace("|", "\\|")
    return text.strip()


def format_table(
    headers: list[str],
    rows: list[list[object]],
    table_format: str = "compact-md",
) -> str:
    """Format tabular data as compact Markdown, padded Markdown, or fenced CSV."""
    if not headers and not rows:
        return ""

    if table_format == "csv":
        buf = io.StringIO()
        writer = csv.writer(buf, lineterminator="\n")
        if headers:
            writer.writerow(headers)
        for row in rows:
            writer.writerow(["" if v is None else v for v in row])
        return make_fence(buf.getvalue().rstrip("\n"), "csv")

    clean_headers = [_clean_md_cell(h) for h in headers]
    clean_rows = [[_clean_md_cell(c) for c in row] for row in rows]

    if table_format == "markdown":
        widths = [max(len(h), 3) for h in clean_headers]
        for row in clean_rows:
            for i, cell in enumerate(row):
                if i < len(widths) and len(cell) > widths[i]:
                    widths[i] = len(cell)

        def fmt_row(cells: list[str]) -> str:
            padded = [cells[i].ljust(widths[i]) for i in range(len(widths))]
            return "| " + " | ".join(padded) + " |"

        sep = "|-" + "-|-".join("-" * w for w in widths) + "-|"
        lines = [fmt_row(clean_headers), sep]
        lines.extend(fmt_row(r) for r in clean_rows)
        return "\n".join(lines)

    lines = [
        "| " + " | ".join(clean_headers) + " |",
        "|" + "|".join("---" for _ in clean_headers) + "|",
    ]
    for row in clean_rows:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def make_anchor(heading: str, used: dict[str, int]) -> str:
    """Generate a GitHub-flavored Markdown anchor slug with collision numbering."""
    slug = heading.strip().lower()
    slug = re.sub(r"[^\w\s-]", "", slug)
    slug = re.sub(r"\s+", "-", slug)
    count = used.get(slug, 0)
    used[slug] = count + 1
    return slug if count == 0 else f"{slug}-{count}"


def build_directory_tree(relative_paths: list[str]) -> str:
    """Render a clean ASCII directory tree for included files."""
    tree: dict = {}
    for rel in relative_paths:
        node = tree
        for part in rel.split("/"):
            node = node.setdefault(part, {})

    lines: list[str] = ["."]

    def _walk(node: dict, prefix: str = "") -> None:
        items = sorted(node.items(), key=lambda kv: (len(kv[1]) == 0, kv[0].lower()))
        for idx, (name, children) in enumerate(items):
            is_last = idx == len(items) - 1
            connector = "└── " if is_last else "├── "
            suffix = "/" if children else ""
            lines.append(f"{prefix}{connector}{name}{suffix}")
            if children:
                extension = "    " if is_last else "│   "
                _walk(children, prefix + extension)

    _walk(tree)
    return "\n".join(lines)


def format_size(num_bytes: int) -> str:
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.2f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024
    return f"{size:.2f} GB"


def estimate_tokens(char_count: int) -> int:
    return max(1, char_count // 4) if char_count > 0 else 0


# ---------------------------------------------------------------------------
# .gitignore Matcher (stdlib-only)
# ---------------------------------------------------------------------------

class GitIgnoreMatcher:
    """Lightweight .gitignore pattern matcher rooted at the scan directory."""

    def __init__(self, root: Path) -> None:
        self.rules: list[tuple[bool, bool, str]] = []
        gitignore = root / ".gitignore"
        if gitignore.is_file():
            text, _ = read_text_safe(gitignore)
            if text:
                self._parse(text)

    def _parse(self, text: str) -> None:
        for raw_line in text.splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            negated = line.startswith("!")
            if negated:
                line = line[1:]
            dir_only = line.endswith("/")
            if dir_only:
                line = line.rstrip("/")
            line = line.lstrip("/")
            if line:
                self.rules.append((negated, dir_only, line))

    def is_ignored(self, rel_posix: str, is_dir: bool) -> bool:
        if not self.rules:
            return False
        name = rel_posix.rsplit("/", 1)[-1]
        ignored = False
        for negated, dir_only, pattern in self.rules:
            if dir_only and not is_dir:
                if not any(
                    fnmatch.fnmatch(part, pattern)
                    for part in rel_posix.split("/")[:-1]
                ):
                    continue
                matched = True
            elif "/" in pattern:
                matched = fnmatch.fnmatch(rel_posix, pattern)
            else:
                matched = fnmatch.fnmatch(name, pattern) or fnmatch.fnmatch(
                    rel_posix, pattern
                )
            if matched:
                ignored = not negated
        return ignored


# ---------------------------------------------------------------------------
# Tabular Filtering Helpers
# ---------------------------------------------------------------------------

def _filter_columns_by_glob(
    headers: list[str],
    rows: list[list[object]],
    patterns: list[str],
) -> tuple[list[str], list[list[object]], int]:
    if not patterns or not headers:
        return headers, rows, 0

    low_pats = [p.lower() for p in patterns]
    keep_indices: list[int] = []
    for i, h in enumerate(headers):
        h_low = h.lower()
        h_short = h_low.split(".")[-1]
        if any(
            fnmatch.fnmatch(h_low, pat) or fnmatch.fnmatch(h_short, pat)
            for pat in low_pats
        ):
            continue
        keep_indices.append(i)

    dropped = len(headers) - len(keep_indices)
    if dropped == 0:
        return headers, rows, 0

    new_headers = [headers[i] for i in keep_indices]
    new_rows = [[row[i] for i in keep_indices if i < len(row)] for row in rows]
    return new_headers, new_rows, dropped


def _drop_empty_columns(
    headers: list[str], rows: list[list[object]]
) -> tuple[list[str], list[list[object]], int]:
    if not rows or not headers:
        return headers, rows, 0
    keep_indices = [
        i
        for i in range(len(headers))
        if any(
            row[i] is not None and str(row[i]).strip() != ""
            for row in rows
            if i < len(row)
        )
    ]
    if not keep_indices:
        return headers, rows, 0
    dropped = len(headers) - len(keep_indices)
    new_headers = [headers[i] for i in keep_indices]
    new_rows = [[row[i] for i in keep_indices] for row in rows]
    return new_headers, new_rows, dropped


# ---------------------------------------------------------------------------
# Date Filtering (--csv-since)
# ---------------------------------------------------------------------------

# Checked in this order against the last dotted segment of each column name.
DATE_COL_NAMES: tuple[str, ...] = (
    "start_time",
    "day_time",
    "start_date",
    "date",
    "datetime",
    "date_time",
    "timestamp",
    "day",
    "time",
    "created_at",
)
DATE_COL_SUFFIXES: tuple[str, ...] = ("_date", "_time", "_timestamp", "_at")
# Bookkeeping, end-of-event, and birthday columns are never picked automatically.
DATE_COL_IGNORED_PREFIXES: tuple[str, ...] = (
    "create",
    "update",
    "modif",
    "end_",
    "birth",
)
DATE_SAMPLE_ROWS = 200

_RE_DATE = re.compile(
    r"(\d{4})([-/.])(\d{1,2})\2(\d{1,2})"
    r"(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?|$)"
)
_RE_COMPACT_DATE = re.compile(r"((?:19|20)\d{2})(\d{2})(\d{2})")
_RE_EPOCH = re.compile(r"(\d{10}|\d{13})(?:\.0*)?")


def parse_date_value(value: object) -> Optional[datetime]:
    """
    Parse a year-first date, a datetime object, or a 10/13-digit Unix timestamp.

    UTC offsets are ignored: values are compared exactly as written in the file.
    Day-first and month-first dates are ambiguous, so they are not recognized.
    """
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if value is None or isinstance(value, bool):
        return None

    text = str(value).strip()
    try:
        match = _RE_DATE.match(text)
        if match:
            year, _, month, day, hour, minute, second = match.groups()
            return datetime(
                int(year), int(month), int(day),
                int(hour or 0), int(minute or 0), int(second or 0),
            )
        match = _RE_COMPACT_DATE.fullmatch(text)
        if match:
            return datetime(*(int(part) for part in match.groups()))
        match = _RE_EPOCH.fullmatch(text)
        if match:
            digits = match.group(1)
            seconds = int(digits) / (1000 if len(digits) == 13 else 1)
            return datetime(1970, 1, 1) + timedelta(seconds=seconds)
    except (ValueError, OverflowError):
        return None
    return None


def _date_arg(text: str) -> datetime:
    parsed = parse_date_value(text)
    if parsed is None:
        raise argparse.ArgumentTypeError(
            f"'{text}' is not a valid date; use YYYY-MM-DD or \"YYYY-MM-DD HH:MM\""
        )
    return parsed


def _short_name(name: str) -> str:
    return name.split(".")[-1].strip().lower()


def find_date_column(
    names: list[str], sample: list[list[object]], patterns: list[str]
) -> Optional[int]:
    """Return the index of the best date column, or None if no column qualifies."""
    shorts = [_short_name(n) for n in names]
    candidates: list[int] = []
    for pat in (p.lower() for p in patterns):
        candidates += [
            i
            for i, n in enumerate(names)
            if fnmatch.fnmatch(n.strip().lower(), pat) or fnmatch.fnmatch(shorts[i], pat)
        ]
    for known in DATE_COL_NAMES:
        candidates += [i for i, short in enumerate(shorts) if short == known]
    candidates += [
        i
        for i, short in enumerate(shorts)
        if short.endswith(DATE_COL_SUFFIXES)
        and not short.startswith(DATE_COL_IGNORED_PREFIXES)
    ]

    for idx in dict.fromkeys(candidates):
        values = [
            row[idx]
            for row in sample
            if idx < len(row) and row[idx] is not None and str(row[idx]).strip()
        ]
        parsed = sum(parse_date_value(v) is not None for v in values)
        if values and parsed >= 0.8 * len(values):
            return idx
    return None


class DateFilter:
    """Streams rows dated on or after `since`. Rows without a readable date are kept."""

    def __init__(self, since: datetime, patterns: list[str]) -> None:
        self.since = since
        self.patterns = patterns
        self.column: Optional[str] = None
        self.total = 0
        self.kept = 0
        self.undated = 0

    def _keep(self, value: object) -> bool:
        self.total += 1
        parsed = parse_date_value(value)
        if parsed is not None and parsed < self.since:
            return False
        self.undated += parsed is None
        self.kept += 1
        return True

    def rows(
        self, headers: list[str], rows: Iterable[list[object]]
    ) -> Iterator[list[object]]:
        stream = iter(rows)
        sample = list(islice(stream, DATE_SAMPLE_ROWS))
        idx = find_date_column(headers, sample, self.patterns)
        if idx is not None:
            self.column = headers[idx]
        for row in chain(sample, stream):
            if idx is None or self._keep(row[idx] if idx < len(row) else None):
                yield row

    def json_lines(self, lines: Iterable[str]) -> Iterator[str]:
        def _load(line: str) -> dict:
            try:
                obj = json.loads(line)
            except ValueError:
                return {}
            return obj if isinstance(obj, dict) else {}

        stream = iter(lines)
        sample = list(islice(stream, DATE_SAMPLE_ROWS))
        records = [_load(line) for line in sample]
        keys = list(dict.fromkeys(k for rec in records for k in rec))
        idx = find_date_column(
            keys, [[rec.get(k) for k in keys] for rec in records], self.patterns
        )
        if idx is not None:
            self.column = keys[idx]
        for line in chain(sample, stream):
            if self.column is None or self._keep(_load(line).get(self.column)):
                yield line

    @property
    def nothing_new(self) -> bool:
        return self.column is not None and self.total > 0 and self.kept == 0

    @property
    def label(self) -> str:
        fmt = "%Y-%m-%d" if self.since.time() == datetime.min.time() else "%Y-%m-%d %H:%M:%S"
        return self.since.strftime(fmt)

    def note(self) -> str:
        if self.column is None:
            return "*No date column found: --csv-since was not applied.*"
        text = (
            f"*Rows since {self.label} (by `{self.column}`): "
            f"{self.kept:,} of {self.total:,}"
        )
        if self.undated:
            text += f", including {self.undated:,} without a readable date"
        return text + ".*"


def make_date_filter(cfg: MergeConfig) -> Optional[DateFilter]:
    return DateFilter(cfg.csv_since, cfg.csv_date_cols) if cfg.csv_since else None


# ---------------------------------------------------------------------------
# Per-Format Extractors
# ---------------------------------------------------------------------------

def extract_text_or_code(
    path: Path, dedup: Optional[Deduplicator], lang: str = ""
) -> ExtractResult:
    text, _ = read_text_safe(path)
    if text is None:
        return ExtractResult(status="skipped_binary", note="Binary file detected")

    text = text.strip()
    if not text:
        return ExtractResult(status="empty")

    if dedup is not None and not dedup.is_new(text):
        return ExtractResult(status="duplicate")

    content = make_fence(text, lang) if lang else text
    return ExtractResult(content=content, status="ok")


def extract_json(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    file_size = path.stat().st_size

    if cfg.json_limit > 0 and file_size > max(cfg.json_limit * 4, 2_000_000):
        preview, _ = read_text_safe(path, max_chars=cfg.json_limit)
        if preview is None:
            return ExtractResult(status="skipped_binary")
        if dedup is not None and not dedup.is_new(preview):
            return ExtractResult(status="duplicate")
        note = (
            f"\n\n*JSON truncated before full parse: showing first "
            f"{cfg.json_limit:,} characters of a {format_size(file_size)} file.*"
        )
        return ExtractResult(
            content=make_fence(preview, "json") + note,
            status="ok",
            truncated=True,
        )

    raw, _ = read_text_safe(path)
    if raw is None:
        return ExtractResult(status="skipped_binary")
    if not raw.strip():
        return ExtractResult(status="empty")

    try:
        data = json.loads(raw)
        if cfg.compact_json:
            text = json.dumps(data, separators=(",", ":"), ensure_ascii=False)
        else:
            text = json.dumps(data, indent=2, ensure_ascii=False)
    except json.JSONDecodeError as exc:
        return ExtractResult(status="error", note=f"Could not parse JSON: {exc}")

    truncated = False
    if cfg.json_limit > 0 and len(text) > cfg.json_limit:
        preview = text[: cfg.json_limit]
        block = (
            make_fence(preview, "json")
            + f"\n\n*JSON truncated: showing first {cfg.json_limit:,} of "
            f"{len(text):,} characters.*"
        )
        truncated = True
    else:
        block = make_fence(text, "json")

    if dedup is not None and not dedup.is_new(text):
        return ExtractResult(status="duplicate")

    return ExtractResult(content=block, status="ok", truncated=truncated)


def extract_jsonl(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    enc = detect_encoding(path)
    if enc is None:
        return ExtractResult(status="skipped_binary")

    truncated = False
    total_records = 0
    date_filter = make_date_filter(cfg)

    def _lines(fh: Iterable[str]) -> Iterable[str]:
        lines = (stripped for stripped in map(str.strip, fh) if stripped)
        return date_filter.json_lines(lines) if date_filter else lines

    if cfg.csv_tail > 0:
        tail_buf: deque[str] = deque(maxlen=cfg.csv_tail)
        with open(path, "r", encoding=enc, errors="replace") as fh:
            for line in _lines(fh):
                tail_buf.append(line)
                total_records += 1
        lines_out = list(tail_buf)
        truncated = total_records > cfg.csv_tail
        if cfg.json_limit > 0:
            kept: list[str] = []
            chars = 0
            for line in reversed(lines_out):
                if chars + len(line) > cfg.json_limit and kept:
                    truncated = True
                    break
                kept.append(line)
                chars += len(line) + 1
            lines_out = list(reversed(kept))
    else:
        lines_out = []
        total_chars = 0
        row_limit = cfg.csv_limit
        with open(path, "r", encoding=enc, errors="replace") as fh:
            for line in _lines(fh):
                if row_limit > 0 and len(lines_out) >= row_limit:
                    truncated = True
                    break
                if cfg.json_limit > 0 and total_chars + len(line) > cfg.json_limit:
                    truncated = True
                    break
                lines_out.append(line)
                total_chars += len(line) + 1

    if not lines_out:
        nothing_new = date_filter is not None and date_filter.nothing_new
        note = f"nothing since {date_filter.label}" if nothing_new else ""
        return ExtractResult(status="empty", note=note)

    body = "\n".join(lines_out)
    if dedup is not None and not dedup.is_new(body):
        return ExtractResult(status="duplicate")

    block = make_fence(body, "json")
    if truncated:
        if cfg.csv_tail > 0:
            block += (
                f"\n\n*JSONL tail: showing last {len(lines_out):,} "
                f"of {total_records:,} records.*"
            )
        else:
            block += f"\n\n*JSONL truncated after {len(lines_out):,} records.*"
    if date_filter and (cfg.csv_tail > 0 or not truncated or date_filter.column is None):
        block += f"\n\n{date_filter.note()}"

    return ExtractResult(content=block, status="ok", truncated=truncated)


def _sniff_delimiter(path: Path, encoding: str, default_delim: str) -> str:
    with open(path, "r", encoding=encoding, errors="replace") as fh:
        lines = []
        for _ in range(25):
            line = fh.readline()
            if not line:
                break
            if line.strip():
                lines.append(line)

    if not lines:
        return default_delim

    sample = "".join(lines[1:20]) if len(lines) >= 3 else "".join(lines)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        return default_delim


def extract_csv(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    """
    Fault-tolerant streaming CSV/TSV extractor:
    - Auto-detects encoding & delimiter
    - Handles Excel `sep=` directives and 1-line metadata preambles (e.g. Samsung Health)
    - Automatically strips trailing-comma empty fields and normalizes ragged rows
    - Constant-memory streaming for both head (`--csv-limit`) and tail (`--csv-tail`)
    - Date filtering via `--csv-since`, applied before any row limit
    - Supports `--drop-cols-glob`, `--drop-empty-cols`, and PII column/KV redaction
    """
    enc = detect_encoding(path)
    if enc is None:
        return ExtractResult(status="skipped_binary")

    default_delim = "\t" if path.suffix.lower() == ".tsv" else ","
    delimiter = _sniff_delimiter(path, enc, default_delim)

    notes: list[str] = []
    truncated = False
    total_data_rows = 0
    date_filter = make_date_filter(cfg)

    try:
        with open(path, "r", encoding=enc, errors="replace", newline="") as fh:
            pos = fh.tell()
            first_line = fh.readline()
            if not first_line:
                return ExtractResult(status="empty")
            m = re.match(r"^\s*sep=(.)\s*$", first_line)
            if m:
                delimiter = m.group(1)
            else:
                fh.seek(pos)

            reader = csv.reader(fh, delimiter=delimiter)

            # Buffer first 3 non-empty rows to detect 1-line metadata banners
            probe: list[list[str]] = []
            for row in reader:
                if not any(cell.strip() for cell in row):
                    continue
                probe.append(row)
                if len(probe) == 3:
                    break

            if not probe:
                return ExtractResult(status="empty")

            if (
                len(probe) >= 2
                and len(probe[0]) < len(probe[1])
                and len(probe[1]) >= 3
                and (len(probe) == 2 or abs(len(probe[2]) - len(probe[1])) <= 1)
            ):
                banner = ", ".join(c.strip() for c in probe[0] if c.strip())
                if banner:
                    notes.append(f"*Metadata header skipped: `{banner[:160]}`*")
                headers = [c.strip() for c in probe[1]]
                seed_rows = probe[2:]
            else:
                headers = [c.strip() for c in probe[0]]
                seed_rows = probe[1:]

            row_stream: Iterable[list[str]] = chain(
                seed_rows,
                (row for row in reader if any(cell.strip() for cell in row)),
            )
            if date_filter:
                row_stream = date_filter.rows(headers, row_stream)

            # Stream rows according to --csv-tail or --csv-limit
            if cfg.csv_tail > 0:
                tail_buf: deque[list[str]] = deque(maxlen=cfg.csv_tail)
                for row in row_stream:
                    tail_buf.append(row)
                    total_data_rows += 1
                data_rows = list(tail_buf)
                truncated = total_data_rows > cfg.csv_tail
            elif cfg.csv_limit > 0:
                data_rows = []
                for row in row_stream:
                    if len(data_rows) >= cfg.csv_limit:
                        truncated = True
                        break
                    data_rows.append(row)
            else:
                data_rows = list(row_stream)
    except csv.Error as exc:
        return ExtractResult(status="error", note=f"Could not read CSV: {exc}")

    if date_filter:
        if date_filter.nothing_new:
            return ExtractResult(
                status="empty", note=f"nothing since {date_filter.label}"
            )
        # Row counts are only complete when the whole file was read
        if cfg.csv_tail > 0 or not truncated or date_filter.column is None:
            notes.append(date_filter.note())

    # Strip consistent trailing empty field caused by trailing commas
    h_len = len(headers)
    if data_rows and h_len > 0:
        trailing_empty = sum(
            1 for r in data_rows if len(r) == h_len + 1 and r[-1].strip() == ""
        )
        if trailing_empty >= max(1, int(len(data_rows) * 0.8)):
            data_rows = [
                r[:h_len] if (len(r) == h_len + 1 and r[-1].strip() == "") else r
                for r in data_rows
            ]

    # Normalize any remaining ragged rows so rendering never fails
    max_cols = max([len(headers)] + [len(r) for r in data_rows])
    if max_cols > len(headers):
        headers.extend(f"col_{i}" for i in range(len(headers) + 1, max_cols + 1))

    normalized_rows: list[list[object]] = []
    for r in data_rows:
        if len(r) < max_cols:
            normalized_rows.append(r + [""] * (max_cols - len(r)))
        else:
            normalized_rows.append(r[:max_cols])

    if cfg.drop_cols_globs:
        headers, normalized_rows, dropped_glob = _filter_columns_by_glob(
            headers, normalized_rows, cfg.drop_cols_globs
        )
        if not headers:
            return ExtractResult(status="empty")
        if dropped_glob > 0:
            notes.append(f"*Dropped {dropped_glob} column(s) via --drop-cols-glob.*")

    if cfg.drop_empty_cols:
        headers, normalized_rows, dropped_empty = _drop_empty_columns(
            headers, normalized_rows
        )
        if dropped_empty > 0:
            notes.append(f"*Dropped {dropped_empty} empty column(s).*")

    normalized_rows, tbl_redactions, tbl_hits = _process_table_pii(
        headers, normalized_rows, redact=cfg.redact
    )

    table = format_table(headers, normalized_rows, cfg.table_format)
    if not table.strip():
        return ExtractResult(status="empty")

    if dedup is not None and not dedup.is_new(table):
        return ExtractResult(status="duplicate")

    if truncated:
        if cfg.csv_tail > 0:
            notes.append(
                f"*Showing last {len(normalized_rows):,} of {total_data_rows:,} rows (tail).*"
            )
        else:
            notes.append(f"*Showing first {len(normalized_rows):,} rows (truncated).*")

    output = table if not notes else table + "\n\n" + "\n".join(notes)
    return ExtractResult(
        content=output,
        status="ok",
        truncated=truncated,
        redactions=tbl_redactions,
        pii_hits=tbl_hits,
    )


def extract_xlsx(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    try:
        import openpyxl  # type: ignore[import-not-found]
    except ImportError:
        return ExtractResult(
            status="missing_dep",
            missing_package="openpyxl",
            note="Install `openpyxl` to extract .xlsx/.xlsm files.",
        )

    parts: list[str] = []
    any_truncated = False
    empty_note = ""
    total_redactions = 0
    total_hits: dict[str, int] = {}

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        return ExtractResult(status="error", note=f"Could not open workbook: {exc}")

    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_truncated = False
            total_sheet_rows = 0
            tail_buf: deque[list[object]] = deque(
                maxlen=cfg.csv_tail if cfg.csv_tail > 0 else None
            )
            rows_list: list[list[object]] = []

            date_filter = make_date_filter(cfg)

            sheet_rows: Iterable[list[object]] = (
                list(raw_row)
                for raw_row in ws.iter_rows(values_only=True)
                if any(cell is not None and str(cell).strip() != "" for cell in raw_row)
            )
            sheet_rows = iter(sheet_rows)
            headers = [
                f"col_{i + 1}" if (c is None or str(c).strip() == "") else str(c).strip()
                for i, c in enumerate(next(sheet_rows, []))
            ]
            if date_filter:
                sheet_rows = date_filter.rows(headers, sheet_rows)

            for row_list in sheet_rows:
                if len(row_list) < len(headers):
                    row_list.extend([""] * (len(headers) - len(row_list)))
                elif len(row_list) > len(headers):
                    headers.extend(
                        f"col_{i}" for i in range(len(headers) + 1, len(row_list) + 1)
                    )

                if cfg.csv_tail > 0:
                    tail_buf.append(row_list)
                    total_sheet_rows += 1
                elif cfg.csv_limit > 0:
                    if len(rows_list) < cfg.csv_limit:
                        rows_list.append(row_list)
                    else:
                        sheet_truncated = True
                        any_truncated = True
                        break
                else:
                    rows_list.append(row_list)

            if not headers:
                continue
            if date_filter and date_filter.nothing_new:
                empty_note = f"nothing since {date_filter.label}"
                continue

            if cfg.csv_tail > 0:
                rows = list(tail_buf)
                if total_sheet_rows > cfg.csv_tail:
                    sheet_truncated = True
                    any_truncated = True
            else:
                rows = rows_list

            # Normalize row lengths in case later rows extended headers
            for r in rows:
                if len(r) < len(headers):
                    r.extend([""] * (len(headers) - len(r)))

            if cfg.drop_cols_globs:
                headers, rows, _ = _filter_columns_by_glob(
                    headers, rows, cfg.drop_cols_globs
                )
                if not headers:
                    continue

            if cfg.drop_empty_cols:
                headers, rows, _ = _drop_empty_columns(headers, rows)

            rows, s_redactions, s_hits = _process_table_pii(
                headers, rows, redact=cfg.redact
            )
            total_redactions += s_redactions
            _merge_hits(total_hits, s_hits)

            table = format_table(headers, rows, cfg.table_format)
            if not table.strip():
                continue

            if dedup is None or dedup.is_new(table):
                section = f"### Sheet: {sheet_name}\n\n{table}"
                if sheet_truncated:
                    if cfg.csv_tail > 0:
                        section += (
                            f"\n\n*Showing last {len(rows):,} of {total_sheet_rows:,} rows "
                            f"in sheet '{sheet_name}' (tail).*"
                        )
                    else:
                        section += (
                            f"\n\n*Showing first {len(rows):,} rows "
                            f"in sheet '{sheet_name}' (truncated).*"
                        )
                if date_filter and (
                    cfg.csv_tail > 0 or not sheet_truncated or date_filter.column is None
                ):
                    section += f"\n\n{date_filter.note()}"
                parts.append(section)
    except Exception as exc:
        return ExtractResult(status="error", note=f"Error reading workbook: {exc}")
    finally:
        wb.close()

    if not parts:
        return ExtractResult(status="empty", note=empty_note)

    return ExtractResult(
        content="\n\n".join(parts),
        status="ok",
        truncated=any_truncated,
        redactions=total_redactions,
        pii_hits=total_hits,
    )


def extract_pdf(path: Path, dedup: Optional[Deduplicator]) -> ExtractResult:
    try:
        from pypdf import PdfReader  # type: ignore[import-not-found]
    except ImportError:
        return ExtractResult(
            status="missing_dep",
            missing_package="pypdf",
            note="Install `pypdf` to extract .pdf files.",
        )

    try:
        reader = PdfReader(path)
        if reader.is_encrypted:
            try:
                if not reader.decrypt(""):
                    return ExtractResult(
                        status="error", note="PDF is password-protected."
                    )
            except Exception:
                return ExtractResult(
                    status="error", note="PDF is encrypted and could not be decrypted."
                )

        parts: list[str] = []
        total_pages = len(reader.pages)
        for i, page in enumerate(reader.pages, start=1):
            text = (page.extract_text() or "").strip()
            if text:
                parts.append(f"<!-- page {i}/{total_pages} -->\n{text}")
    except Exception as exc:
        return ExtractResult(status="error", note=f"Could not read PDF: {exc}")

    if not parts:
        if total_pages > 0:
            return ExtractResult(
                content=f"*PDF has {total_pages} page(s) with no extractable text (possibly scanned/image-only).*",
                status="ok",
            )
        return ExtractResult(status="empty")

    combined = "\n\n".join(parts)
    if dedup is not None and not dedup.is_new(combined):
        return ExtractResult(status="duplicate")

    return ExtractResult(content=combined, status="ok")


def extract_docx(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    try:
        from docx import Document  # type: ignore[import-not-found]
        from docx.oxml.table import CT_Tbl  # type: ignore[import-not-found]
        from docx.oxml.text.paragraph import CT_P  # type: ignore[import-not-found]
        from docx.table import Table  # type: ignore[import-not-found]
        from docx.text.paragraph import Paragraph  # type: ignore[import-not-found]
    except ImportError:
        return ExtractResult(
            status="missing_dep",
            missing_package="python-docx",
            note="Install `python-docx` to extract .docx files.",
        )

    try:
        doc = Document(path)
    except Exception as exc:
        return ExtractResult(status="error", note=f"Could not open DOCX: {exc}")

    parts: list[str] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, doc)
            text = para.text.strip()
            if not text:
                continue
            if dedup is not None and not dedup.is_new(text, enforce_min_len=True):
                continue

            style_name = (para.style.name or "") if para.style else ""
            m = re.match(r"^Heading\s+(\d+)$", style_name, re.IGNORECASE)
            if m:
                level = min(6, int(m.group(1)) + 2)
                parts.append(f"{'#' * level} {text}")
            elif style_name.lower() == "title":
                parts.append(f"### {text}")
            else:
                parts.append(text)

        elif isinstance(child, CT_Tbl):
            tbl = Table(child, doc)
            raw_rows = [
                [cell.text.strip() for cell in row.cells]
                for row in tbl.rows
            ]
            if not raw_rows:
                continue
            headers = raw_rows[0]
            body_rows = raw_rows[1:]
            rendered = format_table(headers, body_rows, cfg.table_format)
            if rendered and (dedup is None or dedup.is_new(rendered, enforce_min_len=True)):
                parts.append(rendered)

    if not parts:
        return ExtractResult(status="empty")

    return ExtractResult(content="\n\n".join(parts), status="ok")


def extract_pptx(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    try:
        from pptx import Presentation  # type: ignore[import-not-found]
    except ImportError:
        return ExtractResult(
            status="missing_dep",
            missing_package="python-pptx",
            note="Install `python-pptx` to extract .pptx files.",
        )

    try:
        prs = Presentation(path)
    except Exception as exc:
        return ExtractResult(status="error", note=f"Could not open PPTX: {exc}")

    def _collect_shapes(shapes: Iterable, out: list[str]) -> None:
        for shape in shapes:
            if hasattr(shape, "shapes"):
                _collect_shapes(shape.shapes, out)
                continue

            if getattr(shape, "has_table", False):
                raw_rows = [
                    [cell.text.strip() for cell in row.cells]
                    for row in shape.table.rows
                ]
                if raw_rows:
                    tbl = format_table(raw_rows[0], raw_rows[1:], cfg.table_format)
                    if tbl and (dedup is None or dedup.is_new(tbl, enforce_min_len=True)):
                        out.append(tbl)
                continue

            if getattr(shape, "has_text_frame", False):
                text = shape.text_frame.text.strip()
                if text and (dedup is None or dedup.is_new(text, enforce_min_len=True)):
                    out.append(text)

    slides_out: list[str] = []
    for i, slide in enumerate(prs.slides, start=1):
        content: list[str] = []
        _collect_shapes(slide.shapes, content)

        if getattr(slide, "has_notes_slide", False):
            notes_tf = getattr(slide.notes_slide, "notes_text_frame", None)
            if notes_tf:
                notes_text = notes_tf.text.strip()
                if notes_text and (
                    dedup is None or dedup.is_new(notes_text, enforce_min_len=True)
                ):
                    quoted = "\n".join(f"> {line}" for line in notes_text.splitlines())
                    content.append(f"**Speaker Notes:**\n{quoted}")

        if content:
            slides_out.append(f"### Slide {i}\n\n" + "\n\n".join(content))

    if not slides_out:
        return ExtractResult(status="empty")

    return ExtractResult(content="\n\n".join(slides_out), status="ok")


def extract_notebook(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    """Zero-dependency Jupyter Notebook (.ipynb) extractor via stdlib json."""
    raw, _ = read_text_safe(path)
    if raw is None:
        return ExtractResult(status="skipped_binary")
    if not raw.strip():
        return ExtractResult(status="empty")

    try:
        nb = json.loads(raw)
    except json.JSONDecodeError as exc:
        return ExtractResult(status="error", note=f"Invalid notebook JSON: {exc}")

    metadata = nb.get("metadata", {}) if isinstance(nb, dict) else {}
    lang = (
        metadata.get("kernelspec", {}).get("language")
        or metadata.get("language_info", {}).get("name")
        or "python"
    )

    parts: list[str] = []
    for cell in nb.get("cells", []):
        if not isinstance(cell, dict):
            continue
        source = cell.get("source", "")
        if isinstance(source, list):
            source = "".join(source)
        content = str(source).strip()
        if not content:
            continue
        if dedup is not None and not dedup.is_new(content, enforce_min_len=True):
            continue

        cell_type = cell.get("cell_type", "code")
        if cell_type == "markdown":
            parts.append(content)
        elif cell_type == "raw":
            parts.append(make_fence(content, "text"))
        else:
            parts.append(make_fence(content, str(lang).lower()))

            if cfg.include_nb_outputs:
                out_chunks: list[str] = []
                for output in cell.get("outputs", []):
                    otype = output.get("output_type")
                    if otype == "stream":
                        txt = "".join(output.get("text", [])).strip()
                        if txt:
                            out_chunks.append(txt[:2000])
                    elif otype in ("execute_result", "display_data"):
                        plain = output.get("data", {}).get("text/plain", [])
                        txt = (
                            "".join(plain) if isinstance(plain, list) else str(plain)
                        ).strip()
                        if txt:
                            out_chunks.append(txt[:2000])
                    elif otype == "error":
                        ename = output.get("ename", "Error")
                        evalue = output.get("evalue", "")
                        out_chunks.append(f"{ename}: {evalue}")
                if out_chunks:
                    parts.append("**Output:**\n" + make_fence("\n".join(out_chunks), "text"))

    if not parts:
        return ExtractResult(status="empty")

    return ExtractResult(content="\n\n".join(parts), status="ok")


def extract_with_markitdown(
    path: Path, dedup: Optional[Deduplicator]
) -> ExtractResult:
    try:
        from markitdown import MarkItDown  # type: ignore[import-not-found]
    except ImportError:
        return ExtractResult(
            status="missing_dep",
            missing_package="markitdown",
            note="Install `markitdown` to enable MarkItDown fallback conversion.",
        )

    try:
        md = MarkItDown()
        result = md.convert(str(path))
        text = (getattr(result, "text_content", "") or "").strip()
    except Exception as exc:
        return ExtractResult(status="error", note=f"MarkItDown failed: {exc}")

    if not text:
        return ExtractResult(status="empty")
    if dedup is not None and not dedup.is_new(text):
        return ExtractResult(status="duplicate")

    return ExtractResult(content=text, status="ok")


# ---------------------------------------------------------------------------
# Dispatcher
# ---------------------------------------------------------------------------

def extract_file(
    path: Path, dedup: Optional[Deduplicator], cfg: MergeConfig
) -> ExtractResult:
    if cfg.max_file_mb > 0:
        size_mb = path.stat().st_size / (1024 * 1024)
        if size_mb > cfg.max_file_mb:
            return ExtractResult(
                status="skipped_size",
                note=(
                    f"Skipped: file is {size_mb:.2f} MB "
                    f"(exceeds --max-file-mb {cfg.max_file_mb:g})"
                ),
            )

    suffix = path.suffix.lower()
    lower_name = path.name.lower()

    try:
        if suffix in PLAIN_TEXT_EXTENSIONS:
            res = extract_text_or_code(path, dedup)
        elif suffix in CODE_LANGUAGES:
            res = extract_text_or_code(path, dedup, lang=CODE_LANGUAGES[suffix])
        elif lower_name in SPECIAL_FILENAMES:
            lang = SPECIAL_FILENAMES[lower_name]
            res = extract_text_or_code(
                path, dedup, lang="" if lang == "markdown" else lang
            )
        elif suffix == ".json":
            res = extract_json(path, dedup, cfg)
        elif suffix in (".jsonl", ".ndjson"):
            res = extract_jsonl(path, dedup, cfg)
        elif suffix in (".csv", ".tsv"):
            res = extract_csv(path, dedup, cfg)
        elif suffix in (".xlsx", ".xlsm"):
            res = extract_xlsx(path, dedup, cfg)
        elif suffix == ".pdf":
            res = extract_pdf(path, dedup)
        elif suffix == ".docx":
            res = extract_docx(path, dedup, cfg)
        elif suffix == ".pptx":
            res = extract_pptx(path, dedup, cfg)
        elif suffix == ".ipynb":
            res = extract_notebook(path, dedup, cfg)
        elif cfg.use_markitdown and suffix in MARKITDOWN_EXTRA_EXTENSIONS:
            res = extract_with_markitdown(path, dedup)
        else:
            res = ExtractResult(status="empty")
    except PermissionError:
        return ExtractResult(status="error", note="Permission denied.")
    except Exception as exc:
        if cfg.use_markitdown:
            res = extract_with_markitdown(path, dedup)
        else:
            return ExtractResult(status="error", note=f"Unexpected error: {exc}")

    # Uniform text-level PII scan / redaction pass across all formats
    if res.status == "ok" and res.content:
        cleaned, txt_redactions, txt_hits = scan_or_redact_text(
            res.content, redact=cfg.redact
        )
        res.content = cleaned
        res.redactions += txt_redactions
        _merge_hits(res.pii_hits, txt_hits)

    return res


# ---------------------------------------------------------------------------
# Fast Pruned File Discovery
# ---------------------------------------------------------------------------

def _is_supported_file(path: Path, cfg: MergeConfig) -> bool:
    suffix = path.suffix.lower()
    lower_name = path.name.lower()

    if cfg.only_ext:
        return suffix in cfg.only_ext

    if suffix in cfg.exclude_ext:
        return False

    if suffix in SUPPORTED_EXTENSIONS or lower_name in SPECIAL_FILENAMES:
        return True

    if cfg.use_markitdown and suffix in MARKITDOWN_EXTRA_EXTENSIONS:
        return True

    return False


def discover_files(cfg: MergeConfig) -> list[Path]:
    """
    Walk *cfg.directory* with in-place directory pruning so excluded trees
    (e.g. node_modules, .git, jsons) are never descended into.
    """
    root = cfg.directory
    output_resolved = cfg.output.resolve()
    script_resolved = Path(__file__).resolve()
    exclude_dirs = DEFAULT_EXCLUDE_DIRS | cfg.exclude_dirs
    gitignore = GitIgnoreMatcher(root) if cfg.respect_gitignore else None

    found: list[Path] = []

    def _on_walk_error(err: OSError) -> None:
        if not cfg.quiet:
            print(
                f"Warning: could not access '{err.filename}': {err.strerror}",
                file=sys.stderr,
            )

    for dirpath, dirnames, filenames in os.walk(
        root, topdown=True, onerror=_on_walk_error
    ):
        current = Path(dirpath)
        rel_dir = current.relative_to(root)
        depth = 0 if rel_dir == Path(".") else len(rel_dir.parts)

        if cfg.max_depth > 0 and depth >= cfg.max_depth:
            dirnames[:] = []
        else:
            kept_dirs: list[str] = []
            for d in sorted(dirnames):
                if d in exclude_dirs:
                    continue
                rel_child = (rel_dir / d).as_posix() if rel_dir != Path(".") else d
                if gitignore and gitignore.is_ignored(rel_child, is_dir=True):
                    continue
                if any(
                    fnmatch.fnmatch(d, pat) or fnmatch.fnmatch(rel_child, pat)
                    for pat in cfg.exclude_globs
                ):
                    continue
                kept_dirs.append(d)
            dirnames[:] = kept_dirs

        for fname in sorted(filenames):
            file_path = current / fname
            resolved = file_path.resolve()

            if resolved == output_resolved or resolved == script_resolved:
                continue
            if (
                resolved.parent == output_resolved.parent
                and resolved.name.startswith(f"{output_resolved.stem}_part")
                and resolved.suffix == output_resolved.suffix
            ):
                continue

            if not _is_supported_file(file_path, cfg):
                continue

            rel_posix = (rel_dir / fname).as_posix() if rel_dir != Path(".") else fname

            if gitignore and gitignore.is_ignored(rel_posix, is_dir=False):
                continue

            if cfg.exclude_globs and any(
                fnmatch.fnmatch(fname, pat) or fnmatch.fnmatch(rel_posix, pat)
                for pat in cfg.exclude_globs
            ):
                continue

            if cfg.include_globs and not any(
                fnmatch.fnmatch(fname, pat) or fnmatch.fnmatch(rel_posix, pat)
                for pat in cfg.include_globs
            ):
                continue

            found.append(file_path)

    if cfg.sort_by == "size-asc":
        found.sort(
            key=lambda p: (p.stat().st_size, p.relative_to(root).as_posix().lower())
        )
    elif cfg.sort_by == "size-desc":
        found.sort(
            key=lambda p: (-p.stat().st_size, p.relative_to(root).as_posix().lower())
        )
    else:
        found.sort(key=lambda p: p.relative_to(root).as_posix().lower())

    return found


# ---------------------------------------------------------------------------
# Streaming Multi-Part Markdown Writer
# ---------------------------------------------------------------------------

class _PartBuffer:
    def __init__(self, temp_dir: Path, index: int) -> None:
        self.index = index
        self.temp_path = temp_dir / f"part_{index}.tmp"
        self.fh = open(self.temp_path, "w", encoding="utf-8")
        self.toc: list[str] = []
        self.relative_paths: list[str] = []
        self.anchor_counts: dict[str, int] = {}
        self.bytes_written: int = 0
        self.chars_written: int = 0
        self.included: int = 0

    def add_section(self, rel_posix: str, content: str) -> None:
        anchor = make_anchor(rel_posix, self.anchor_counts)
        self.toc.append(f"- [{rel_posix}](#{anchor})")
        self.relative_paths.append(rel_posix)
        section = f"\n---\n\n## {rel_posix}\n\n{content}\n"
        self.fh.write(section)
        self.bytes_written += len(section.encode("utf-8"))
        self.chars_written += len(section)
        self.included += 1

    def close(self) -> None:
        if not self.fh.closed:
            self.fh.close()


class StreamingMarkdownWriter:
    """Streams sections to disk and finalizes 1 or N size-bounded Markdown files."""

    def __init__(self, cfg: MergeConfig) -> None:
        self.cfg = cfg
        self.split_bytes = int(cfg.split_mb * 1024 * 1024) if cfg.split_mb > 0 else 0
        self.temp_dir = Path(tempfile.mkdtemp(prefix="filemerger_"))
        self.parts: list[_PartBuffer] = [_PartBuffer(self.temp_dir, 1)]

    def add_section(self, rel_posix: str, content: str) -> None:
        section_bytes = len(f"\n---\n\n## {rel_posix}\n\n{content}\n".encode("utf-8"))
        current = self.parts[-1]
        if (
            self.split_bytes > 0
            and current.included > 0
            and current.bytes_written + section_bytes > self.split_bytes
        ):
            current.close()
            current = _PartBuffer(self.temp_dir, len(self.parts) + 1)
            self.parts.append(current)
        current.add_section(rel_posix, content)

    def finalize(
        self, stats: RunStats, dedup: Optional[Deduplicator]
    ) -> list[tuple[Path, int, int]]:
        written_files: list[tuple[Path, int, int]] = []
        total_parts = len(self.parts)
        all_paths = [p for part in self.parts for p in part.relative_paths]

        try:
            self.cfg.output.parent.mkdir(parents=True, exist_ok=True)

            for part in self.parts:
                part.close()
                if total_parts == 1:
                    dest = self.cfg.output
                    title = "# Merged Document\n\n"
                else:
                    dest = self.cfg.output.with_name(
                        f"{self.cfg.output.stem}_part{part.index}{self.cfg.output.suffix}"
                    )
                    title = f"# Merged Document (Part {part.index} of {total_parts})\n\n"

                with open(dest, "w", encoding="utf-8") as out:
                    out.write(title)

                    if self.cfg.include_tree and part.index == 1 and all_paths:
                        out.write("## Directory Tree\n\n")
                        out.write(make_fence(build_directory_tree(all_paths), "text"))
                        out.write("\n\n")

                    out.write("## Table of Contents\n\n")
                    out.write("\n".join(part.toc) if part.toc else "*No files included.*")
                    out.write("\n")

                    with open(part.temp_path, "r", encoding="utf-8") as src:
                        shutil.copyfileobj(src, out, length=1024 * 1024)

                    out.write("\n---\n\n## Statistics\n\n")
                    out.write(f"- Source directory: `{self.cfg.directory}`\n")
                    out.write(f"- Sort order: `{self.cfg.sort_by}`\n")
                    out.write(f"- Files discovered: {stats.discovered}\n")
                    out.write(f"- Files processed: {stats.processed}\n")
                    out.write(f"- Files included (this document): {part.included}\n")
                    if total_parts > 1:
                        out.write(f"- Files included (all parts): {stats.included}\n")
                    if stats.truncated:
                        out.write(f"- Files truncated by limits: {stats.truncated}\n")
                    if stats.skipped_size:
                        out.write(
                            f"- Skipped (exceeded --max-file-mb): {stats.skipped_size}\n"
                        )
                    if stats.skipped_binary:
                        out.write(f"- Skipped (binary): {stats.skipped_binary}\n")
                    if stats.failed:
                        out.write(f"- Failed / missing dependency: {stats.failed}\n")
                    if dedup is not None:
                        out.write(
                            f"- Duplicate blocks removed: {dedup.duplicates_removed}\n"
                        )
                    else:
                        out.write("- Deduplication: disabled\n")
                    if self.cfg.redact:
                        out.write(f"- PII redactions applied: {stats.redactions:,}\n")
                    out.write(
                        f"- Estimated tokens (body): ~{estimate_tokens(part.chars_written):,}\n"
                    )

                    if stats.errors and part.index == total_parts:
                        out.write("\n### Warnings & Errors\n\n")
                        for rel, msg in stats.errors:
                            out.write(f"- `{rel}`: {msg}\n")

                size_bytes = dest.stat().st_size
                written_files.append((dest, size_bytes, estimate_tokens(size_bytes)))
        finally:
            for part in self.parts:
                part.close()
            shutil.rmtree(self.temp_dir, ignore_errors=True)

        return written_files


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _normalize_exts(raw_exts: list[str]) -> set[str]:
    result: set[str] = set()
    for ext in raw_exts:
        cleaned = ext.strip().lower()
        if not cleaned:
            continue
        if not cleaned.startswith("."):
            cleaned = "." + cleaned
        result.add(cleaned)
    return result


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="fileMerger",
        description=(
            "Recursively scan a directory, extract text from code, data, notebooks, "
            "and documents, and compile everything into LLM-ready Markdown."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Merge current project into merged.md
  python fileMerger.py

  # Clean, PII-redacted export of time-series CSVs, keeping only rows since a date
  python fileMerger.py -d "./export" -o health.md --exclude jsons --drop-empty-cols \\
    --drop-cols-glob "*uuid*" "*pkg_name*" "*extra_data*" --csv-since 2026-12-30 \\
    --table-format csv --sort size-asc --redact --no-dedup

  # Audit largest files before merging
  python fileMerger.py -d ./export --sort size-desc --dry-run

  # Merge a codebase respecting .gitignore and splitting into <= 1 MB parts
  python fileMerger.py -d ./my-app -o codebase.md --respect-gitignore --split-mb 1
        """,
    )

    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )

    io_grp = parser.add_argument_group("Input & Output")
    io_grp.add_argument(
        "--directory", "-d", default=".", metavar="DIR",
        help="Directory to scan (default: current directory)",
    )
    io_grp.add_argument(
        "--output", "-o", default="merged.md", metavar="FILE",
        help="Output Markdown file path (default: merged.md)",
    )
    io_grp.add_argument(
        "--sort", choices=("path", "size-asc", "size-desc"), default="path",
        help="File ordering in output and dry-run (default: path)",
    )
    io_grp.add_argument(
        "--split-mb", type=float, default=0.0, metavar="MB",
        help="Split output into multiple part files of approx MB size; 0 = single file (default: 0)",
    )
    io_grp.add_argument(
        "--dry-run", action="store_true",
        help="List discovered files and sizes without writing output",
    )

    limit_grp = parser.add_argument_group("Size & Truncation Controls")
    limit_grp.add_argument(
        "--csv-limit", type=int, default=None, metavar="N",
        help="Max leading rows per CSV/TSV/XLSX/JSONL file; 0 = unlimited "
        "(default: 50, or unlimited with --csv-since)",
    )
    limit_grp.add_argument(
        "--csv-tail", type=int, default=0, metavar="N",
        help="Keep only the last N rows per CSV/TSV/XLSX/JSONL file, in file order "
        "(overrides --csv-limit)",
    )
    limit_grp.add_argument(
        "--csv-since", type=_date_arg, default=None, metavar="DATE",
        help="Keep only CSV/TSV/XLSX/JSONL rows dated on or after DATE (YYYY-MM-DD or "
        "\"YYYY-MM-DD HH:MM\"), in any row order; the date column is auto-detected",
    )
    limit_grp.add_argument(
        "--csv-date-col", nargs="+", default=[], metavar="PAT",
        help="Column name(s) or glob(s) to try first as the date column for --csv-since",
    )
    limit_grp.add_argument(
        "--json-limit", type=int, default=50_000, metavar="N",
        help="Max characters per JSON file; 0 = unlimited (default: 50000)",
    )
    limit_grp.add_argument(
        "--max-file-mb", type=float, default=25.0, metavar="MB",
        help="Skip individual files larger than MB; 0 = unlimited (default: 25)",
    )

    fmt_grp = parser.add_argument_group("Formatting, Privacy & Extraction")
    fmt_grp.add_argument(
        "--table-format", choices=("compact-md", "markdown", "csv"),
        default="compact-md",
        help="Output format for CSV/XLSX/Doc tables (default: compact-md)",
    )
    fmt_grp.add_argument(
        "--drop-empty-cols", action="store_true",
        help="Remove columns that are 100%% empty in CSV/TSV/XLSX tables",
    )
    fmt_grp.add_argument(
        "--drop-cols-glob", nargs="+", default=[], metavar="PAT",
        help="Drop CSV/TSV/XLSX columns whose name matches any glob (e.g. \"*uuid*\" \"*pkg_name*\")",
    )
    fmt_grp.add_argument(
        "--compact-json", action="store_true",
        help="Minify JSON output instead of pretty-printing with indentation",
    )
    fmt_grp.add_argument(
        "--include-nb-outputs", action="store_true",
        help="Include text/error outputs from Jupyter notebook cells",
    )
    fmt_grp.add_argument(
        "--redact", action="store_true",
        help="Mask emails, phone numbers, secrets, GPS/PII columns, and sensitive profile rows",
    )
    fmt_grp.add_argument(
        "--no-tree", action="store_true",
        help="Omit the Directory Tree section at the top of the output",
    )
    fmt_grp.add_argument(
        "--markitdown", action="store_true",
        help="Use Microsoft's `markitdown` (if installed) for extra formats & fallbacks",
    )

    filt_grp = parser.add_argument_group("Filtering")
    filt_grp.add_argument(
        "--exclude", nargs="+", default=[], metavar="DIR",
        help="Additional directory names to skip (e.g. --exclude tests jsons)",
    )
    filt_grp.add_argument(
        "--only-ext", nargs="+", default=[], metavar="EXT",
        help="Only include these extensions (e.g. --only-ext .py .md .csv)",
    )
    filt_grp.add_argument(
        "--exclude-ext", nargs="+", default=[], metavar="EXT",
        help="Skip these extensions (e.g. --exclude-ext .json .log)",
    )
    filt_grp.add_argument(
        "--include-glob", nargs="+", default=[], metavar="PAT",
        help="Only include files matching at least one glob pattern",
    )
    filt_grp.add_argument(
        "--exclude-glob", nargs="+", default=[], metavar="PAT",
        help="Skip files or directories matching any glob pattern",
    )
    filt_grp.add_argument(
        "--respect-gitignore", action="store_true",
        help="Skip files and directories matched by the root .gitignore",
    )
    filt_grp.add_argument(
        "--max-depth", type=int, default=0, metavar="N",
        help="Max directory recursion depth; 0 = unlimited (default: 0)",
    )

    dedup_grp = parser.add_argument_group("Deduplication & Logging")
    dedup_grp.add_argument(
        "--no-dedup", action="store_true",
        help="Disable duplicate content removal",
    )
    dedup_grp.add_argument(
        "--dedup-min-chars", type=int, default=40, metavar="N",
        help="Minimum block length for intra-document deduplication (default: 40)",
    )
    dedup_grp.add_argument(
        "--verbose", "-v", action="store_true",
        help="Print status for each file as it is processed",
    )
    dedup_grp.add_argument(
        "--quiet", "-q", action="store_true",
        help="Suppress all output except errors",
    )

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.verbose and args.quiet:
        parser.error("--verbose and --quiet are mutually exclusive")

    if args.csv_date_col and args.csv_since is None:
        parser.error("--csv-date-col requires --csv-since")
    if args.csv_limit is None:
        args.csv_limit = 0 if args.csv_since else 50

    root = Path(args.directory).resolve()
    if not root.is_dir():
        print(f"Error: '{root}' is not a directory.", file=sys.stderr)
        sys.exit(1)

    cfg = MergeConfig(
        directory=root,
        output=Path(args.output).resolve(),
        csv_limit=max(0, args.csv_limit),
        csv_tail=max(0, args.csv_tail),
        csv_since=args.csv_since,
        csv_date_cols=list(args.csv_date_col),
        json_limit=max(0, args.json_limit),
        max_file_mb=max(0.0, args.max_file_mb),
        split_mb=max(0.0, args.split_mb),
        table_format=args.table_format,
        drop_empty_cols=args.drop_empty_cols,
        drop_cols_globs=list(args.drop_cols_glob),
        compact_json=args.compact_json,
        include_nb_outputs=args.include_nb_outputs,
        sort_by=args.sort,
        redact=args.redact,
        exclude_dirs=set(args.exclude),
        only_ext=_normalize_exts(args.only_ext),
        exclude_ext=_normalize_exts(args.exclude_ext),
        include_globs=list(args.include_glob),
        exclude_globs=list(args.exclude_glob),
        respect_gitignore=args.respect_gitignore,
        max_depth=max(0, args.max_depth),
        dedup_enabled=not args.no_dedup,
        dedup_min_chars=max(0, args.dedup_min_chars),
        include_tree=not args.no_tree,
        use_markitdown=args.markitdown,
        dry_run=args.dry_run,
        verbose=args.verbose,
        quiet=args.quiet,
    )

    if not cfg.quiet:
        print(f"Scanning: {cfg.directory}")

    files = discover_files(cfg)
    stats = RunStats(discovered=len(files))

    if not cfg.quiet:
        total_raw = sum(f.stat().st_size for f in files)
        print(
            f"Found {len(files)} matching file(s) ({format_size(total_raw)} raw, "
            f"sorted by {cfg.sort_by}).\n"
        )

    # ── Dry-run preview ─────────────────────────────────────────────────────
    if cfg.dry_run:
        for f in files:
            rel = f.relative_to(cfg.directory).as_posix()
            sz = f.stat().st_size
            flag = ""
            if cfg.max_file_mb > 0 and sz > cfg.max_file_mb * 1024 * 1024:
                flag = "  [WOULD SKIP: exceeds --max-file-mb]"
            print(f"  {format_size(sz):>10}  {rel}{flag}")
        return

    # ── Process & Stream ────────────────────────────────────────────────────
    dedup: Optional[Deduplicator] = (
        Deduplicator(min_chars=cfg.dedup_min_chars) if cfg.dedup_enabled else None
    )
    writer = StreamingMarkdownWriter(cfg)

    iterator: Iterable[Path] = files
    if not cfg.quiet and not cfg.verbose:
        try:
            from tqdm import tqdm  # type: ignore[import-not-found]
            iterator = tqdm(files, desc="Merging", unit="file")
        except ImportError:
            pass

    for file_path in iterator:
        rel_posix = file_path.relative_to(cfg.directory).as_posix()
        if cfg.verbose:
            print(f"  → {rel_posix}")

        result = extract_file(file_path, dedup, cfg)
        stats.processed += 1

        if result.status == "ok" and result.content.strip():
            writer.add_section(rel_posix, result.content)
            stats.included += 1
            stats.redactions += result.redactions
            _merge_hits(stats.pii_findings, result.pii_hits)
            if result.truncated:
                stats.truncated += 1
                if cfg.verbose:
                    print("     (truncated by limit)")
        elif result.status in ("empty", "duplicate"):
            stats.empty_or_dup += 1
            if cfg.verbose:
                print(f"     ({result.note or result.status} — skipped)")
        elif result.status == "skipped_size":
            stats.skipped_size += 1
            stats.errors.append((rel_posix, result.note))
            if cfg.verbose:
                print(f"     ({result.note})")
        elif result.status == "skipped_binary":
            stats.skipped_binary += 1
            if cfg.verbose:
                print("     (binary — skipped)")
        elif result.status == "missing_dep":
            stats.failed += 1
            if result.missing_package:
                stats.missing_packages.add(result.missing_package)
            stats.errors.append((rel_posix, result.note))
            if cfg.verbose:
                print(f"     (missing dependency: {result.missing_package})")
        else:
            stats.failed += 1
            stats.errors.append((rel_posix, result.note or "Unknown error"))
            if cfg.verbose:
                print(f"     [ERROR] {result.note}")

    written = writer.finalize(stats, dedup)

    # ── Summary ─────────────────────────────────────────────────────────────
    if not cfg.quiet:
        print("\n✓ Merge complete:")
        for out_path, size_bytes, est_toks in written:
            print(f"  → {out_path} ({format_size(size_bytes)}, ~{est_toks:,} tokens)")
        print(f"  Included         : {stats.included}/{stats.discovered}")
        if stats.truncated:
            print(f"  Truncated        : {stats.truncated}")
        if stats.empty_or_dup:
            print(f"  Empty/duplicate  : {stats.empty_or_dup}")
        if stats.skipped_size:
            print(f"  Skipped (>size)  : {stats.skipped_size}")
        if stats.failed:
            print(f"  Failed           : {stats.failed}")
        if dedup is not None:
            print(f"  Dupes removed    : {dedup.duplicates_removed}")
        if cfg.redact:
            print(f"  PII redacted     : {stats.redactions:,}")

        if not cfg.redact and stats.pii_findings:
            summary = ", ".join(
                f"{k.replace('_', ' ')}: {v}"
                for k, v in sorted(stats.pii_findings.items())
            )
            print(
                f"\nPrivacy heads-up: detected potential PII ({summary}).\n"
                "Re-run with --redact before uploading to a cloud LLM."
            )

        if stats.missing_packages:
            pkgs = " ".join(sorted(stats.missing_packages))
            print(f"\nTip: install missing optional parser(s): pip install {pkgs}")

        total_bytes = sum(sz for _, sz, _ in written)
        if total_bytes > 1 * 1024 * 1024 and cfg.split_mb == 0:
            print(
                "\nHeads-up: output exceeds 1 MB (~250k+ tokens), which may be silently "
                "truncated by web LLM uploads.\nConsider --csv-since, --csv-tail, --drop-cols-glob, "
                "--sort size-asc, or --split-mb 1."
            )


if __name__ == "__main__":
    main()
