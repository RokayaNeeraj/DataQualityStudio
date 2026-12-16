"""Deterministic, local-only CSV and Excel data-quality profiling engine."""
from __future__ import annotations

from collections import Counter
from datetime import date, datetime
import hashlib
from io import BytesIO
import re
import secrets
import sqlite3
import tempfile
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

MAX_FILE_BYTES = 100 * 1024 * 1024
MAX_SHEETS = 20
MAX_ROWS = 100000
MAX_CSV_ROWS = 500000
MAX_COLUMNS = 150
CSV_CHUNK_ROWS = 20_000
MISSING_SENTINELS = {"n/a", "na", "null", "unknown", "not available", "missing", "tbd"}
EMAIL_RE = re.compile(r"^[^\s@]+@[^\s@]+\.[^\s@]+$")
CSV_NUMBER_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
ISSUE_COLUMNS = ["Sheet", "Severity", "Dimension", "Column", "Rows affected", "Details", "Example Excel rows", "Suggested fix"]
RULE_COLUMNS = ["Sheet", "Dimension", "Rule", "Eligible", "Failures", "Score (%)", "Notes"]
COLUMN_COLUMNS = ["Sheet", "Column", "Nonblank", "Missing", "Missing (%)", "Distinct nonblank", "Dominant type", "Type consistency (%)", "Leading/trailing spaces", "Placeholders"]
SHEET_COLUMNS = ["Sheet", "Rows", "Columns", "Missing cells", "Duplicate rows", "Rules evaluated", "Score (%)", "Status"]


class _CSVColumnStats:
    def __init__(self, name: str) -> None:
        self.name = name
        self.missing = 0
        self.nonblank = 0
        self.text_total = 0
        self.space_count = 0
        self.placeholder_count = 0
        self.distinct = 0
        self.type_counts: Counter[str] = Counter()
        self.missing_samples: list[int] = []
        self.space_samples: list[int] = []
        self.placeholder_samples: list[int] = []
        self.type_samples: dict[str, list[int]] = {}
        self.email_failures = 0
        self.email_samples: list[int] = []


def _csv_kind(value: str) -> str:
    if value.lower() in {"true", "false"}:
        return "Boolean"
    if CSV_NUMBER_RE.fullmatch(value):
        return "Number"
    return "Text"


def _csv_fingerprint(values: tuple[str, ...], purpose: bytes, salt: bytes) -> bytes:
    digest = hashlib.blake2b(key=salt, digest_size=16)
    digest.update(purpose)
    for value in values:
        encoded = value.encode("utf-8")
        digest.update(len(encoded).to_bytes(8, "big"))
        digest.update(encoded)
    return digest.digest()


def _existing_fingerprints(connection: sqlite3.Connection, table: str, fingerprints: list[bytes]) -> set[bytes]:
    existing: set[bytes] = set()
    for start in range(0, len(fingerprints), 900):
        batch = list(set(fingerprints[start:start + 900]))
        if not batch:
            continue
        placeholders = ",".join("?" for _ in batch)
        query = f"SELECT digest FROM {table} WHERE digest IN ({placeholders})"
        existing.update(row[0] for row in connection.execute(query, batch))
    return existing


def read_csv_preview(data: bytes) -> pd.DataFrame:
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("This prototype accepts files up to 100 MB.")
    if not data:
        raise ValueError("The uploaded file is empty.")
    try:
        frame = pd.read_csv(BytesIO(data), keep_default_na=False, na_filter=False,
                            skip_blank_lines=False, nrows=100, encoding="utf-8-sig", dtype=str)
    except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError) as exc:
        raise ValueError(f"Could not read the CSV file. Check that it is valid UTF-8 text. ({type(exc).__name__})") from exc
    if frame.shape[1] > MAX_COLUMNS:
        raise ValueError(f"CSV exceeds {MAX_CSV_ROWS:,} data rows or {MAX_COLUMNS} columns.")
    return frame


def analyze_csv(data: bytes, keys: dict[str, list[str]] | None = None,
                preview: pd.DataFrame | None = None) -> dict:
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("This prototype accepts files up to 100 MB.")
    if not data:
        raise ValueError("The uploaded file is empty.")

    try:
        header = pd.read_csv(BytesIO(data), keep_default_na=False, na_filter=False,
                             skip_blank_lines=False, nrows=0, encoding="utf-8-sig", dtype=str)
    except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError) as exc:
        raise ValueError(f"Could not read the CSV file. Check that it is valid UTF-8 text. ({type(exc).__name__})") from exc

    columns = [str(column) for column in header.columns]
    if len(columns) > MAX_COLUMNS:
        raise ValueError(f"CSV exceeds {MAX_CSV_ROWS:,} data rows or {MAX_COLUMNS} columns.")

    selected_keys = list(dict.fromkeys(
        column for column in (keys or {}).get("CSV", []) if column in columns
    ))
    key_indexes = [columns.index(column) for column in selected_keys]
    column_stats = [_CSVColumnStats(column) for column in columns]
    duplicate_count = 0
    duplicate_samples: list[int] = []
    key_failure_count = 0
    key_failure_samples: list[int] = []
    total_rows = 0
    salt = secrets.token_bytes(32)

    try:
        with tempfile.TemporaryDirectory(prefix="data_quality_csv_") as temp_dir:
            connection = sqlite3.connect(str(Path(temp_dir) / "fingerprints.sqlite3"))
            try:
                connection.executescript(
                    "PRAGMA journal_mode=OFF;"
                    "PRAGMA synchronous=OFF;"
                    "PRAGMA cache_size=-8192;"
                    "CREATE TABLE seen_values (column_index INTEGER NOT NULL, digest BLOB NOT NULL, "
                    "PRIMARY KEY (column_index, digest)) WITHOUT ROWID;"
                    "CREATE TABLE seen_rows (digest BLOB PRIMARY KEY) WITHOUT ROWID;"
                    "CREATE TABLE seen_keys (digest BLOB PRIMARY KEY) WITHOUT ROWID;"
                )
                chunks = pd.read_csv(
                    BytesIO(data), keep_default_na=False, na_filter=False,
                    skip_blank_lines=False, chunksize=CSV_CHUNK_ROWS,
                    encoding="utf-8-sig", dtype=str,
                )
                for chunk in chunks:
                    if chunk.shape[1] > MAX_COLUMNS:
                        raise ValueError(f"CSV exceeds {MAX_CSV_ROWS:,} data rows or {MAX_COLUMNS} columns.")
                    if total_rows + len(chunk) > MAX_CSV_ROWS:
                        raise ValueError(f"CSV exceeds {MAX_CSV_ROWS:,} data rows or {MAX_COLUMNS} columns.")

                    value_batches: list[list[bytes]] = [[] for _ in columns]
                    row_fingerprints: list[bytes] = []
                    key_fingerprints: list[bytes] = []
                    key_blank_flags: list[bool] = []
                    chunk_start = total_rows

                    for row_index, row in enumerate(chunk.itertuples(index=False, name=None)):
                        row_number = chunk_start + row_index + 2
                        row_values = tuple(str(value) for value in row)

                        for column_index, value in enumerate(row_values):
                            stats = column_stats[column_index]
                            if not value.strip():
                                stats.missing += 1
                                if len(stats.missing_samples) < 5:
                                    stats.missing_samples.append(row_number)
                                continue

                            stats.nonblank += 1
                            kind = _csv_kind(value)
                            stats.type_counts[kind] += 1
                            samples = stats.type_samples.setdefault(kind, [])
                            if len(samples) < 5:
                                samples.append(row_number)
                            if kind == "Text":
                                stats.text_total += 1
                            if value != value.strip():
                                stats.space_count += 1
                                if len(stats.space_samples) < 5:
                                    stats.space_samples.append(row_number)
                            if value.strip().lower() in MISSING_SENTINELS:
                                stats.placeholder_count += 1
                                if len(stats.placeholder_samples) < 5:
                                    stats.placeholder_samples.append(row_number)
                            if re.search(r"(^|[_\s-])e-?mail($|[_\s-])", stats.name.lower()) or stats.name.lower() in {"emailaddress", "email_address"}:
                                if not EMAIL_RE.fullmatch(value.strip()):
                                    stats.email_failures += 1
                                    if len(stats.email_samples) < 5:
                                        stats.email_samples.append(row_number)
                            value_batches[column_index].append(
                                _csv_fingerprint((value,), b"value", salt)
                            )

                        row_fingerprints.append(_csv_fingerprint(row_values, b"row", salt))
                        if key_indexes:
                            key_values = tuple(row_values[index] for index in key_indexes)
                            key_blank_flags.append(any(not value.strip() for value in key_values))
                            key_fingerprints.append(_csv_fingerprint(key_values, b"key", salt))

                    for column_index, fingerprints in enumerate(value_batches):
                        before = connection.total_changes
                        connection.executemany(
                            "INSERT OR IGNORE INTO seen_values (column_index, digest) VALUES (?, ?)",
                            ((column_index, fingerprint) for fingerprint in fingerprints),
                        )
                        column_stats[column_index].distinct += connection.total_changes - before

                    prior_rows = _existing_fingerprints(connection, "seen_rows", row_fingerprints)
                    within_rows: set[bytes] = set()
                    for row_index, fingerprint in enumerate(row_fingerprints):
                        if fingerprint in prior_rows or fingerprint in within_rows:
                            if len(duplicate_samples) < 5:
                                duplicate_samples.append(chunk_start + row_index + 2)
                        within_rows.add(fingerprint)
                    before = connection.total_changes
                    connection.executemany(
                        "INSERT OR IGNORE INTO seen_rows (digest) VALUES (?)",
                        ((fingerprint,) for fingerprint in row_fingerprints),
                    )
                    duplicate_count += len(row_fingerprints) - (connection.total_changes - before)

                    if key_indexes:
                        prior_keys = _existing_fingerprints(connection, "seen_keys", key_fingerprints)
                        within_keys: set[bytes] = set()
                        for row_index, fingerprint in enumerate(key_fingerprints):
                            is_duplicate = fingerprint in prior_keys or fingerprint in within_keys
                            if key_blank_flags[row_index] or is_duplicate:
                                key_failure_count += 1
                                row_number = chunk_start + row_index + 2
                                if len(key_failure_samples) < 5:
                                    key_failure_samples.append(row_number)
                            within_keys.add(fingerprint)
                        connection.executemany(
                            "INSERT OR IGNORE INTO seen_keys (digest) VALUES (?)",
                            ((fingerprint,) for fingerprint in key_fingerprints),
                        )

                    total_rows += len(chunk)
                    connection.commit()
            finally:
                connection.close()
    except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError) as exc:
        raise ValueError(f"Could not read the CSV file. Check that it is valid UTF-8 text. ({type(exc).__name__})") from exc
    except (sqlite3.Error, OSError) as exc:
        raise ValueError("Could not complete streamed CSV analysis because temporary storage was unavailable.") from exc

    issues: list[dict] = []
    rules: list[dict] = []
    columns_result: list[dict] = []

    def issue(severity: str, dimension: str, column: str, count: int,
              detail: str, examples: list[int], fix: str) -> None:
        issues.append({"Sheet": "CSV", "Severity": severity, "Dimension": dimension,
                       "Column": column, "Rows affected": count, "Details": detail,
                       "Example Excel rows": ", ".join(map(str, examples)), "Suggested fix": fix})

    def rule(dimension: str, name: str, eligible: int, failures: int, note: str = "") -> None:
        if eligible:
            rules.append({"Sheet": "CSV", "Dimension": dimension, "Rule": name,
                          "Eligible": eligible, "Failures": failures,
                          "Score (%)": _percent(eligible - failures, eligible), "Notes": note})

    missing_total = 0
    for stats in column_stats:
        missing_total += stats.missing
        rule("Completeness", f"{stats.name}: nonblank", total_rows, stats.missing,
             "Empty/whitespace cells fail")
        if stats.missing:
            issue("High" if total_rows and stats.missing / total_rows >= .2 else "Medium",
                  "Completeness", stats.name, stats.missing,
                  f"{_percent(stats.missing, total_rows)}% of values are blank.",
                  stats.missing_samples, "Fill required values or mark the field optional.")

        type_data = stats.type_counts.most_common(1)
        dominant, dominant_count = type_data[0] if type_data else ("No data", 0)
        type_failures = stats.nonblank - dominant_count
        if stats.nonblank >= 2:
            rule("Consistency", f"{stats.name}: dominant data type", stats.nonblank,
                 type_failures, f"Dominant type: {dominant}")
            if type_failures:
                type_samples = sorted(
                    row_number
                    for kind, samples in stats.type_samples.items()
                    if kind != dominant
                    for row_number in samples
                )[:5]
                issue("High" if type_failures / stats.nonblank >= .1 else "Medium",
                      "Consistency", stats.name, type_failures,
                      f"Mixed cell types; dominant type is {dominant}.", type_samples,
                      "Standardize the values in this column.")

        rule("Consistency", f"{stats.name}: no edge whitespace",
             stats.text_total, stats.space_count, "Text values only")
        if stats.space_count:
            issue("Low", "Consistency", stats.name, stats.space_count,
                  "Text has leading or trailing spaces.", stats.space_samples,
                  "Trim unintended leading/trailing spaces.")
        if stats.placeholder_count:
            issue("Low", "Review", stats.name, stats.placeholder_count,
                  "Placeholder-like values (e.g., N/A, unknown); not scored automatically.",
                  stats.placeholder_samples,
                  "Check whether these represent legitimate categories or missing data.")
        if stats.name.lower().startswith("unnamed:") or not stats.name.strip():
            issue("Medium", "Structure", stats.name, total_rows,
                  "Blank header was assigned an automatic name.", [1],
                  "Give this column a meaningful header.")
        if re.search(r"(^|[_\s-])e-?mail($|[_\s-])", stats.name.lower()) or stats.name.lower() in {"emailaddress", "email_address"}:
            rule("Validity", f"{stats.name}: basic email format",
                 stats.nonblank, stats.email_failures, "Syntax check only, not deliverability")
            if stats.email_failures:
                issue("Medium", "Validity", stats.name, stats.email_failures,
                      "Email values fail a basic format check.", stats.email_samples,
                      "Correct invalid email syntax.")
        columns_result.append({
            "Sheet": "CSV", "Column": stats.name, "Nonblank": stats.nonblank,
            "Missing": stats.missing,
            "Missing (%)": _percent(stats.missing, total_rows) if total_rows else 0.0,
            "Distinct nonblank": stats.distinct, "Dominant type": dominant,
            "Type consistency (%)": _percent(dominant_count, stats.nonblank) if stats.nonblank else None,
            "Leading/trailing spaces": stats.space_count,
            "Placeholders": stats.placeholder_count,
        })

    if total_rows >= 2:
        rule("Uniqueness", "Exact duplicate rows", total_rows, duplicate_count,
             "Exact across all columns; first occurrence kept")
        if duplicate_count:
            issue("High" if duplicate_count / total_rows >= .05 else "Medium",
                  "Uniqueness", "All columns", duplicate_count,
                  "Rows exactly repeat an earlier record.", duplicate_samples,
                  "Review duplicates before removing; some repeated observations may be valid.")
    if total_rows and selected_keys:
        rule("Uniqueness", f"Key ({', '.join(selected_keys)}) present and unique",
             total_rows, key_failure_count,
             "Blank key components and repeated keys fail")
        if key_failure_count:
            issue("High", "Uniqueness", ", ".join(selected_keys), key_failure_count,
                  "Selected key is missing and/or repeated.", key_failure_samples,
                  "Resolve blank and duplicated business identifiers.")

    sheet_scores = [row["Score (%)"] for row in rules if row["Sheet"] == "CSV"]
    score = round(sum(sheet_scores) / len(sheet_scores), 2) if sheet_scores else None
    sheets = pd.DataFrame([{
        "Sheet": "CSV", "Rows": total_rows, "Columns": len(columns),
        "Missing cells": missing_total, "Duplicate rows": duplicate_count,
        "Rules evaluated": len(sheet_scores), "Score (%)": score,
        "Status": "Evaluated" if score is not None else "Not evaluated",
    }], columns=SHEET_COLUMNS)
    return {
        "score": score,
        "sheets": sheets,
        "rules": pd.DataFrame(rules, columns=RULE_COLUMNS),
        "issues": pd.DataFrame(issues, columns=ISSUE_COLUMNS),
        "columns": pd.DataFrame(columns_result, columns=COLUMN_COLUMNS),
        "frames": {"CSV": preview if preview is not None else pd.DataFrame(columns=columns)},
    }


def _blank(value: Any) -> bool:
    if value is None:
        return True
    try:
        if bool(pd.isna(value)):
            return True
    except (ValueError, TypeError):
        pass
    return isinstance(value, str) and not value.strip()


def _kind(value: Any) -> str:
    if isinstance(value, (bool, np.bool_)):
        return "Boolean"
    if isinstance(value, (datetime, date, pd.Timestamp, np.datetime64)):
        return "Date"
    if isinstance(value, (int, float, np.integer, np.floating)):
        return "Number"
    return "Text"


def _sample_rows(series: pd.Series, mask: list[bool], cap: int = 5, row_offset: int = 0) -> str:
    row_numbers = [str(i + 2 + row_offset) for i, bad in enumerate(mask) if bad]
    return ", ".join(row_numbers[:cap])


def _percent(ok: int, total: int) -> float:
    return round(100.0 * ok / total, 2) if total else 0.0


def analyze_frames(
    frames: dict[str, pd.DataFrame],
    keys: dict[str, list[str]] | None = None,
    row_offsets: dict[str, int] | None = None,
) -> dict:
    """Analyze a workbook represented by sheet name -> DataFrame (first row is header)."""
    keys = keys or {}
    row_offsets = row_offsets or {}
    issues: list[dict] = []
    rules: list[dict] = []
    columns: list[dict] = []
    sheets: list[dict] = []
    for sheet_name, df in frames.items():
        row_offset = row_offsets.get(sheet_name, 0)
        if df.shape[0] > MAX_ROWS or df.shape[1] > MAX_COLUMNS:
            raise ValueError(f"'{sheet_name}' exceeds the MVP limit of {MAX_ROWS:,} rows or {MAX_COLUMNS} columns.")
        n, width = df.shape
        missing_total = 0

        def issue(severity: str, dimension: str, column: str, count: int, detail: str, examples: str, fix: str) -> None:
            issues.append({"Sheet": sheet_name, "Severity": severity, "Dimension": dimension,
                           "Column": column, "Rows affected": count, "Details": detail,
                           "Example Excel rows": examples, "Suggested fix": fix})

        def rule(dimension: str, name: str, eligible: int, failures: int, note: str = "") -> None:
            if eligible:
                rules.append({"Sheet": sheet_name, "Dimension": dimension, "Rule": name,
                              "Eligible": eligible, "Failures": failures,
                              "Score (%)": _percent(eligible - failures, eligible), "Notes": note})

        if not width:
            sheets.append({"Sheet": sheet_name, "Rows": n, "Columns": 0, "Missing cells": 0,
                           "Duplicate rows": 0, "Rules evaluated": 0, "Score (%)": None, "Status": "Not evaluated"})
            continue

        for col_index, col in enumerate(df.columns):
            name = str(col)
            ser = df.iloc[:, col_index]
            vals = ser.tolist()
            blank = [_blank(v) for v in vals]
            missing = sum(blank)
            missing_total += missing
            nonblank = [v for v, is_blank in zip(vals, blank) if not is_blank]
            type_counts = Counter(_kind(v) for v in nonblank)
            dominant, dominant_n = type_counts.most_common(1)[0] if type_counts else ("No data", 0)
            type_failure = len(nonblank) - dominant_n
            spaces = [isinstance(v, str) and bool(v.strip()) and v != v.strip() for v in vals]
            space_count = sum(spaces)
            placeholder = [isinstance(v, str) and v.strip().lower() in MISSING_SENTINELS for v in vals]
            placeholder_count = sum(placeholder)
            distinct = len({(type(v).__name__, str(v)) for v in nonblank})

            # Every nonempty table has one completeness rule per column.
            rule("Completeness", f"{name}: nonblank", n, missing, "Empty/whitespace cells fail")
            if missing:
                issue("High" if missing / n >= .2 else "Medium", "Completeness", name, missing,
                      f"{_percent(missing, n)}% of values are blank.", _sample_rows(ser, blank, row_offset=row_offset), "Fill required values or mark the field optional.")
            if len(nonblank) >= 2:
                rule("Consistency", f"{name}: dominant data type", len(nonblank), type_failure,
                     f"Dominant type: {dominant}")
                if type_failure:
                    uncommon = [not is_blank and _kind(v) != dominant for v, is_blank in zip(vals, blank)]
                    issue("High" if type_failure / len(nonblank) >= .1 else "Medium", "Consistency", name, type_failure,
                          f"Mixed Excel cell types; dominant type is {dominant}.", _sample_rows(ser, uncommon, row_offset=row_offset), "Standardize the Excel data type before analysis.")
            text_flags = [isinstance(v, str) and not is_blank for v, is_blank in zip(vals, blank)]
            text_total = sum(text_flags)
            rule("Consistency", f"{name}: no edge whitespace", text_total, space_count, "Text values only")
            if space_count:
                issue("Low", "Consistency", name, space_count, "Text has leading or trailing spaces.",
                      _sample_rows(ser, spaces, row_offset=row_offset), "Trim unintended leading/trailing spaces.")
            if placeholder_count:
                issue("Low", "Review", name, placeholder_count,
                      "Placeholder-like values (e.g., N/A, unknown); not scored automatically.",
                      _sample_rows(ser, placeholder, row_offset=row_offset), "Check whether these represent legitimate categories or missing data.")
            if name.lower().startswith("unnamed:") or not name.strip():
                issue("Medium", "Structure", name, n, "Blank header was assigned an automatic name.",
                      str(row_offset + 1), "Give this column a meaningful header.")
            if re.search(r"(^|[_\s-])e-?mail($|[_\s-])", name.lower()) or name.lower() in {"emailaddress", "email_address"}:
                invalid = [(not b) and not EMAIL_RE.fullmatch(str(v).strip()) for v, b in zip(vals, blank)]
                failures = sum(invalid)
                rule("Validity", f"{name}: basic email format", len(nonblank), failures, "Syntax check only, not deliverability")
                if failures:
                    issue("Medium", "Validity", name, failures, "Email values fail a basic format check.",
                          _sample_rows(ser, invalid, row_offset=row_offset), "Correct invalid email syntax.")
            columns.append({"Sheet": sheet_name, "Column": name, "Nonblank": len(nonblank), "Missing": missing,
                            "Missing (%)": _percent(missing, n) if n else 0.0,
                            "Distinct nonblank": distinct, "Dominant type": dominant,
                            "Type consistency (%)": _percent(dominant_n, len(nonblank)) if nonblank else None,
                            "Leading/trailing spaces": space_count, "Placeholders": placeholder_count})

        dup_count = 0
        if n >= 2:
            # Comparisons are exact, including whitespace and case. Treat NA-like scalars consistently.
            normalized = df.copy().astype(object)
            for j in range(width):
                normalized.iloc[:, j] = [f"{_kind(v)}:{v!r}" if not pd.isna(v) else "<NULL>" for v in df.iloc[:, j]]
            dup = normalized.duplicated(keep="first").tolist()
            dup_count = sum(dup)
            rule("Uniqueness", "Exact duplicate rows", n, dup_count, "Exact across all columns; first occurrence kept")
            if dup_count:
                issue("High" if dup_count / n >= .05 else "Medium", "Uniqueness", "All columns", dup_count,
                      "Rows exactly repeat an earlier record.", _sample_rows(df.iloc[:, 0], dup, row_offset=row_offset),
                      "Review duplicates before removing; some repeated observations may be valid.")

        selected_keys = [c for c in keys.get(sheet_name, []) if c in df.columns]
        if n and selected_keys:
            # A key is invalid if any component is blank; duplicates are counted after first occurrence.
            key_frame = df[selected_keys].copy()
            blank_key = [any(_blank(v) for v in row) for row in key_frame.itertuples(index=False, name=None)]
            normalized_keys = pd.DataFrame({str(i): ["" if _blank(v) else f"{_kind(v)}:{v!s}" for v in key_frame.iloc[:, i]] for i in range(key_frame.shape[1])})
            duplicated_key = normalized_keys.duplicated(keep="first").tolist()
            bad_key = [a or b for a, b in zip(blank_key, duplicated_key)]
            failed = sum(bad_key)
            rule("Uniqueness", f"Key ({', '.join(selected_keys)}) present and unique", n, failed,
                 "Blank key components and repeated keys fail")
            if failed:
                issue("High", "Uniqueness", ", ".join(selected_keys), failed,
                      "Selected key is missing and/or repeated.", _sample_rows(key_frame.iloc[:, 0], bad_key, row_offset=row_offset),
                      "Resolve blank and duplicated business identifiers.")

        sheet_rules = [r["Score (%)"] for r in rules if r["Sheet"] == sheet_name]
        score = round(sum(sheet_rules) / len(sheet_rules), 2) if sheet_rules else None
        sheets.append({"Sheet": sheet_name, "Rows": n, "Columns": width, "Missing cells": missing_total,
                       "Duplicate rows": dup_count, "Rules evaluated": len(sheet_rules), "Score (%)": score,
                       "Status": "Evaluated" if score is not None else "Not evaluated"})
    evaluated = [s["Score (%)"] for s in sheets if s["Score (%)"] is not None]
    return {"score": round(sum(evaluated) / len(evaluated), 2) if evaluated else None,
            "sheets": pd.DataFrame(sheets, columns=SHEET_COLUMNS),
            "rules": pd.DataFrame(rules, columns=RULE_COLUMNS),
            "issues": pd.DataFrame(issues, columns=ISSUE_COLUMNS),
            "columns": pd.DataFrame(columns, columns=COLUMN_COLUMNS),
            "frames": frames}


def excel_sheet_names(data: bytes, filename: str) -> list[str]:
    suffix = filename.rsplit(".", 1)[-1].lower()
    if suffix not in ("xlsx", "xlsm", "xls"):
        raise ValueError("Upload a CSV file or Excel workbook (.csv, .xlsx, .xlsm or .xls).")
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("This prototype accepts files up to 100 MB.")
    if not data:
        raise ValueError("The uploaded file is empty.")
    engine = "xlrd" if suffix == "xls" else "openpyxl"
    try:
        with pd.ExcelFile(BytesIO(data), engine=engine) as book:
            if len(book.sheet_names) > MAX_SHEETS:
                raise ValueError(f"This prototype accepts up to {MAX_SHEETS} worksheets.")
            return list(book.sheet_names)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Could not read the workbook. Check the file format and whether it is password-protected. ({type(exc).__name__})") from exc


def suggest_data_sheets(sheet_names: list[str]) -> list[str]:
    report_terms = {"dashboard", "overview", "comparison", "breakdown", "chart", "report", "summary"}
    suggested = [
        name for name in sheet_names
        if not report_terms.intersection(re.findall(r"[a-z0-9]+", name.lower()))
    ]
    return suggested or list(sheet_names)


def suggest_header_rows(data: bytes, filename: str, sheet_names: list[str]) -> dict[str, int]:
    suffix = filename.rsplit(".", 1)[-1].lower()
    engine = "xlrd" if suffix == "xls" else "openpyxl"
    try:
        with pd.ExcelFile(BytesIO(data), engine=engine) as book:
            suggestions = {}
            for name in sheet_names:
                preview = book.parse(
                    sheet_name=name, header=None, dtype=object, keep_default_na=False,
                    na_filter=False, nrows=10,
                )
                best_row = 0
                best_score = 0.0
                for row_index, row in preview.iterrows():
                    labels = [
                        str(value).strip() for value in row
                        if isinstance(value, str) and value.strip()
                    ]
                    distinct_labels = len(set(labels))
                    if distinct_labels < 2:
                        continue
                    average_length = sum(map(len, labels)) / len(labels)
                    score = distinct_labels * 2 + len(labels) - min(average_length, 80) / 10
                    if score > best_score:
                        best_row = int(row_index)
                        best_score = score
                suggestions[name] = best_row + 1
            return suggestions
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Could not inspect workbook headers. ({type(exc).__name__})") from exc


def read_excel(
    data: bytes,
    filename: str,
    sheet_names: list[str] | None = None,
    header_rows: dict[str, int] | None = None,
) -> dict[str, pd.DataFrame]:
    suffix = filename.rsplit(".", 1)[-1].lower()
    if suffix not in ("csv", "xlsx", "xlsm", "xls"):
        raise ValueError("Upload a CSV file or Excel workbook (.csv, .xlsx, .xlsm or .xls).")
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("This prototype accepts files up to 100 MB.")
    if not data:
        raise ValueError("The uploaded file is empty.")
    if suffix == "csv":
        try:
            frame = pd.read_csv(BytesIO(data), keep_default_na=False, na_filter=False,
                                skip_blank_lines=False, nrows=MAX_ROWS + 1, encoding="utf-8-sig")
        except Exception as exc:
            raise ValueError(f"Could not read the CSV file. Check that it is valid UTF-8 text. ({type(exc).__name__})") from exc
        if frame.shape[0] > MAX_ROWS or frame.shape[1] > MAX_COLUMNS:
            raise ValueError(f"CSV exceeds {MAX_ROWS:,} data rows or {MAX_COLUMNS} columns.")
        return {"CSV": frame}
    engine = "xlrd" if suffix == "xls" else "openpyxl"
    try:
        with pd.ExcelFile(BytesIO(data), engine=engine) as book:
            if len(book.sheet_names) > MAX_SHEETS:
                raise ValueError(f"This prototype accepts up to {MAX_SHEETS} worksheets.")
            selected = list(book.sheet_names) if sheet_names is None else list(dict.fromkeys(sheet_names))
            if not selected:
                raise ValueError("Select at least one worksheet to analyze.")
            unknown = [name for name in selected if name not in book.sheet_names]
            if unknown:
                raise ValueError(f"Worksheet not found: {', '.join(unknown)}.")
            result = {}
            for name in selected:
                header_row = (header_rows or {}).get(name, 1)
                if not isinstance(header_row, int) or not 1 <= header_row <= MAX_ROWS + 1:
                    raise ValueError(f"Header row for '{name}' must be between 1 and {MAX_ROWS + 1:,}.")
                frame = book.parse(sheet_name=name, header=header_row - 1, dtype=object,
                                   keep_default_na=False, na_filter=False, nrows=MAX_ROWS + 1)
                if frame.shape[0] > MAX_ROWS or frame.shape[1] > MAX_COLUMNS:
                    raise ValueError(f"'{name}' exceeds {MAX_ROWS:,} data rows or {MAX_COLUMNS} columns.")
                result[name] = frame
            return result
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Could not read the workbook. Check the file format and whether it is password-protected. ({type(exc).__name__})") from exc


def export_report(result: dict) -> bytes:
    out = BytesIO()
    summary = pd.DataFrame([{"Workbook score (%)": result["score"],
                             "Sheets evaluated": int((result["sheets"]["Status"] == "Evaluated").sum()),
                             "Total issues": len(result["issues"]),
                             "Scoring": "Mean rule pass rates per sheet, then equal mean of scored sheets"}])
    with pd.ExcelWriter(out, engine="xlsxwriter", engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}}) as writer:
        for sheet_name, frame in [("Overview", summary), ("Sheet scores", result["sheets"]),
                                  ("Issues", result["issues"]), ("Column profiles", result["columns"]),
                                  ("Rule results", result["rules"])]:
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, max(len(frame), 1), max(len(frame.columns) - 1, 0))
            ws.set_row(0, 25, writer.book.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#172D46"}))
            for i, col in enumerate(frame.columns):
                ws.set_column(i, i, min(52, max(15, len(str(col)) + 3)))
    return out.getvalue()
