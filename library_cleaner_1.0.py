#!/usr/bin/env python3
"""Clean and merge messy book export files into a normalized master library.

This script supports two usage modes:
1) Command line: pass input files explicitly.
2) Double-click friendly: if no inputs are passed, it auto-discovers files in the
   same folder as the script and processes those.
"""

from __future__ import annotations

import argparse
import math
import traceback
import os
import re
import unicodedata
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    import pandas as pd

DEFAULT_OUTPUT = "Cleaned Library.xlsx"
SUPPORTED_SUFFIXES = {".csv", ".xlsx", ".ods"}
COLUMN_WIDTHS_INCHES = {
    0: 2.10,  # A
    1: 2.15,  # B
    3: 2.00,  # D
    4: 1.15,  # E
    6: 2.00,  # G
    7: 0.60,  # H
}

TIMES_READ_COLUMN = "Times Read"

DEFAULT_SHEETS = {
    "library": "Library",
    "by_author": "By Author",
    "by_series": "By Series",
    "review": "Review Needed",
    "duplicates": "Duplicate Groups",
    "missing": "Missing Metadata",
}

CANONICAL_COLUMNS = [
    "Title",
    "Author",
    "Year",
    "Series",
    "Series Number",
    "Genre",
    "Source",
    "Owned",
    "Rating",
    TIMES_READ_COLUMN,
]

COLUMN_ALIASES = {
    "title": "Title",
    "book": "Title",
    "book title": "Title",
    "name": "Title",
    "author": "Author",
    "authors": "Author",
    "writer": "Author",
    "year": "Year",
    "year published": "Year",
    "published": "Year",
    "pub year": "Year",
    "series": "Series",
    "series name": "Series",
    "series #": "Series Number",
    "series number": "Series Number",
    "book #": "Series Number",
    "book number": "Series Number",
    "genre": "Genre",
    "source": "Source",
    "owned": "Owned",
    "rating": "Rating",
    "stars": "Rating",
    "score": "Rating",
    "times read": TIMES_READ_COLUMN,
    "times_read": TIMES_READ_COLUMN,
    "rereads": TIMES_READ_COLUMN,
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Merge one or more book exports into a clean, deduplicated master library."
        )
    )
    parser.add_argument("inputs", nargs="*", help="Input files (.csv, .xlsx, .ods)")
    parser.add_argument(
        "-o", "--output", default=DEFAULT_OUTPUT, help="Output XLSX path"
    )
    parser.add_argument(
        "--pause-on-success",
        action="store_true",
        help="Wait for key press even after a successful run.",
    )
    return parser.parse_args()


def import_pandas():
    try:
        import pandas as pd
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "Missing dependency: pandas. Install with: pip install pandas openpyxl odfpy"
        ) from exc
    return pd


def script_folder() -> Path:
    return Path(__file__).resolve().parent


def display_source_name(path: Path) -> str:
    # Windows/browser downloads often add suffixes like " (1)" to duplicate files.
    # Hide that in the Source column so BookNotification (1).xlsx reports as BookNotification.xlsx.
    return re.sub(r" \(\d+\)(?=\.[^.]+$)", "", path.name)


def output_path_for(raw_output: str) -> Path:
    out = Path(raw_output)
    if not out.is_absolute():
        out = script_folder() / out
    return out


def same_path_or_name(path: Path, other: Path) -> bool:
    try:
        return path.resolve() == other.resolve()
    except OSError:
        return path.name.lower() == other.name.lower()


def discover_input_files(explicit_inputs: list[str], output_path: Path) -> list[Path]:
    if explicit_inputs:
        return [Path(x) for x in explicit_inputs]

    here = script_folder()
    candidates = [
        p
        for p in sorted(here.iterdir())
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_SUFFIXES
        and not same_path_or_name(p, output_path)
        and not p.name.startswith("~$")
    ]
    return candidates


def read_table(path: Path, pd):
    suffix = path.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(path)
        return maybe_reheader_table(df, pd)
    if suffix in {".xlsx", ".ods"}:
        engine = "odf" if suffix == ".ods" else None
        raw = pd.read_excel(path, header=None, engine=engine)
        return reheader_from_best_row(raw, pd)
    raise ValueError(f"Unsupported file type: {path}")


def normalized_header_token(value: object) -> str:
    token = normalize_spaces(str(value)).lower()
    token = re.sub(r"[^a-z0-9]+", " ", token).strip()
    return token


def reheader_from_best_row(raw, pd):
    candidates = {
        "book",
        "title",
        "author",
        "published",
        "year",
        "series",
        "date read",
        "rating",
        "status",
        "tags",
    }

    best_idx = 0
    best_score = -1
    max_scan = min(len(raw), 30)
    for idx in range(max_scan):
        row = raw.iloc[idx].tolist()
        tokens = {normalized_header_token(cell) for cell in row if str(cell).strip()}
        score = len(tokens.intersection(candidates))
        if score > best_score:
            best_score = score
            best_idx = idx

    headers = [
        normalize_spaces(str(c)).strip() if str(c).strip() else f"Unnamed_{i}"
        for i, c in enumerate(raw.iloc[best_idx].tolist())
    ]
    df = raw.iloc[best_idx + 1 :].copy()
    df.columns = headers
    df = df.dropna(how="all").reset_index(drop=True)
    return maybe_reheader_table(df, pd)


def maybe_reheader_table(df, pd):
    # Handles files where a title/banner row is used as the header accidentally.
    header_tokens = {normalized_header_token(c) for c in df.columns}
    expected = {"book", "title", "author", "published", "year", "series"}
    if header_tokens.intersection(expected):
        return df

    max_scan = min(len(df), 10)
    for idx in range(max_scan):
        row_tokens = {
            normalized_header_token(cell) for cell in df.iloc[idx].tolist() if str(cell).strip()
        }
        if len(row_tokens.intersection(expected)) >= 2:
            headers = [
                normalize_spaces(str(c)).strip() if str(c).strip() else f"Unnamed_{i}"
                for i, c in enumerate(df.iloc[idx].tolist())
            ]
            out = df.iloc[idx + 1 :].copy()
            out.columns = headers
            return out.dropna(how="all").reset_index(drop=True)
    return df


def normalize_spaces(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.strip()
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_title(text: str) -> str:
    text = normalize_spaces(text)
    text = re.sub(r"[–—−]", "-", text)
    text = re.sub(r"\s*[:;|-]\s*", ": ", text)
    text = re.sub(r"([!?.,]){2,}", r"\1", text)
    return text.title() if text.isupper() else text


def normalize_person_list(text: str) -> str:
    text = normalize_spaces(text)
    text = re.sub(r"\s*&\s*", "; ", text)
    text = re.sub(r"\s+and\s+", "; ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*,\s*", ", ", text)
    return text


def normalize_flag(value: object) -> str:
    raw = normalize_spaces(str(value)).lower()
    if raw in {"1", "true", "yes", "y", "owned", "read", "done"}:
        return "Yes"
    if raw in {"0", "false", "no", "n", "", "nan", "none"}:
        return "No"
    return "Review"


def normalize_rating(value: object) -> str:
    raw = normalize_spaces(str(value))
    if raw.lower() in {"", "nan", "none"}:
        return ""
    if re.fullmatch(r"\d+\.0+", raw):
        return raw.split(".", 1)[0]
    return raw


def normalize_times_read(value: object) -> str:
    raw = normalize_spaces(value)
    if raw.lower() in {"", "nan", "none"}:
        return ""
    if re.fullmatch(r"\d+\.0+", raw):
        return raw.split(".", 1)[0]
    return raw


def canonicalize_columns(df):
    rename_map: dict[str, str] = {}
    for source_col in df.columns:
        key = normalize_spaces(str(source_col)).lower()
        if key in COLUMN_ALIASES:
            rename_map[source_col] = COLUMN_ALIASES[key]
    out = df.rename(columns=rename_map).copy()
    for col in CANONICAL_COLUMNS:
        if col not in out.columns:
            out[col] = ""
    return out[CANONICAL_COLUMNS]


def prepare_frame(df, source_name: str, pd, preserve_source: bool = False):
    out = canonicalize_columns(df)
    out["Title"] = out["Title"].astype(str).map(normalize_title)
    out["Author"] = out["Author"].astype(str).map(normalize_person_list)
    out["Series"] = out["Series"].astype(str).map(normalize_title)
    out["Genre"] = out["Genre"].astype(str).map(normalize_spaces)

    years = pd.to_numeric(out["Year"], errors="coerce")
    out["Year"] = years.fillna("")
    out.loc[out["Year"] != "", "Year"] = out.loc[out["Year"] != "", "Year"].astype(int)

    series_nums = pd.to_numeric(out["Series Number"], errors="coerce")
    out["Series Number"] = series_nums.fillna("")

    out["Owned"] = out["Owned"].map(normalize_flag)
    out["Rating"] = out["Rating"].map(normalize_rating)
    out[TIMES_READ_COLUMN] = out[TIMES_READ_COLUMN].map(normalize_times_read)
    if preserve_source:
        out["Source"] = out["Source"].map(normalize_spaces)
    else:
        out["Source"] = source_name
    out = split_series_number(out, pd)
    out = drop_blank_book_rows(out)
    return out


def drop_blank_book_rows(frame):
    has_book_data = (
        frame["Title"].astype(str).str.strip().ne("")
        | frame["Author"].astype(str).str.strip().ne("")
        | frame["Series"].astype(str).str.strip().ne("")
    )
    return frame[has_book_data].copy()


def split_series_number(out, pd):
    extracted = out["Series"].astype(str).str.extract(r"^(.*?)[ ]*#([0-9]+(?:\.[0-9]+)?)\s*$")
    has_extracted = extracted[0].notna() & extracted[1].notna()
    if has_extracted.any():
        out.loc[has_extracted, "Series"] = extracted.loc[has_extracted, 0].map(normalize_title)
        empty_num = out["Series Number"].astype(str).str.strip().isin({"", "nan", "None"})
        use_extracted = has_extracted & empty_num
        out.loc[use_extracted, "Series Number"] = pd.to_numeric(
            extracted.loc[use_extracted, 1], errors="coerce"
        )
    return out


def dedupe_key(frame):
    title_key = frame["Title"].str.lower().str.replace(r"[^a-z0-9]+", "", regex=True)
    author_key = frame["Author"].str.lower().str.replace(r"[^a-z0-9]+", "", regex=True)
    series_key = frame["Series"].str.lower().str.replace(r"[^a-z0-9]+", "", regex=True)
    number_key = frame["Series Number"].astype(str).str.strip()
    return title_key + "|" + author_key + "|" + series_key + "|" + number_key


def aggregate_rows(frame):
    frame = frame.copy()
    frame["_key"] = dedupe_key(frame)
    dupes = frame[frame.duplicated("_key", keep=False)].sort_values(["_key", "Title"])

    grouped = (
        frame.groupby("_key", as_index=False)
        .agg(
            {
                "Title": "first",
                "Author": "first",
                "Year": "first",
                "Series": "first",
                "Series Number": "first",
                "Genre": "first",
                "Source": lambda s: "; ".join(sorted({x for x in s if x})),
                "Owned": "first",
                "Rating": "first",
                TIMES_READ_COLUMN: "first",
            }
        )
        .drop(columns=["_key"])
    )
    return grouped, dupes.drop(columns=["_key"])


def build_review_reports(frame):
    missing = frame[
        (frame["Title"].eq(""))
        | (frame["Author"].eq(""))
        | (frame["Year"].eq(""))
    ].copy()

    review = frame[
        (frame["Owned"].eq("Review"))
        | frame["Rating"].astype(str).str.strip().eq("Review")
        | frame["Title"].str.contains(r"\?|\[|\]", regex=True)
    ].copy()

    return review, missing


def pause_before_exit(should_pause: bool) -> None:
    if (not should_pause) or os.name != "nt":
        return
    try:
        import msvcrt

        print("\nPress any key to close this window...")
        msvcrt.getch()
    except Exception:
        input("\nPress Enter to close this window...")


def notify_user(message: str, is_error: bool = False) -> None:
    print(message)
    if os.name != "nt":
        return
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        if is_error:
            messagebox.showerror("Library Cleaner", message)
        else:
            messagebox.showinfo("Library Cleaner", message)
        root.destroy()
    except Exception:
        pass


def read_existing_master(output_path: Path, pd):
    if not output_path.exists():
        return None
    try:
        raw = pd.read_excel(output_path, sheet_name=DEFAULT_SHEETS["library"])
    except ValueError:
        raw = pd.read_excel(output_path)
    return prepare_frame(raw, display_source_name(output_path), pd, preserve_source=True)


def unique_key_count(frame) -> int:
    if frame is None or frame.empty:
        return 0
    return len(set(dedupe_key(frame)))


def new_book_count(source_rows, master_rows) -> int:
    if source_rows is None or source_rows.empty:
        return 0
    master_keys = set() if master_rows is None or master_rows.empty else set(dedupe_key(master_rows))
    source_keys = set(dedupe_key(source_rows))
    return len(source_keys - master_keys)


def series_key(value: object) -> str:
    return normalize_spaces(value).lower()


def existing_times_read_by_series(master_rows) -> dict[str, str]:
    if master_rows is None or master_rows.empty or TIMES_READ_COLUMN not in master_rows.columns:
        return {}

    values: dict[str, str] = {}
    for _, row in master_rows.iterrows():
        series = series_key(row.get("Series", ""))
        times_read = normalize_times_read(row.get(TIMES_READ_COLUMN, ""))
        if series and times_read and series not in values:
            values[series] = times_read
    return values


def apply_times_read_by_series(frame, preserved_values: dict[str, str], pd):
    if frame.empty:
        return frame

    out = frame.copy()
    out[TIMES_READ_COLUMN] = ""
    sortable = out.copy()
    sortable["_series_num_sort"] = pd.to_numeric(sortable["Series Number"], errors="coerce")
    sorted_index = sortable.sort_values(
        ["Series", "_series_num_sort", "Author", "Title"], na_position="last"
    ).index

    seen_series: set[str] = set()
    for idx in sorted_index:
        series = series_key(out.at[idx, "Series"])
        if series in seen_series:
            continue
        seen_series.add(series)
        out.at[idx, TIMES_READ_COLUMN] = preserved_values.get(series, "1")
    return out


def main() -> int:
    args = parse_args()

    try:
        pd = import_pandas()
    except RuntimeError as exc:
        notify_user(f"ERROR: {exc}", is_error=True)
        pause_before_exit(True)
        return 1

    out = output_path_for(args.output)
    inputs = discover_input_files(args.inputs, out)
    inputs = [path for path in inputs if not same_path_or_name(path, out)]
    if not inputs:
        notify_user(
            "No source input files found. Put .csv/.xlsx/.ods files in this folder or pass file paths in the command line."
            + f"\n\nFolder checked: {script_folder()}"
            + f"\nMaster file: {out}",
            is_error=True,
        )
        pause_before_exit(True)
        return 1

    print("Processing source files:")
    for p in inputs:
        print(f" - {p}")

    master_rows = None
    if out.exists():
        try:
            master_rows = read_existing_master(out, pd)
            print(f"Loaded existing master: {out}")
        except Exception as exc:
            print(f"Skipped existing master {out}: {exc}")

    source_frames = []
    for path in inputs:
        try:
            raw = read_table(path, pd)
            source_frames.append(prepare_frame(raw, display_source_name(path), pd))
        except Exception as exc:
            print(f"Skipped {path}: {exc}")

    if not source_frames:
        notify_user("No readable source input files were processed.", is_error=True)
        pause_before_exit(True)
        return 1

    source_rows = pd.concat(source_frames, ignore_index=True)
    frames = [source_rows]
    if master_rows is not None and not master_rows.empty:
        frames.insert(0, master_rows)
    all_rows = pd.concat(frames, ignore_index=True)

    previous_unique = unique_key_count(master_rows)
    source_unique = unique_key_count(source_rows)
    new_books = new_book_count(source_rows, master_rows)
    preserved_times_read = existing_times_read_by_series(master_rows)

    clean, dupes = aggregate_rows(all_rows)
    clean = apply_times_read_by_series(clean, preserved_times_read, pd)
    review, missing = build_review_reports(clean)

    by_author = clean.sort_values(["Author", "Title"], na_position="last")
    sortable = clean.copy()
    sortable["_series_num_sort"] = pd.to_numeric(sortable["Series Number"], errors="coerce")
    by_series = sortable.sort_values(
        ["Series", "_series_num_sort", "Author", "Title"], na_position="last"
    ).drop(columns=["_series_num_sort"])
    by_series = add_series_separators(by_series, pd)
    library = by_series.copy()

    with pd.ExcelWriter(out) as writer:
        library.to_excel(writer, sheet_name=DEFAULT_SHEETS["library"], index=False)
        by_author.to_excel(writer, sheet_name=DEFAULT_SHEETS["by_author"], index=False)
        by_series.to_excel(writer, sheet_name=DEFAULT_SHEETS["by_series"], index=False)
        review.to_excel(writer, sheet_name=DEFAULT_SHEETS["review"], index=False)
        dupes.to_excel(writer, sheet_name=DEFAULT_SHEETS["duplicates"], index=False)
        missing.to_excel(writer, sheet_name=DEFAULT_SHEETS["missing"], index=False)
        apply_column_widths(writer)

    notify_user(
        f"Updated master: {out}\n"
        f"New books added from source files: {new_books}\n"
        f"Previous master books: {previous_unique}\n"
        f"Unique source books: {source_unique}\n"
        f"Updated unique books: {len(clean)}\n"
        f"Potential duplicates: {len(dupes)}\n"
        f"Needs review: {len(review)}\n"
        f"Missing metadata: {len(missing)}"
    )

    pause_before_exit(args.pause_on_success)
    return 0


def apply_column_widths(writer) -> None:
    # Excel column width units are roughly character-based.
    # Convert inches -> width units using: pixels = inches*96, width=(pixels-5)/7.
    column_widths = {
        idx: ((inches * 96.0) - 5.0) / 7.0 for idx, inches in COLUMN_WIDTHS_INCHES.items()
    }
    for ws in writer.sheets.values():
        for col_idx, width in column_widths.items():
            if hasattr(ws, "set_column"):
                ws.set_column(col_idx, col_idx, width)
            else:
                col_letter = chr(ord("A") + col_idx)
                ws.column_dimensions[col_letter].width = width


def add_series_separators(frame, pd):
    if frame.empty:
        return frame
    rows = []
    previous_series = None
    for _, row in frame.iterrows():
        current_series = str(row.get("Series", "")).strip()
        if previous_series is not None and current_series != previous_series:
            rows.append({col: "" for col in frame.columns})
        rows.append(row.to_dict())
        previous_series = current_series
    return pd.DataFrame(rows, columns=frame.columns)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        error_path = script_folder() / "LibraryCleaner_Error.txt"
        details = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
        error_path.write_text(details, encoding="utf-8")
        notify_user(
            "Library Cleaner failed.\n"
            f"Error log saved to:\n{error_path}\n\n"
            "Please send that file so we can fix it quickly.",
            is_error=True,
        )
        pause_before_exit(False)
        raise