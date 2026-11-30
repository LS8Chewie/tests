#!/usr/bin/env python3
"""Incrementally merge spreadsheet exports into Master Library.xlsx.

Only files directly beside this script are scanned. Successfully processed
source files are moved into ./Holding after the master workbook is saved.
"""

from __future__ import annotations

import argparse
import logging
import math
import traceback
import os
import re
import shutil
import sys
import unicodedata
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    import pandas as pd

DEFAULT_OUTPUT = "Master Library.xlsx"
SUPPORTED_SUFFIXES = {".csv", ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods"}
LOG_FILENAME = "LibraryCleaner.log"
HOLDING_FOLDER = "Holding"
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
    parser.add_argument("--no-pause", action="store_true", help="Do not pause before closing.")
    return parser.parse_args()


def import_pandas():
    try:
        import pandas as pd
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "Missing dependency: pandas. Install with: pip install pandas openpyxl odfpy xlrd pyxlsb"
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


def discover_input_files(output_path: Path) -> list[Path]:
    """Find supported files in this script's folder only; never recurse."""
    here = script_folder()
    return [
        p for p in sorted(here.iterdir(), key=lambda item: item.name.casefold())
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_SUFFIXES
        and not same_path_or_name(p, output_path)
        and p.name.casefold() != "master library.tmp.xlsx"
        and not p.name.startswith("~$")
    ]


def read_table(path: Path, pd):
    suffix = path.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(path)
        return maybe_reheader_table(df, pd)
    if suffix in {".xlsx", ".xls", ".xlsm", ".xlsb", ".ods"}:
        engine = {"ods": "odf", "xls": "xlrd", "xlsx": "openpyxl", "xlsm": "openpyxl", "xlsb": "pyxlsb"}.get(suffix[1:])
        try:
            raw = pd.read_excel(path, header=None, engine=engine)
        except ImportError as exc:
            dependency = {"xls": "xlrd", "ods": "odfpy", "xlsx": "openpyxl", "xlsm": "openpyxl", "xlsb": "pyxlsb"}.get(suffix[1:], "the required Excel reader")
            raise RuntimeError(f"Cannot read {path.name}; install dependency: pip install {dependency}") from exc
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
    try:
        number = float(raw)
        if math.isfinite(number) and number >= 0 and number.is_integer():
            return str(int(number))
    except (TypeError, ValueError):
        pass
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

    def first_nonempty(values):
        for value in values:
            if normalize_spaces(value):
                return value
        return ""

    def highest_times_read(values):
        numbers = []
        for value in values:
            raw = normalize_times_read(value)
            if not raw:
                continue
            try:
                number = float(raw)
                if math.isfinite(number) and number >= 0:
                    numbers.append(number)
            except (TypeError, ValueError):
                continue
        if not numbers:
            return "1"
        highest = max(numbers)
        return str(int(highest)) if highest.is_integer() else str(highest)

    grouped = (
        frame.groupby("_key", as_index=False, sort=False)
        .agg({
            "Title": first_nonempty,
            "Author": first_nonempty,
            "Year": first_nonempty,
            "Series": first_nonempty,
            "Series Number": first_nonempty,
            "Genre": first_nonempty,
            "Source": lambda values: "; ".join(sorted({normalize_spaces(x) for x in values if normalize_spaces(x)})),
            "Owned": lambda values: "Yes" if any(normalize_flag(x) == "Yes" for x in values) else first_nonempty(values),
            "Rating": first_nonempty,
            TIMES_READ_COLUMN: highest_times_read,
        })
        .drop(columns=["_key"])
    )
    grouped[TIMES_READ_COLUMN] = grouped[TIMES_READ_COLUMN].map(
        lambda value: normalize_times_read(value) or "1"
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


def configure_logging() -> logging.Logger:
    logger = logging.getLogger("library_cleaner")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    class ConsoleFormatter(logging.Formatter):
        COLORS = {logging.INFO: "\033[36m", logging.WARNING: "\033[33m", logging.ERROR: "\033[31m"}
        RESET = "\033[0m"

        def format(self, record):
            message = super().format(record)
            if sys.stdout.isatty():
                return f"{self.COLORS.get(record.levelno, '')}{message}{self.RESET}"
            return message

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(ConsoleFormatter("%(asctime)s | %(levelname)-7s | %(message)s", "%H:%M:%S"))
    logger.addHandler(console)
    file_handler = logging.FileHandler(script_folder() / LOG_FILENAME, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", "%Y-%m-%d %H:%M:%S"))
    logger.addHandler(file_handler)
    return logger


def read_existing_master(output_path: Path, pd, logger):
    if not output_path.exists():
        logger.info("No existing Master Library found; a new one will be created.")
        return None
    logger.info("Loading existing master workbook: %s", output_path.name)
    raw = pd.read_excel(output_path, sheet_name=DEFAULT_SHEETS["library"])
    master = prepare_frame(raw, display_source_name(output_path), pd, preserve_source=True)
    logger.info("Loaded %d existing book record(s).", len(master))
    return master


def move_processed_sources(paths: list[Path], logger) -> tuple[int, int]:
    holding = script_folder() / HOLDING_FOLDER
    holding.mkdir(exist_ok=True)
    moved = 0
    failed = 0
    for source in paths:
        try:
            destination = holding / source.name
            if destination.exists():
                counter = 1
                while (holding / f"{source.stem} ({counter}){source.suffix}").exists():
                    counter += 1
                destination = holding / f"{source.stem} ({counter}){source.suffix}"
            shutil.move(str(source), str(destination))
            logger.info("Moved source to Holding: %s", destination.name)
            moved += 1
        except Exception as exc:
            logger.error("Could not move %s to Holding: %s", source.name, exc)
            failed += 1
    return moved, failed


def main() -> int:
    args = parse_args()
    logger = None
    try:
        pd = import_pandas()
        logger = configure_logging()
        folder = script_folder()
        output_path = folder / DEFAULT_OUTPUT

        logger.info("=" * 68)
        logger.info("Library Cleaner 1.1 starting")
        logger.info("Working folder: %s", folder)
        logger.info("Master workbook: %s", output_path.name)
        logger.info("Searching this folder only; no parent folders or subfolders.")

        inputs = discover_input_files(output_path)
        logger.info("Found %d source file(s).", len(inputs))
        for path in inputs:
            logger.info("Source found: %s", path.name)

        master_rows = read_existing_master(output_path, pd, logger)

        if not inputs:
            if master_rows is None:
                logger.error("No source spreadsheets found and no Master Library exists.")
                return 1
            logger.info("No new source files found. Existing Master Library was left unchanged.")
            logger.info("Run complete; no files moved.")
            return 0

        source_frames = []
        processed_sources = []
        failed_sources = []
        for path in inputs:
            logger.info("Reading: %s", path.name)
            try:
                raw = read_table(path, pd)
                prepared = prepare_frame(raw, display_source_name(path), pd)
                source_frames.append(prepared)
                processed_sources.append(path)
                logger.info("Read %d book record(s) from %s.", len(prepared), path.name)
            except Exception as exc:
                failed_sources.append(path)
                logger.exception("FAILED to read %s: %s", path.name, exc)

        if not source_frames:
            logger.error("No source files could be read. Master Library unchanged; source files were not moved.")
            return 1

        source_rows = pd.concat(source_frames, ignore_index=True)
        frames = [source_rows]
        if master_rows is not None and not master_rows.empty:
            frames.insert(0, master_rows)
        all_rows = pd.concat(frames, ignore_index=True)

        previous_unique = unique_key_count(master_rows)
        source_unique = unique_key_count(source_rows)
        new_books = new_book_count(source_rows, master_rows)
        logger.info("Combined %d master row(s) with %d source row(s).", len(master_rows) if master_rows is not None else 0, len(source_rows))
        logger.info("Unique source books: %d; new books to add: %d.", source_unique, new_books)

        clean, dupes = aggregate_rows(all_rows)
        review, missing = build_review_reports(clean)
        logger.info("Deduplication complete: %d unique books; %d duplicate rows flagged.", len(clean), len(dupes))
        logger.info("Times Read: highest existing value kept per book; blank values defaulted to 1.")

        by_author = clean.sort_values(["Author", "Title"], na_position="last")
        sortable = clean.copy()
        sortable["_series_num_sort"] = pd.to_numeric(sortable["Series Number"], errors="coerce")
        by_series = sortable.sort_values(
            ["Series", "_series_num_sort", "Author", "Title"], na_position="last"
        ).drop(columns=["_series_num_sort"])
        by_series = add_series_separators(by_series, pd)
        library = by_series.copy()

        temp_output = output_path.with_name("Master Library.tmp.xlsx")
        logger.info("Generating the six workbook sheets...")
        try:
            with pd.ExcelWriter(temp_output, engine="openpyxl") as writer:
                library.to_excel(writer, sheet_name=DEFAULT_SHEETS["library"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["library"])
                by_author.to_excel(writer, sheet_name=DEFAULT_SHEETS["by_author"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["by_author"])
                by_series.to_excel(writer, sheet_name=DEFAULT_SHEETS["by_series"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["by_series"])
                review.to_excel(writer, sheet_name=DEFAULT_SHEETS["review"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["review"])
                dupes.to_excel(writer, sheet_name=DEFAULT_SHEETS["duplicates"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["duplicates"])
                missing.to_excel(writer, sheet_name=DEFAULT_SHEETS["missing"], index=False)
                logger.info("Created sheet: %s", DEFAULT_SHEETS["missing"])
                apply_column_widths(writer)
            temp_output.replace(output_path)
        except Exception:
            if temp_output.exists():
                temp_output.unlink()
            raise

        logger.info("Master Library saved successfully.")
        moved, move_failed = move_processed_sources(processed_sources, logger)
        logger.info("-" * 68)
        logger.info("RUN SUMMARY")
        logger.info("Previous master books: %d", previous_unique)
        logger.info("Unique books in source files: %d", source_unique)
        logger.info("New books added: %d", new_books)
        logger.info("Updated master books: %d", len(clean))
        logger.info("Duplicate rows listed: %d", len(dupes))
        logger.info("Needs review: %d", len(review))
        logger.info("Missing metadata: %d", len(missing))
        logger.info("Source files moved to Holding: %d", moved)
        logger.info("Source files left for retry: %d", len(failed_sources) + move_failed)
        logger.info("Log file: %s", (folder / LOG_FILENAME).name)
        logger.info("Library Cleaner 1.1 finished.")
        return 0
    except Exception as exc:
        if logger:
            logger.exception("FATAL ERROR: %s", exc)
        else:
            print(f"FATAL ERROR: {exc}")
            print(traceback.format_exc())
        return 1
    finally:
        if os.name == "nt" and not args.no_pause:
            try:
                import msvcrt
                print("\nPress any key to close this window...")
                msvcrt.getch()
            except Exception:
                input("\nPress Enter to close this window...")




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