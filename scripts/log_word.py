#!/usr/bin/env python3
"""Log an English word to a daily-sheet Excel workbook without duplicates.

Supports both single word and batch (JSON) modes.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook


DEFAULT_WORKBOOK = Path(r"C:\Users\LuZIyu\Documents\英语学习\单词记录.xlsx")
WORD_RE = re.compile(r"^[A-Za-z][A-Za-z'\- ]{0,63}$")
PHONETIC_COLUMN = 2
MEANING_COLUMN = 8


def normalize_word(raw: str) -> str:
    word = " ".join(raw.strip().split()).lower()
    if not WORD_RE.fullmatch(word):
        raise ValueError("word must be an English word or short phrase")
    return word


def sheet_title(raw: str) -> str:
    title = re.sub(r"[:\\/?*\[\]]", "-", raw.strip())[:31]
    if not title:
        raise ValueError("sheet name cannot be empty")
    return title


def load_or_create(path: Path) -> Workbook:
    if path.exists():
        return load_workbook(path)

    wb = Workbook()
    default = wb.active
    wb.remove(default)
    return wb


def find_word_cell(wb: Workbook, word: str):
    for ws in wb.worksheets:
        for row in range(1, ws.max_row + 1):
            value = ws.cell(row=row, column=1).value
            if isinstance(value, str) and value.strip().lower() == word:
                return ws, row
    return None, None


def append_word_to_wb(
    wb: Workbook,
    word: str,
    title: str,
    phonetic: str | None = None,
    meaning: str | None = None,
) -> tuple[str, bool]:
    """Append a single word to an already loaded workbook.

    Returns (status, needs_save) where status is 'added' or 'exists',
    and needs_save indicates if the workbook was modified.
    """
    ws, row = find_word_cell(wb, word)
    needs_save = False

    if ws is not None and row is not None:
        status = "exists"
    else:
        ws = wb[title] if title in wb.sheetnames else wb.create_sheet(title)
        row = 1 if ws.max_row == 1 and ws.cell(row=1, column=1).value is None else ws.max_row + 1
        ws.cell(row=row, column=1, value=word)
        status = "added"
        needs_save = True

    if phonetic:
        ws.cell(row=row, column=PHONETIC_COLUMN, value=phonetic)
        needs_save = True
    if meaning:
        ws.cell(row=row, column=MEANING_COLUMN, value=meaning)
        needs_save = True

    return status, needs_save


def append_word(
    workbook_path: Path,
    word: str,
    title: str,
    phonetic: str | None = None,
    meaning: str | None = None,
) -> str:
    """Single word mode: open workbook, append one word, save, and return status."""
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    wb = load_or_create(workbook_path)

    status, needs_save = append_word_to_wb(wb, word, title, phonetic, meaning)

    if needs_save:
        wb.save(workbook_path)

    return status


def append_words_batch(
    workbook_path: Path,
    words: list[dict],
    title: str,
) -> list[tuple[str, str, str | Exception]]:
    """Batch mode: open workbook once, append all words, save once, return results.

    Returns list of (status, word, title_or_exception) tuples.
    """
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    wb = load_or_create(workbook_path)

    results = []
    needs_save = False

    for entry in words:
        try:
            raw_word = entry.get("word", "")
            word = normalize_word(raw_word)
            phonetic = entry.get("phonetic", "").strip() or None
            meaning = entry.get("meaning", "").strip() or None

            status, modified = append_word_to_wb(wb, word, title, phonetic, meaning)
            if modified:
                needs_save = True
            results.append((status, word, title))
        except Exception as exc:
            results.append(("invalid", raw_word, exc))

    if needs_save:
        wb.save(workbook_path)

    return results


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--word",
        help="Single English word to record (use either --word or --batch)",
    )
    parser.add_argument(
        "--batch",
        help="JSON array of words to record in batch: "
        '[{"word":"...","phonetic":"...","meaning":"..."}, ...]',
    )
    parser.add_argument(
        "--workbook",
        default=str(DEFAULT_WORKBOOK),
        help=f"Target .xlsx workbook path (default: {DEFAULT_WORKBOOK})",
    )
    parser.add_argument("--date", default=date.today().isoformat(), help="Date sheet as YYYY-MM-DD")
    parser.add_argument("--sheet-name", help="Explicit Excel sheet name")
    parser.add_argument("--phonetic", help="Phonetic transcription to store in column 2 of the word row (single mode only)")
    parser.add_argument("--meaning", help="Concise Chinese meaning to store in column 8 of the word row (single mode only)")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    title = sheet_title(args.sheet_name or args.date)
    workbook_path = Path(args.workbook)

    if args.batch:
        # Batch mode
        try:
            words = json.loads(args.batch)
            if not isinstance(words, list):
                raise ValueError("batch must be a JSON array")
        except json.JSONDecodeError as exc:
            print(f"invalid\t<json>\t{exc}")
            return 2
        except ValueError as exc:
            print(f"invalid\t<json>\t{exc}")
            return 2

        results = append_words_batch(workbook_path, words, title)
        exit_code = 0
        for status, word, extra in results:
            if status == "invalid":
                print(f"invalid\t{word}\t{extra}")
                exit_code = 2
            else:
                print(f"{status}\t{word}\t{extra}")
        return exit_code

    # Single word mode (backward compatible)
    if not args.word:
        print("error: --word is required when not using --batch")
        return 1

    try:
        word = normalize_word(args.word)
        phonetic = args.phonetic.strip() if args.phonetic else None
        meaning = args.meaning.strip() if args.meaning else None
        status = append_word(workbook_path, word, title, phonetic, meaning)
    except Exception as exc:  # Keep CLI output compact for fast agent use.
        print(f"invalid\t{args.word}\t{exc}")
        return 2

    print(f"{status}\t{word}\t{title}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
