#!/usr/bin/env python3
"""Log an English word to a daily-sheet Excel workbook without duplicates."""

from __future__ import annotations

import argparse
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


def append_word(
    workbook_path: Path,
    word: str,
    title: str,
    phonetic: str | None = None,
    meaning: str | None = None,
) -> str:
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    wb = load_or_create(workbook_path)

    ws, row = find_word_cell(wb, word)
    if ws is not None and row is not None:
        status = "exists"
    else:
        ws = wb[title] if title in wb.sheetnames else wb.create_sheet(title)
        row = 1 if ws.max_row == 1 and ws.cell(row=1, column=1).value is None else ws.max_row + 1
        ws.cell(row=row, column=1, value=word)
        status = "added"

    if phonetic:
        ws.cell(row=row, column=PHONETIC_COLUMN, value=phonetic)
    if meaning:
        ws.cell(row=row, column=MEANING_COLUMN, value=meaning)

    if status == "added" or phonetic or meaning:
        wb.save(workbook_path)

    return status


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--word", required=True, help="English word to record")
    parser.add_argument(
        "--workbook",
        default=str(DEFAULT_WORKBOOK),
        help=f"Target .xlsx workbook path (default: {DEFAULT_WORKBOOK})",
    )
    parser.add_argument("--date", default=date.today().isoformat(), help="Date sheet as YYYY-MM-DD")
    parser.add_argument("--sheet-name", help="Explicit Excel sheet name")
    parser.add_argument("--phonetic", help="Phonetic transcription to store in column 2 of the word row")
    parser.add_argument("--meaning", help="Concise Chinese meaning to store in column 8 of the word row")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        word = normalize_word(args.word)
        title = sheet_title(args.sheet_name or args.date)
        phonetic = args.phonetic.strip() if args.phonetic else None
        meaning = args.meaning.strip() if args.meaning else None
        status = append_word(Path(args.workbook), word, title, phonetic, meaning)
    except Exception as exc:  # Keep CLI output compact for fast agent use.
        print(f"invalid\t{args.word}\t{exc}")
        return 2

    print(f"{status}\t{word}\t{title}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
