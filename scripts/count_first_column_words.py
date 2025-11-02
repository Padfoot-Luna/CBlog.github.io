#!/usr/bin/env python3
"""???? Excel ????????????????

?????

```bash
python scripts/count_first_column_words.py data/excels --output word_stats.csv
```

????????????????????????????????
`.xls`?`.xlsx`?`.xlsm`?`.xlsb` ????????????????????
??????????????? CSV?
"""

from __future__ import annotations

import argparse
import csv
import re
from collections import Counter
from pathlib import Path
from typing import Iterable, Iterator, Sequence

import pandas as pd


WORD_PATTERN = re.compile(r"[A-Za-z']+")


def iter_excel_files(paths: Sequence[Path]) -> Iterator[Path]:
    for path in paths:
        if path.is_dir():
            yield from (p for p in path.rglob("*.xls*") if p.suffix.lower() in {".xls", ".xlsx", ".xlsm", ".xlsb"})
        elif path.is_file() and path.suffix.lower() in {".xls", ".xlsx", ".xlsm", ".xlsb"}:
            yield path


def extract_words_from_cell(value: object) -> Iterable[str]:
    if value is None:
        return []
    if isinstance(value, float) and value != value:  # NaN
        return []

    text = str(value)
    if not text:
        return []

    return WORD_PATTERN.findall(text)


def count_words(files: Iterable[Path]) -> Counter[str]:
    counter: Counter[str] = Counter()

    for file_path in files:
        try:
            df = pd.read_excel(file_path, header=None, usecols=[0], dtype=str)
        except Exception as exc:  # pragma: no cover - ??????????/????
            print(f"?????? {file_path}: {exc}")
            continue

        for cell in df.iloc[:, 0]:
            for word in extract_words_from_cell(cell):
                counter[word.lower()] += 1

    return counter


def write_csv(counter: Counter[str], output_path: Path) -> None:
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["word", "count"])
        for word, count in counter.most_common():
            writer.writerow([word, count])


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="???? Excel ????????????")
    parser.add_argument(
        "paths",
        nargs="+",
        type=Path,
        help="Excel ????? Excel ?????",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="??????????? CSV ??",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    excel_files = list(iter_excel_files(args.paths))

    if not excel_files:
        print("??? Excel ???????????")
        return 1

    counter = count_words(excel_files)

    if not counter:
        print("??????????????")
        return 0

    print("????????????")
    for word, count in counter.most_common():
        print(f"{word}: {count}")

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        write_csv(counter, args.output)
        print(f"????? {args.output}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
