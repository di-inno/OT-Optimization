from __future__ import annotations

import argparse
import json
from pathlib import Path

import pandas as pd

from preset_parser import parse_shift_rows


def import_master(source: Path, output: Path) -> tuple[int, int]:
    raw = pd.read_excel(source, sheet_name=0, header=1)
    rows = raw.to_dict("records")
    presets, segments = parse_shift_rows(rows)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(
        json.dumps({"presets": presets, "segments": segments}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return len(presets), len(segments)


def main():
    parser = argparse.ArgumentParser(description="Import corporate preset shift master to structured JSON")
    parser.add_argument("source", type=Path, nargs="?", default=Path("reference/กะการทำงาน.xlsx"))
    parser.add_argument("--output", type=Path, default=Path("data/preset_library.json"))
    args = parser.parse_args()
    presets, segments = import_master(args.source, args.output)
    print(f"Imported {presets} presets and {segments} segments -> {args.output}")
    print("Run: python template_generator.py to rebuild all templates")


if __name__ == "__main__":
    main()
