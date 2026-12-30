import argparse
import csv
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from rules_io import normalize_part_for_validation


def jsonl_to_csv(input_path: Path, out_path: Path) -> int:
    seen: dict[str, str] = {}

    with input_path.open("r", encoding="utf-8-sig") as f:
        print(f"[INFO] Reading {input_path}")
        for line in f:
            line = line.strip()
            if not line:
                continue
            row = json.loads(line)

            part = normalize_part_for_validation(row.get("Part Number"))
            desc = str(row.get("Part Description") or "").strip()

            if not part:
                continue

            # keep first good desc, ignore dupes
            if part not in seen and desc:
                seen[part] = desc

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", newline="", encoding="utf-8") as f:
        print(f"Outputting to {out_path}")
        writer = csv.writer(f)
        writer.writerow(["Part Number", "Part Description"])

        for part, desc in seen.items():
            writer.writerow([part, desc])

    print(f"[OK] Built scraped CSV with {len(seen)} unique parts")
    return len(seen)


def main():
    ap = argparse.ArgumentParser(description="Convert a scraped JSONL catalog into a CSV rules file.")
    ap.add_argument("--input", required=True, type=Path, help="Path to input .jsonl file")
    ap.add_argument("--output", required=True, type=Path, help="Path to output .csv file")
    args = ap.parse_args()
    jsonl_to_csv(args.input, args.output)


if __name__ == "__main__":
    main()