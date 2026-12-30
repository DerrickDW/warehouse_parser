import argparse
from pathlib import Path

import pandas as pd

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_RULES_DIR = REPO_ROOT / "Rules"


def expand_duplicate_parts(input_file: Path, output_file: Path) -> int:
    try:
        df = pd.read_csv(input_file, encoding="utf-8-sig", dtype=str, keep_default_na=False)
    except pd.errors.EmptyDataError:
        df = pd.DataFrame(columns=["part_number", "types"])

    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    if not df.empty and not {"part_number", "types"}.issubset(df.columns):
        raise ValueError(f"{input_file.name} must contain columns: part_number,types")

    rows = []
    if not df.empty:
        for raw_part, raw_types in zip(df["part_number"].tolist(), df["types"].tolist()):
            part = str(raw_part).strip()
            raw_types = str(raw_types).strip()
            if not part or not raw_types:
                continue
            for t in raw_types.split("+"):
                t = t.strip().upper()
                if t:
                    rows.append({"part_number": part, "type": t})

    if rows:
        expanded = pd.DataFrame(rows)
        expanded = expanded.drop_duplicates(subset=["part_number", "type"])
        expanded = expanded.sort_values(["part_number", "type"], key=lambda s: s.astype(str).str.upper())
    else:
        expanded = pd.DataFrame(columns=["part_number", "type"])

    output_file.parent.mkdir(parents=True, exist_ok=True)
    expanded.to_csv(output_file, index=False, encoding="utf-8")
    print(f"Wrote {output_file} ({len(expanded)} rows)")
    return len(expanded)


def main():
    ap = argparse.ArgumentParser(description="Expand duplicate_parts.csv into duplicate_parts_expanded.csv.")
    ap.add_argument(
        "--input",
        type=Path,
        default=DEFAULT_RULES_DIR / "duplicate_parts.csv",
        help="Input duplicate_parts.csv path",
    )
    ap.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_RULES_DIR / "duplicate_parts_expanded.csv",
        help="Output duplicate_parts_expanded.csv path",
    )
    args = ap.parse_args()
    expand_duplicate_parts(args.input, args.output)


if __name__ == "__main__":
    main()