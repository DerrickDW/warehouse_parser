"""Shared normalization and CSV rule I/O helpers for warehouse_parser."""

import csv
import re
from pathlib import Path
from typing import Optional

import pandas as pd

HYPHENS_RE = re.compile(r"[\u2010\u2011\u2012\u2013\u2014\u2212]")


def normalize_part_for_validation(s: str) -> str:
    """Strip parentheses text and normalize spacing/case for dictionary checks only."""
    if s is None:
        return ""
    s = str(s).strip()
    if not s:
        return ""
    s = HYPHENS_RE.sub("-", s)
    s = s.split("(", 1)[0].strip()  # strip (DESC) etc
    s = re.sub(r"\s+", "", s)  # remove whitespace
    s = s.upper()
    s = re.sub(r"-{2,}", "-", s)
    return s


normalize_part_number = normalize_part_for_validation


def part_lookup_candidates(part: str) -> list[str]:
    """Return exact part first, followed by prefix/bare alternates.

    - Prefixed parts (A-/R-) return [part, bare].
    - Bare parts return [part, A-part, R-part].
    """
    if not part:
        return []
    if part.startswith(("A-", "R-")) and len(part) > 2:
        return [part, part[2:]]
    return [part, "A-" + part, "R-" + part]


def read_csv_strings(csv_path: Path) -> Optional[pd.DataFrame]:
    """Read a CSV as raw strings with BOM handling, returning None on error."""
    try:
        df = pd.read_csv(csv_path, encoding="utf-8-sig", dtype=str, keep_default_na=False)
    except pd.errors.EmptyDataError:
        print(f"[WARN] CSV file is empty: {csv_path}")
        return pd.DataFrame()
    except Exception as e:
        print(f"[WARN] Failed reading CSV file {csv_path}: {e}")
        return None
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    return df


def read_rule_csv(path: Path, required_columns: list[str]) -> pd.DataFrame:
    """Read a rule CSV safely as strings with BOM handling and normalized headers."""
    if not path.exists():
        return pd.DataFrame(columns=required_columns)
    try:
        df = pd.read_csv(path, encoding="utf-8-sig", dtype=str, keep_default_na=False)
    except pd.errors.EmptyDataError:
        return pd.DataFrame(columns=required_columns)
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    if not set(required_columns).issubset(df.columns):
        cols = ", ".join(required_columns)
        raise ValueError(f"{path.name} must contain columns: {cols}")
    return df


def write_rule_csv(df: pd.DataFrame, path: Path) -> None:
    """Write a rule CSV deterministically in UTF-8 without index column."""
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8")


def count_csv_rows(path: Path) -> Optional[int]:
    """Fast CSV data-row counter (excludes header).

    Returns None if missing, 0 if empty/header-only, row count otherwise,
    or -1 on read/decode error.
    """
    if not path.exists():
        return None
    try:
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            try:
                next(reader)  # skip header row
            except StopIteration:
                return 0
            return sum(1 for _ in reader)
    except Exception:
        return -1


def add_valid_part_rule(rules_dir: Path, raw_part: str) -> tuple[bool, str]:
    """Add a normalized part number to valid_part_numbers.csv. Returns (added, part)."""
    part = normalize_part_number(raw_part)
    if not part:
        raise ValueError("Selected row has no valid normalized part number.")

    path = rules_dir / "valid_part_numbers.csv"
    df = read_rule_csv(path, ["part_number"])
    df["_norm"] = df["part_number"].map(normalize_part_number)
    df = df[df["_norm"] != ""].copy()

    if part in set(df["_norm"]):
        return False, part

    new_row = pd.DataFrame([{"part_number": part, "_norm": part}])
    df = pd.concat([df, new_row], ignore_index=True)
    df = df.drop_duplicates(subset=["_norm"], keep="first").drop(columns=["_norm"])
    df = df.sort_values("part_number", key=lambda s: s.astype(str).str.upper())
    write_rule_csv(df, path)
    return True, part


def upsert_correction_rule(rules_dir: Path, raw_bad: str, raw_good: str) -> tuple[str, str, str]:
    """Add or update a correction rule in part_corrections.csv. Returns (action, bad, good)."""
    bad = normalize_part_number(raw_bad)
    good = normalize_part_number(raw_good)
    if not bad or not good:
        raise ValueError("Need both a source part and a correction target.")
    if bad == good:
        raise ValueError(f"Source and target are identical ({bad}). Enter a different corrected part number.")

    path = rules_dir / "part_corrections.csv"
    df = read_rule_csv(path, ["bad_part", "good_part"])
    df["_bad_norm"] = df["bad_part"].map(normalize_part_number)
    df = df[df["_bad_norm"] != ""].copy()

    mask = df["_bad_norm"] == bad
    if mask.any():
        df.loc[mask, "bad_part"] = bad
        df.loc[mask, "good_part"] = good
        action = "updated"
    else:
        new_row = pd.DataFrame([{"bad_part": bad, "good_part": good, "_bad_norm": bad}])
        df = pd.concat([df, new_row], ignore_index=True)
        action = "added"

    df = df.drop_duplicates(subset=["_bad_norm"], keep="last").drop(columns=["_bad_norm"])
    df = df.sort_values("bad_part", key=lambda s: s.astype(str).str.upper())
    write_rule_csv(df, path)
    return action, bad, good


def add_manual_duplicate_rule(rules_dir: Path, raw_part: str, raw_type: str) -> tuple[bool, str, str]:
    """Add a manual duplicate rule to duplicate_parts_manual.csv. Returns (added, part, rule_type)."""
    part = normalize_part_number(raw_part)
    rule_type = str(raw_type or "").strip().upper()
    if not part or not rule_type:
        raise ValueError("Need both a part number and a duplicate type.")

    path = rules_dir / "duplicate_parts_manual.csv"
    df = read_rule_csv(path, ["part_number", "type"])
    df["_part_norm"] = df["part_number"].map(normalize_part_number)
    df["_type_norm"] = df["type"].astype(str).str.strip().str.upper()
    df = df[(df["_part_norm"] != "") & (df["_type_norm"] != "")].copy()

    mask = (df["_part_norm"] == part) & (df["_type_norm"] == rule_type)
    if mask.any():
        return False, part, rule_type

    new_row = pd.DataFrame([
        {
            "part_number": part,
            "type": rule_type,
            "_part_norm": part,
            "_type_norm": rule_type,
        }
    ])
    df = pd.concat([df, new_row], ignore_index=True)
    df = df.drop_duplicates(subset=["_part_norm", "_type_norm"], keep="first").drop(
        columns=["_part_norm", "_type_norm"]
    )
    df = df.sort_values(["part_number", "type"], key=lambda s: s.astype(str).str.upper())
    write_rule_csv(df, path)
    return True, part, rule_type


def remove_manual_duplicate_rules(rules_dir: Path, raw_part: str) -> tuple[int, str]:
    """Remove all manual duplicate rules for a part. Returns (removed_count, part)."""
    part = normalize_part_number(raw_part)
    if not part:
        raise ValueError("Select an unknown part or type a part number first.")

    path = rules_dir / "duplicate_parts_manual.csv"
    if not path.exists():
        return 0, part

    df = read_rule_csv(path, ["part_number", "type"])
    before = len(df)
    keep_mask = df["part_number"].map(normalize_part_number) != part
    df = df[keep_mask].copy()
    removed = before - len(df)
    if removed == 0:
        return 0, part

    write_rule_csv(df, path)
    return removed, part


def upsert_description_override(rules_dir: Path, raw_part: str, description_text: str) -> tuple[str, str]:
    """Add or update a description override in description_overrides.csv. Returns (action, part)."""
    part = normalize_part_number(raw_part)
    desc = str(description_text or "").strip()
    if not part:
        raise ValueError("Select an unknown part or type a part number first.")
    if not desc:
        raise ValueError("Enter description override text first.")

    path = rules_dir / "description_overrides.csv"
    df = read_rule_csv(path, ["part_number", "description_override"])
    df["_part_norm"] = df["part_number"].map(normalize_part_number)
    df = df[df["_part_norm"] != ""].copy()

    mask = df["_part_norm"] == part
    if mask.any():
        df.loc[mask, "part_number"] = part
        df.loc[mask, "description_override"] = desc
        action = "updated"
    else:
        new_row = pd.DataFrame([
            {"part_number": part, "description_override": desc, "_part_norm": part}
        ])
        df = pd.concat([df, new_row], ignore_index=True)
        action = "added"

    df = df.drop_duplicates(subset=["_part_norm"], keep="last").drop(columns=["_part_norm"])
    df = df.sort_values("part_number", key=lambda s: s.astype(str).str.upper())
    write_rule_csv(df, path)
    return action, part


def remove_description_override(rules_dir: Path, raw_part: str) -> tuple[int, str]:
    """Remove a description override for a part. Returns (removed_count, part)."""
    part = normalize_part_number(raw_part)
    if not part:
        raise ValueError("Select an unknown part or type a part number first.")

    path = rules_dir / "description_overrides.csv"
    if not path.exists():
        return 0, part

    df = read_rule_csv(path, ["part_number", "description_override"])
    before = len(df)
    keep_mask = df["part_number"].map(normalize_part_number) != part
    df = df[keep_mask].copy()
    removed = before - len(df)
    if removed == 0:
        return 0, part

    write_rule_csv(df, path)
    return removed, part
