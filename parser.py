import re
try:
    import pdfplumber
except ImportError:
    pdfplumber = None
from openpyxl import Workbook
import sys
from pathlib import Path
import csv

from rules_io import (
    HYPHENS_RE,
    normalize_part_for_validation,
    part_lookup_candidates,
    read_csv_strings,
)

_part_lookup_candidates = part_lookup_candidates

DEBUG = False
if DEBUG:
    print("🐒 systems stable")

# --- PO ---
PO_RE = re.compile(r"\bPO\s*#?\s*(\d+)\b", re.IGNORECASE)

def extract_po(page_text: str) -> str:
    if not page_text:
        return ""
    m = PO_RE.search(page_text)
    return m.group(1) if m else ""


# --- Items (core accuracy: Qty + A-/R- + Line/Item only) ---
ITEM_LINE_RE = re.compile(
    r"^\s*(?P<qty>\d{1,6})\s+(?P<prefix>[AR])\s*-\s*(?P<item>\S+)\s*(?P<desc>.*\S)?\s*$",
    re.IGNORECASE,
)

DESC_TRAILING_PACK_RE = re.compile(
    r"""
    (?:\s+
        (?:
            BAG\s*\d+\s*[Xx]\s*\d+ |
            BAG\s*&\s*LABEL |
            LABEL\s*(?:\d+|[A-Z]{1,3}) |
            TAG\s*\d+(?:\s*[A-Z])? |
            BX\s*[A-Z0-9]+ |
            BOX\s*\d+ |
            PACK\s+OF\s*\d+ |
            CASE\s*QTY\s*:\s*\d+ |
            W/\s*BEARING |
            [CF]\d{1,2}\s*-\s*[A-Z]\s*-\s*[A-Z0-9]{1,2} |     # C37- F- 04, F06- D- O1
            \d+\.\d+(?:\.[A-Z0-9]+)+                    # 6.05.C38.1K3
        )
    )\s*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

DESC_TRAILING_MFGNUM_RE = re.compile(
    r"\s+\d{4,6}(?:\s+LABEL\s*[A-Z]{1,3})?\s*$",
    re.IGNORECASE,
)

def load_part_corrections(csv_path: Path) -> dict[str, str]:
    if not csv_path.exists():
        print(f"[WARN] corrections file not found: {csv_path} (corrections disabled)")
        return {}

    df = read_csv_strings(csv_path)
    if df is None or df.empty:
        return {}
    if not {"bad_part", "good_part"}.issubset(df.columns):
        print(f"[WARN] {csv_path} must have columns bad_part,good_part (corrections disabled)")
        return {}

    mapping = {}
    for raw_bad, raw_good in zip(df["bad_part"].tolist(), df["good_part"].tolist()):
        bad = normalize_part_for_validation(raw_bad)
        good = normalize_part_for_validation(raw_good)
        if bad and good and bad != good:
            mapping[bad] = good

    print(f"[OK] Loaded {len(mapping)} corrections from {csv_path}")
    return mapping


def load_scraped_parts(csv_path: Path) -> dict[str, str]:
    if not csv_path.exists():
        print(f"[WARN] scraped parts file not found: {csv_path} (scraped catalog disabled)")
        return {}

    df = read_csv_strings(csv_path)
    if df is None or df.empty:
        return {}
    if not {"part_number", "part_description"}.issubset(df.columns):
        print(f"[WARN] {csv_path} must have columns part_number,part_description (scraped catalog disabled)")
        return {}

    mapping = {}
    for raw_part, raw_desc in zip(df["part_number"].tolist(), df["part_description"].tolist()):
        scraped_part = normalize_part_for_validation(raw_part)
        scraped_desc = str(raw_desc).strip()
        if scraped_part and scraped_desc:
            mapping[scraped_part] = scraped_desc

    print(f"[OK] Loaded {len(mapping)} scraped parts w/ descriptions from {csv_path}")
    return mapping


def load_valid_parts(csv_path: Path) -> set[str]:
    if not csv_path.exists():
        print(f"[WARN] valid parts file not found: {csv_path} (validation disabled)")
        return set()

    df = read_csv_strings(csv_path)
    if df is None or df.empty:
        return set()
    if "part_number" not in df.columns:
        print(f"[WARN] {csv_path} missing 'part_number' column (validation disabled)")
        return set()

    parts = set()
    for raw in df["part_number"].tolist():
        p = normalize_part_for_validation(raw)
        if not p:
            continue
        parts.update(part_lookup_candidates(p))

    parts.discard("")
    print(f"[OK] Loaded {len(parts)} valid part variants from {csv_path}")
    return parts

def load_duplicate_rules(rules_dir: Path) -> dict[str, list[str]]:
    """
    Merge:
      - duplicate_parts_expanded.csv   (mined)
      - duplicate_parts_manual.csv     (GUI/manual overrides)

    Expected CSV format:
      part_number,type
      A-RE526570,B
      A-RE526570,LBL
    """
    dup_map: dict[str, set[str]] = {}

    for filename in ["duplicate_parts_expanded.csv", "duplicate_parts_manual.csv"]:
        path = rules_dir / filename
        if not path.exists():
            continue

        df = read_csv_strings(path)
        if df is None or df.empty:
            continue

        required = {"part_number", "type"}
        if not required.issubset(df.columns):
            print(f"[WARN] {path.name} must contain columns: part_number,type")
            continue

        for raw_part, raw_type in zip(df["part_number"].tolist(), df["type"].tolist()):
            part = normalize_part_for_validation(raw_part)
            typ = str(raw_type).strip().upper()

            if not part or not typ:
                continue

            dup_map.setdefault(part, set()).add(typ)

    final_map = {part: sorted(types) for part, types in dup_map.items()}
    print(f"[OK] Loaded duplicate rules for {len(final_map)} parts")
    return final_map

def load_description_overrides(csv_path: Path) -> dict[str, str]:
    if not csv_path.exists():
        print(f"[WARN] description overrides file not found: {csv_path} (description overrides disabled)")
        return {}

    df = read_csv_strings(csv_path)
    if df is None or df.empty:
        return {}

    required = {"part_number", "description_override"}
    if not required.issubset(df.columns):
        print(f"[WARN] {csv_path} must have columns part_number,description_override (description overrides disabled)")
        return {}

    mapping = {}
    for raw_part, raw_desc in zip(df["part_number"].tolist(), df["description_override"].tolist()):
        part = normalize_part_for_validation(raw_part)
        desc = str(raw_desc).strip()
        if part and desc:
            mapping[part] = desc

    print(f"[OK] Loaded {len(mapping)} description overrides from {csv_path}")
    return mapping

def write_unknown_parts_csv(unknown_rows: list[dict], out_path: Path):
    if not unknown_rows:
        if out_path.exists():
            out_path.unlink()
            print(f"[OK] No unknown parts found. Removed stale file: {out_path}")
        else:
            print("[OK] No unknown parts found.")
        return

    # de-dupe by normalized part
    seen = set()
    deduped = []
    for r in unknown_rows:
        key = r.get("part_number_norm", "")
        if key and key not in seen:
            seen.add(key)
            deduped.append(r)

    headers = [
    "part_number_norm",
    "part_number_before_correction",
    "part_number_display",
    "po",
    "source_pdf",
    "raw_line",
]
    with out_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        for r in deduped:
            w.writerow({h: r.get(h, "") for h in headers})

    print(f"[WARN] Unknown parts exported: {out_path} ({len(deduped)} unique)")
    
# NEW HELPER
def write_correction_audit_csv(audit_rows: list[dict], out_path: Path):
    if not audit_rows:
        if out_path.exists():
            out_path.unlink()
            print(f"[OK] No correction audit rows to write. Removed stale file: {out_path}")
        else:
            print("[OK] No correction audit rows to write.")
        return

    headers = [
        "part_number_before_correction",
        "part_number_final",
        "description_final",
        "correction_applied",
        "confidence",
        "confidence_reason",
        "po",
        "source_pdf",
        "raw_line",
    ]

    with out_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        for r in audit_rows:
            w.writerow({h: r.get(h, "") for h in headers})

    print(f"[OK] Correction audit exported: {out_path} ({len(audit_rows)} rows)")

def clean_desc(desc: str) -> str:
    d = (desc or "").strip()

    # Normalize whitespace
    d = re.sub(r"\s{2,}", " ", d).strip()

    # OCR cleanup inside description text
    d = d.replace("$", "S")

    # Strip trailing pack/junk tokens (bounded loop prevents hang)
    for _ in range(3):
        new_d = DESC_TRAILING_PACK_RE.sub("", d).strip()
        new_d = re.sub(r"\s{2,}", " ", new_d).strip()
        if new_d == d:
            break
        d = new_d

    # --- NEW: strip trailing manufacturer numbers like " 123456 LABEL A"
    for _ in range(2):
        new_d = DESC_TRAILING_MFGNUM_RE.sub("", d).strip()
        if new_d == d:
            break
        d = new_d

    # Strip up to 2 trailing mfg-style bleed tokens (must contain digit)
    for _ in range(2):
        new_d = re.sub(
            r"\s+(?=[A-Z0-9-]{4,15}\s*$)(?=[A-Z0-9-]*\d)[A-Z0-9-]{4,15}\s*$",
            "",
            d,
            flags=re.IGNORECASE,
        ).strip()
        if new_d == d:
            break
        d = new_d

    # Strip trailing standalone numeric codes (4–8 digits)
    d = re.sub(r"\s+\d{1,2}\.\d{1,2}\s*$", "", d).strip()
    d = d.rstrip(" ,.;:-")

    return d

def normalize_item_token(tok: str) -> str:
    t = (tok or "").strip()

    # OCR sometimes misreads leading 'C' as '(' (e.g. A-(211017 -> A-C211017)
    if t.startswith("(") and len(t) > 1 and t[1].isalnum():
        t = "C" + t[1:]

    # strip stray punctuation around token early
    t = t.strip(".,;:()[]{}")

    # 1) Explicit leading glyph fixes FIRST (so they don't get caught by generic rules)
    # £77502 -> L77502
    if t.startswith("£"):
        t = "L" + t[1:]
    # $BA... -> SBA...
    if t.startswith("$"):
        t = "S" + t[1:]
    # €211017 -> C211017
    if t.startswith("€"):
        t = "C" + t[1:]

    # 2) Fix internal OCR glyphs (seen in your output: C€S54816)
    # Treat € inside token as S (common OCR swap you’re seeing)
    t = t.replace("€", "S")
    t = t.replace("CSS", "CS")

    # 3) Fix leading '8' misread as 'B' when it clearly starts a part prefix
    # 8P638... -> BP638...
    if t.startswith("8P"):
        t = "BP" + t[2:]

    # 4) Generic fallback: if it starts with non-alnum glyph(s) then digits only -> C + digits
    # (kept, but now it won't steal £/$/€ cases)
    m = re.match(r"^[^A-Za-z0-9]+(\d{4,10})$", t)
    if m:
        t = "C" + m.group(1)

    return t


def extract_items(
    page_text: str,
    valid_parts: set[str],
    corrections: dict[str, str],
    scraped_parts: dict[str, str],
    duplicate_rules: dict[str, list[str]],
    description_overrides: dict[str, str],
    unknown_parts: list,
    correction_audit: list,
    po: str,
    source_pdf: str,
):
    rows = []
    if not page_text:
        return rows

    for line in page_text.splitlines():
        # skip header line
        if "qty" in line.lower() and "line/item" in line.lower():
            continue

        m = ITEM_LINE_RE.match(line)
        if not m:
            continue

        qty = int(m.group("qty"))
        prefix = m.group("prefix").upper()

        item_raw = m.group("item")
        item = normalize_item_token(item_raw)

        desc = clean_desc((m.group("desc") or "").strip())

        part_raw = f"{prefix}-{item}"  # what OCR gave you (normalized token but not corrected)
        original_part_norm = normalize_part_for_validation(part_raw)

        # Apply correction (if any)
        corrected_part_norm = original_part_norm
        if corrections:
            for cand in part_lookup_candidates(original_part_norm):
                if cand in corrections:
                    corrected_part_norm = corrections[cand]
                    break

        part_candidates = part_lookup_candidates(corrected_part_norm)

        scraped_hit = False
        scraped_desc = ""
        if scraped_parts:
            for p in part_candidates:
                if p in scraped_parts:
                    scraped_hit = True
                    scraped_desc = scraped_parts[p]
                    break

        # OCR description → CSV overrides → scraped wins on conflict
        final_desc = desc
        if description_overrides:
            for p in part_candidates:
                if p in description_overrides:
                    final_desc = description_overrides[p]
                    break
        if scraped_hit and scraped_desc:
            final_desc = scraped_desc
        
        #IMPORTANT: use corrected part for Excel output too
        part_for_output = corrected_part_norm
        part_display = f"{part_for_output} ({final_desc})" if final_desc else part_for_output

        correction_applied = corrected_part_norm != original_part_norm

        if valid_parts:
            in_valid_parts = any(p in valid_parts for p in part_candidates)
            is_valid = in_valid_parts or (bool(scraped_parts) and scraped_hit)
        else:
            in_valid_parts = False
            is_valid = True

        if scraped_hit:
            confidence = "high"
            confidence_reason = "scraped_catalog_match"
        elif not valid_parts:
            confidence = "high"
            confidence_reason = "validation_disabled"
        elif in_valid_parts and not correction_applied:
            confidence = "high"
            confidence_reason = "exact_valid_match"
        elif correction_applied and is_valid:
            confidence = "high"
            confidence_reason = "corrected_by_rule"
        else:
            confidence = "low"
            confidence_reason = "not_in_valid_or_scraped_catalog"

        # log unknowns (but still export normal output row)
        if valid_parts and not is_valid:
            unknown_parts.append({
                "part_number_norm": corrected_part_norm,
                "part_number_before_correction": original_part_norm,
                "part_number_display": part_display,
                "po": po or "",
                "source_pdf": source_pdf or "",
                "raw_line": line.strip(),
            })

        # audit every parsed item
        correction_audit.append({
            "part_number_before_correction": original_part_norm,
            "part_number_final": corrected_part_norm,
            "description_final": final_desc,
            "correction_applied": "yes" if correction_applied else "no",
            "confidence": confidence,
            "confidence_reason": confidence_reason,
            "po": po or "",
            "source_pdf": source_pdf or "",
            "raw_line": line.strip(),
        })

        if DEBUG and corrected_part_norm in duplicate_rules:
            print(f"DUPLICATE RULE: {corrected_part_norm} -> {duplicate_rules[corrected_part_norm]}")

        if DEBUG:
            print("ITEM:", qty, part_for_output, "|", final_desc, "|", confidence, confidence_reason)

        output_types = sorted(
            {t for p in part_candidates for t in duplicate_rules.get(p, [])}
        )

        if output_types:
            for output_type in output_types:
                rows.append(
                    {
                        "Amount": qty,
                        "Type": output_type,
                        "Part #": part_display,
                        "P.O. Number": "",
                        "Notes": confidence_reason if confidence != "high" else "",
                        "Boxes/PC": "",
                    }
                )
        else:
            rows.append(
                {
                    "Amount": qty,
                    "Type": "",
                    "Part #": part_display,
                    "P.O. Number": "",
                    "Notes": confidence_reason if confidence != "high" else "",
                    "Boxes/PC": "",
                }
            )

    return rows

def write_output(rows, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = ["Amount", "Type", "Part #", "P.O. Number", "Notes", "Boxes/PC"]
    ws.append(headers)

    for r in rows:
        ws.append([r.get(h, "") for h in headers])

    wb.save(filename)
    print(f"Wrote {len(rows)} rows to {filename}")


def main():
    if len(sys.argv) < 2:
        print("Usage: python parser.py <pdf_path>")
        return

    pdf_path = Path(sys.argv[1])
    if not pdf_path.exists():
        print("File not found:", pdf_path)
        return

    all_rows = []
    
    rules_dir = Path(__file__).resolve().parent / "Rules"  # change to wherever your mined CSVs live
    valid_parts = load_valid_parts(rules_dir / "valid_part_numbers.csv")
    corrections = load_part_corrections(rules_dir / "part_corrections.csv")
    scraped_parts = load_scraped_parts(rules_dir / "holy_bible.csv")
    duplicate_rules = load_duplicate_rules(rules_dir)
    description_overrides = load_description_overrides(rules_dir / "description_overrides.csv")
    unknown_parts = []
    correction_audit = []

    if pdfplumber is None:
        print("[ERROR] pdfplumber is not installed. Run: pip install -r requirements.txt")
        sys.exit(1)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            po = extract_po(text)

            items = extract_items(
                text,
                valid_parts=valid_parts,
                corrections=corrections,
                scraped_parts=scraped_parts,
                duplicate_rules=duplicate_rules,
                description_overrides=description_overrides,
                unknown_parts=unknown_parts,
                correction_audit=correction_audit,
                po=po,
                source_pdf=pdf_path.name,
)
            for r in items:
                r["P.O. Number"] = po
            all_rows.extend(items)

    output_path = pdf_path.parent / f"{pdf_path.stem}_output.xlsx"

    write_output(all_rows, output_path)
    
    unknown_out = pdf_path.with_name(pdf_path.stem + "_unknown_parts.csv")
    write_unknown_parts_csv(unknown_parts, unknown_out)
    audit_out = pdf_path.with_name(pdf_path.stem + "_correction_audit.csv")
    write_correction_audit_csv(correction_audit, audit_out)


if __name__ == "__main__":
    main()