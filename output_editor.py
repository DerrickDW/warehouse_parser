"""Editable Excel output table model and workbook I/O for parser_gui."""

from pathlib import Path
from typing import Optional

from openpyxl import Workbook, load_workbook

DEFAULT_HEADERS = ["Amount", "Type", "Part #", "P.O. Number", "Notes", "Boxes/PC"]
QUICK_TYPES = ["B", "LBL", "BH", "BL", "K1", "K2", "K3", "DRIVELINE", "TS", "TAG"]


def load_output_workbook(xlsx_path: Path) -> tuple[list[str], list[list[str]]]:
    """Load all rows from an output Excel workbook as strings without truncation."""
    wb = load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if not all_rows:
        return list(DEFAULT_HEADERS), []

    raw_headers = all_rows[0]
    headers = [str(c).strip() if c is not None else "" for c in raw_headers]
    if not any(headers):
        headers = list(DEFAULT_HEADERS)

    col_count = len(headers)
    rows: list[list[str]] = []
    for raw_row in all_rows[1:]:
        row_strs = ["" if val is None else str(val) for val in raw_row[:col_count]]
        if len(row_strs) < col_count:
            row_strs.extend([""] * (col_count - len(row_strs)))
        rows.append(row_strs)

    return headers, rows


def save_output_workbook(xlsx_path: Path, headers: list[str], rows: list[list[str]]) -> None:
    """Save headers and rows to an Excel workbook, preserving integer Amount values."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(headers))

    amount_col: Optional[int] = None
    for idx, h in enumerate(headers):
        if str(h).strip().lower() == "amount":
            amount_col = idx
            break

    col_count = len(headers)
    for row in rows:
        out_row: list[object] = []
        for c_idx in range(col_count):
            val = row[c_idx] if c_idx < len(row) else ""
            if c_idx == amount_col and isinstance(val, str) and val.strip().isdigit():
                out_row.append(int(val.strip()))
            else:
                out_row.append(val)
        ws.append(out_row)

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(xlsx_path)


class OutputTableDocument:
    """In-memory table document with snapshot-based undo/redo and dirty tracking."""

    def __init__(self, max_undo: int = 100):
        self.max_undo = max_undo
        self.headers: list[str] = []
        self.rows: list[list[str]] = []
        self.undo_stack: list[list[list[str]]] = []
        self.redo_stack: list[list[list[str]]] = []
        self._saved_snapshot: list[list[str]] = []

    def _snapshot(self) -> list[list[str]]:
        return [list(r) for r in self.rows]

    def _push_undo(self) -> None:
        self.undo_stack.append(self._snapshot())
        if len(self.undo_stack) > self.max_undo:
            del self.undo_stack[: len(self.undo_stack) - self.max_undo]
        self.redo_stack.clear()

    @property
    def is_dirty(self) -> bool:
        return self.rows != self._saved_snapshot

    @property
    def can_undo(self) -> bool:
        return bool(self.undo_stack)

    @property
    def can_redo(self) -> bool:
        return bool(self.redo_stack)

    def load(self, headers: list[str], rows: list[list[str]]) -> None:
        self.headers = list(headers)
        col_count = len(self.headers)
        normalized_rows: list[list[str]] = []
        for r in rows:
            row_copy = [str(v) for v in r[:col_count]]
            if len(row_copy) < col_count:
                row_copy.extend([""] * (col_count - len(row_copy)))
            normalized_rows.append(row_copy)
        self.rows = normalized_rows
        self.undo_stack.clear()
        self.redo_stack.clear()
        self._saved_snapshot = self._snapshot()

    def clear(self) -> None:
        self.headers = []
        self.rows = []
        self.undo_stack.clear()
        self.redo_stack.clear()
        self._saved_snapshot = []

    def mark_saved(self) -> None:
        self._saved_snapshot = self._snapshot()

    def type_column_index(self) -> Optional[int]:
        for idx, h in enumerate(self.headers):
            if str(h).strip().lower() == "type":
                return idx
        return None

    def set_cell(self, row_idx: int, col_idx: int, value: str) -> bool:
        if row_idx < 0 or row_idx >= len(self.rows):
            return False
        if col_idx < 0 or col_idx >= len(self.headers):
            return False
        new_val = "" if value is None else str(value)
        if self.rows[row_idx][col_idx] == new_val:
            return False
        self._push_undo()
        self.rows[row_idx][col_idx] = new_val
        return True

    def duplicate_rows(self, selected_rows: list[int]) -> list[int]:
        valid = sorted({r for r in selected_rows if 0 <= r < len(self.rows)})
        if not valid:
            return []
        self._push_undo()
        new_indices: list[int] = []
        offset = 0
        for orig_idx in valid:
            insert_at = orig_idx + offset + 1
            self.rows.insert(insert_at, list(self.rows[orig_idx + offset]))
            new_indices.append(insert_at)
            offset += 1
        return new_indices

    def delete_rows(self, selected_rows: list[int]) -> Optional[int]:
        valid = sorted({r for r in selected_rows if 0 <= r < len(self.rows)})
        if not valid:
            return None
        self._push_undo()
        to_delete = set(valid)
        self.rows = [r for idx, r in enumerate(self.rows) if idx not in to_delete]
        if not self.rows:
            return None
        return min(valid[0], len(self.rows) - 1)

    def set_type_for_rows(self, selected_rows: list[int], new_type: str) -> int:
        type_col = self.type_column_index()
        if type_col is None:
            raise ValueError("Output table has no 'Type' column.")
        valid = sorted({r for r in selected_rows if 0 <= r < len(self.rows)})
        if not valid:
            return 0
        val = str(new_type or "").strip().upper()
        to_change = [r for r in valid if self.rows[r][type_col] != val]
        if not to_change:
            return 0
        self._push_undo()
        for r in to_change:
            self.rows[r][type_col] = val
        return len(to_change)

    def undo(self) -> bool:
        if not self.undo_stack:
            return False
        self.redo_stack.append(self._snapshot())
        self.rows = self.undo_stack.pop()
        return True

    def redo(self) -> bool:
        if not self.redo_stack:
            return False
        self.undo_stack.append(self._snapshot())
        self.rows = self.redo_stack.pop()
        return True
