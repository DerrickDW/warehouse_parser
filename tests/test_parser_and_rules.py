import json
import subprocess
import sys
import tempfile
import types
import unittest
from pathlib import Path

import pandas as pd

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))


def _ensure_stub_modules():
    """Install lightweight stubs only when optional GUI/PDF deps are absent."""
    try:
        import PySide6  # noqa: F401
    except ImportError:
        pyside = types.ModuleType("PySide6")
        qtcore = types.ModuleType("PySide6.QtCore")
        qtgui = types.ModuleType("PySide6.QtGui")
        qtwidgets = types.ModuleType("PySide6.QtWidgets")

        class _Qt:
            AlignCenter = 0
            WidgetWithChildrenShortcut = 0
            WindowShortcut = 0

        class _QProcess:
            NotRunning = 0
            NormalExit = 0
            CrashExit = 1
            FailedToStart = 0

        qtcore.Qt = _Qt
        qtcore.QProcess = _QProcess

        class _QKeySequence:
            def __init__(self, seq):
                self.seq = seq

        class _QShortcut:
            def __init__(self, seq, parent):
                self.seq = seq
                self.parent = parent
                self.activated = types.SimpleNamespace(connect=lambda _fn: None)

            def setContext(self, ctx):
                pass

        qtgui.QKeySequence = _QKeySequence
        qtgui.QShortcut = _QShortcut

        class _DummyWidget:
            ExtendedSelection = 0

        for name in [
            "QAbstractItemView",
            "QApplication",
            "QHBoxLayout",
            "QLabel",
            "QLineEdit",
            "QMainWindow",
            "QMessageBox",
            "QPushButton",
            "QSplitter",
            "QTableWidget",
            "QTableWidgetItem",
            "QVBoxLayout",
            "QWidget",
            "QFileDialog",
            "QListWidget",
            "QListWidgetItem",
            "QTextEdit",
            "QFormLayout",
            "QGroupBox",
            "QComboBox",
        ]:
            setattr(qtwidgets, name, _DummyWidget)

        sys.modules["PySide6"] = pyside
        sys.modules["PySide6.QtCore"] = qtcore
        sys.modules["PySide6.QtGui"] = qtgui
        sys.modules["PySide6.QtWidgets"] = qtwidgets


_ensure_stub_modules()

import output_editor  # noqa: E402
import parser  # noqa: E402
import parser_gui  # noqa: E402
import rules_io  # noqa: E402
from tools import converter, expand_duplicate_parts, mine_part_rules  # noqa: E402


class TestParserLoadersAndOutputs(unittest.TestCase):
    def test_loaders_handle_bom_leading_zeros_blanks_and_empty_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            rules = Path(tmp)

            # valid_part_numbers.csv with UTF-8 BOM, capitalized header, blank row, leading zeros
            valid_csv = rules / "valid_part_numbers.csv"
            valid_csv.write_text(
                "Part Number\n004512\n\n  a-r12345  \n",
                encoding="utf-8-sig",
            )
            valid = parser.load_valid_parts(valid_csv)
            self.assertIn("004512", valid)
            self.assertIn("A-004512", valid)
            self.assertIn("A-R12345", valid)
            self.assertIn("R12345", valid)
            self.assertNotIn("NAN", valid)
            self.assertNotIn("A-NAN", valid)

            # part_corrections.csv with BOM, blank row, and self-correction
            corr_csv = rules / "part_corrections.csv"
            corr_csv.write_text(
                "Bad Part,Good Part\n001234,009999\nA-SAME,A-SAME\n,\nA-ONLY,\n",
                encoding="utf-8-sig",
            )
            corrs = parser.load_part_corrections(corr_csv)
            self.assertEqual(corrs, {"001234": "009999"})

            # holy_bible.csv with BOM and blank description
            scraped_csv = rules / "holy_bible.csv"
            scraped_csv.write_text(
                "Part Number,Part Description\n004512,PIN WITH ZEROS\nA-BLANK,\n,\n",
                encoding="utf-8-sig",
            )
            scraped = parser.load_scraped_parts(scraped_csv)
            self.assertEqual(scraped, {"004512": "PIN WITH ZEROS"})

            # duplicate_parts_expanded.csv & manual with BOM and blank cells
            (rules / "duplicate_parts_expanded.csv").write_text(
                "Part Number,Type\nA-R12345,b\nA-R12345,\n,\n",
                encoding="utf-8-sig",
            )
            (rules / "duplicate_parts_manual.csv").write_text(
                "part_number,type\nr12345,lbl\n",
                encoding="utf-8-sig",
            )
            dups = parser.load_duplicate_rules(rules)
            self.assertEqual(dups, {"A-R12345": ["B"], "R12345": ["LBL"]})

            # description_overrides.csv with BOM and blank desc
            desc_csv = rules / "description_overrides.csv"
            desc_csv.write_text(
                "Part Number,Description Override\nA-DESC1,MANUAL DESC\nA-EMPTY,\n",
                encoding="utf-8-sig",
            )
            descs = parser.load_description_overrides(desc_csv)
            self.assertEqual(descs, {"A-DESC1": "MANUAL DESC"})

            # 0-byte CSV should not raise
            empty_csv = rules / "empty.csv"
            empty_csv.write_text("", encoding="utf-8")
            self.assertEqual(parser.load_valid_parts(empty_csv), set())
            self.assertEqual(parser.load_part_corrections(empty_csv), {})
            self.assertEqual(parser.load_scraped_parts(empty_csv), {})
            self.assertEqual(parser.load_description_overrides(empty_csv), {})

    def test_extract_items_prefix_matching_priority_and_validation_disabled(self):
        # 1) A-/bare matching works for corrections, desc overrides, duplicate rules
        # 2) holy_bible (scraped_parts) wins over description_overrides on conflict
        # 3) description_overrides wins over OCR text when not in scraped_parts
        text = "\n".join([
            "2 A-11111 OCR ONE",
            "3 A-22222 OCR TWO",
            "4 A-33333 OCR THREE",
        ])
        unknowns = []
        audit = []
        rows = parser.extract_items(
            text,
            valid_parts={"A-11111", "11111", "A-22222", "22222", "A-33333", "33333"},
            corrections={"11111": "A-11111"},  # bare key matches A-11111 (no-op self corr ignored if same)
            scraped_parts={"22222": "CATALOG DESC"},
            duplicate_rules={"11111": ["B"], "A-11111": ["LBL"]},
            description_overrides={"22222": "MANUAL DESC", "33333": "MANUAL ONLY"},
            unknown_parts=unknowns,
            correction_audit=audit,
            po="999",
            source_pdf="sample.pdf",
        )
        self.assertEqual(unknowns, [])
        # A-11111 duplicated with merged B and LBL
        r1 = [r for r in rows if r["Part #"].startswith("A-11111")]
        self.assertEqual([r["Type"] for r in r1], ["B", "LBL"])
        # holy_bible wins over description_overrides
        r2 = [r for r in rows if r["Part #"].startswith("A-22222")]
        self.assertEqual(r2[0]["Part #"], "A-22222 (CATALOG DESC)")
        # description_overrides wins over OCR text when not in scraped_parts
        r3 = [r for r in rows if r["Part #"].startswith("A-33333")]
        self.assertEqual(r3[0]["Part #"], "A-33333 (MANUAL ONLY)")

        # Correction with bare key maps to new part
        audit_corr = []
        parser.extract_items(
            "1 A-BAD123 ITEM DESC",
            valid_parts={"A-GOOD999", "GOOD999"},
            corrections={"BAD123": "A-GOOD999"},
            scraped_parts={},
            duplicate_rules={},
            description_overrides={},
            unknown_parts=[],
            correction_audit=audit_corr,
            po="100",
            source_pdf="s.pdf",
        )
        self.assertEqual(audit_corr[0]["part_number_final"], "A-GOOD999")
        self.assertEqual(audit_corr[0]["correction_applied"], "yes")
        self.assertEqual(audit_corr[0]["confidence_reason"], "corrected_by_rule")

        # Empty valid_parts -> validation_disabled (not exact_valid_match)
        audit_noval = []
        parser.extract_items(
            "1 A-55555 SOME PART",
            valid_parts=set(),
            corrections={},
            scraped_parts={},
            duplicate_rules={},
            description_overrides={},
            unknown_parts=[],
            correction_audit=audit_noval,
            po="100",
            source_pdf="s.pdf",
        )
        self.assertEqual(audit_noval[0]["confidence"], "high")
        self.assertEqual(audit_noval[0]["confidence_reason"], "validation_disabled")

    def test_stale_unknown_and_audit_csvs_are_removed_when_empty(self):
        with tempfile.TemporaryDirectory() as tmp:
            unknown_path = Path(tmp) / "doc_unknown_parts.csv"
            audit_path = Path(tmp) / "doc_correction_audit.csv"

            parser.write_unknown_parts_csv(
                [{
                    "part_number_norm": "A-123",
                    "part_number_before_correction": "A-123",
                    "part_number_display": "A-123",
                    "po": "1",
                    "source_pdf": "doc.pdf",
                    "raw_line": "1 A-123",
                }],
                unknown_path,
            )
            parser.write_correction_audit_csv(
                [{
                    "part_number_before_correction": "A-123",
                    "part_number_final": "A-123",
                    "description_final": "",
                    "correction_applied": "no",
                    "confidence": "low",
                    "confidence_reason": "not_in_valid_or_scraped_catalog",
                    "po": "1",
                    "source_pdf": "doc.pdf",
                    "raw_line": "1 A-123",
                }],
                audit_path,
            )
            self.assertTrue(unknown_path.exists())
            self.assertTrue(audit_path.exists())

            parser.write_unknown_parts_csv([], unknown_path)
            parser.write_correction_audit_csv([], audit_path)
            self.assertFalse(unknown_path.exists())
            self.assertFalse(audit_path.exists())

    def test_r_prefix_extraction_and_lookup_candidates(self):
        self.assertEqual(rules_io.part_lookup_candidates("R-12345"), ["R-12345", "12345"])
        self.assertEqual(rules_io.part_lookup_candidates("A-12345"), ["A-12345", "12345"])
        self.assertEqual(rules_io.part_lookup_candidates("12345"), ["12345", "A-12345", "R-12345"])

        with tempfile.TemporaryDirectory() as tmp:
            valid_csv = Path(tmp) / "valid_part_numbers.csv"
            valid_csv.write_text("part_number\nR-12345\n", encoding="utf-8-sig")
            valid = parser.load_valid_parts(valid_csv)
            self.assertIn("R-12345", valid)
            self.assertIn("12345", valid)
            self.assertNotIn("A-R-12345", valid)

            audit = []
            unknowns = []
            rows = parser.extract_items(
                "5 R-12345 REMAN PUMP\n2 R-99999 TEST PART",
                valid_parts=valid,
                corrections={},
                scraped_parts={},
                duplicate_rules={"12345": ["TAG"]},
                description_overrides={"12345": "REMAN PUMP OVERRIDE"},
                unknown_parts=unknowns,
                correction_audit=audit,
                po="555",
                source_pdf="r_doc.pdf",
            )
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[0]["Type"], "TAG")
            self.assertEqual(rows[0]["Part #"], "R-12345 (REMAN PUMP OVERRIDE)")
            self.assertEqual(audit[0]["confidence"], "high")
            self.assertEqual(audit[0]["confidence_reason"], "exact_valid_match")
            self.assertEqual(rows[1]["Part #"], "R-99999 (TEST PART)")
            self.assertEqual(len(unknowns), 1)
            self.assertEqual(unknowns[0]["part_number_norm"], "R-99999")

    def test_leading_paren_ocr_fix_to_c(self):
        self.assertEqual(parser.normalize_item_token("(211017"), "C211017")
        self.assertEqual(parser.normalize_item_token("(S54816"), "CS54816")
        self.assertEqual(parser.normalize_item_token("(211017)"), "C211017")
        self.assertEqual(parser.normalize_item_token("()"), "")

        audit = []
        rows = parser.extract_items(
            "2 A-(211017 VALVE",
            valid_parts={"A-C211017", "C211017"},
            corrections={},
            scraped_parts={},
            duplicate_rules={},
            description_overrides={},
            unknown_parts=[],
            correction_audit=audit,
            po="777",
            source_pdf="paren.pdf",
        )
        self.assertEqual(len(rows), 1)
        self.assertEqual(audit[0]["part_number_final"], "A-C211017")
        self.assertEqual(audit[0]["confidence_reason"], "exact_valid_match")

    def test_count_csv_rows_fast_counter(self):
        with tempfile.TemporaryDirectory() as tmp:
            missing = Path(tmp) / "missing.csv"
            empty = Path(tmp) / "empty.csv"
            header_only = Path(tmp) / "header_only.csv"
            populated = Path(tmp) / "populated.csv"

            empty.write_text("", encoding="utf-8")
            header_only.write_text("part_number\n", encoding="utf-8-sig")
            populated.write_text("part_number\nA-1\nA-2\nA-3\n", encoding="utf-8-sig")

            self.assertIsNone(rules_io.count_csv_rows(missing))
            self.assertEqual(rules_io.count_csv_rows(empty), 0)
            self.assertEqual(rules_io.count_csv_rows(header_only), 0)
            self.assertEqual(rules_io.count_csv_rows(populated), 3)


class TestGuiRulePersistence(unittest.TestCase):
    def test_valid_parts_bom_leading_zeros_mixed_sort_and_dedupe(self):
        with tempfile.TemporaryDirectory() as tmp:
            rules = Path(tmp)
            path = rules / "valid_part_numbers.csv"
            path.write_text("Part Number\n004512\n99\nA-Z100\n", encoding="utf-8-sig")

            added, norm = parser_gui.add_valid_part_rule(rules, " 004512 (dup) ")
            self.assertFalse(added)
            self.assertEqual(norm, "004512")

            added, norm = parser_gui.add_valid_part_rule(rules, " a-b001 ")
            self.assertTrue(added)
            self.assertEqual(norm, "A-B001")

            df = pd.read_csv(path, dtype=str, keep_default_na=False)
            self.assertEqual(df["part_number"].tolist(), ["004512", "99", "A-B001", "A-Z100"])

    def test_correction_rules_add_update_and_reject_self_correction(self):
        with tempfile.TemporaryDirectory() as tmp:
            rules = Path(tmp)
            with self.assertRaises(ValueError):
                parser_gui.upsert_correction_rule(rules, "A-12345", "a-12345")

            action, bad, good = parser_gui.upsert_correction_rule(rules, "a-bad1", "a-good1")
            self.assertEqual((action, bad, good), ("added", "A-BAD1", "A-GOOD1"))

            action, bad, good = parser_gui.upsert_correction_rule(rules, "A-BAD1", "A-GOOD2")
            self.assertEqual((action, bad, good), ("updated", "A-BAD1", "A-GOOD2"))

            df = pd.read_csv(rules / "part_corrections.csv", dtype=str, keep_default_na=False)
            self.assertEqual(len(df), 1)
            self.assertEqual(df.loc[0, "good_part"], "A-GOOD2")

    def test_duplicate_and_description_override_crud(self):
        with tempfile.TemporaryDirectory() as tmp:
            rules = Path(tmp)

            added, p, t = parser_gui.add_manual_duplicate_rule(rules, "a-100", "lbl")
            self.assertTrue(added)
            self.assertEqual((p, t), ("A-100", "LBL"))
            added2, _, _ = parser_gui.add_manual_duplicate_rule(rules, "A-100", "LBL")
            self.assertFalse(added2)

            removed, _ = parser_gui.remove_manual_duplicate_rules(rules, "a-100")
            self.assertEqual(removed, 1)

            action, part = parser_gui.upsert_description_override(rules, "a-200", "GASKET")
            self.assertEqual((action, part), ("added", "A-200"))
            action, part = parser_gui.upsert_description_override(rules, "A-200", "GASKET NEW")
            self.assertEqual((action, part), ("updated", "A-200"))
            removed, _ = parser_gui.remove_description_override(rules, "a-200")
            self.assertEqual(removed, 1)

    def test_load_correction_audit_summary_does_not_touch_unknown_list(self):
        class _LabelStub:
            def __init__(self):
                self.value = None

            def setText(self, val):
                self.value = val

        class _UnknownListStub:
            def __init__(self):
                self.items = []

            def addItem(self, item):
                self.items.append(item)

        with tempfile.TemporaryDirectory() as tmp:
            audit_csv = Path(tmp) / "doc_correction_audit.csv"
            audit_csv.write_text(
                "confidence\nhigh\nhigh\nlow\n",
                encoding="utf-8-sig",
            )
            unknown_csv = Path(tmp) / "doc_unknown_parts.csv"
            unknown_csv.write_text(
                "part_number_norm,part_number_display\nA-999,A-999\n",
                encoding="utf-8-sig",
            )

            win = types.SimpleNamespace(
                current_audit_csv=audit_csv,
                current_unknown_csv=unknown_csv,
                current_audit_df=pd.DataFrame(),
                status_conf_high=_LabelStub(),
                status_conf_low=_LabelStub(),
                unknown_list=_UnknownListStub(),
                logs=[],
            )
            win.log = win.logs.append

            parser_gui.MainWindow.load_correction_audit_summary(win)

            self.assertEqual(win.status_conf_high.value, "2")
            self.assertEqual(win.status_conf_low.value, "1")
            self.assertEqual(win.unknown_list.items, [])
            self.assertEqual(win.logs, [])

    def test_mark_unknown_resolved_badges_without_double_prefix(self):
        class _LabelStub:
            def __init__(self):
                self.value = None

            def setText(self, val):
                self.value = val

        class _ItemStub:
            def __init__(self, text):
                self.text = text

            def setText(self, val):
                self.text = val

        class _UnknownListStub:
            def __init__(self, items):
                self._items = items

            def item(self, idx):
                return self._items[idx]

        item0 = _ItemStub("A-111 (FIRST)")
        item1 = _ItemStub("A-222 (SECOND)")

        win = types.SimpleNamespace(
            current_unknown_df=pd.DataFrame([
                {"part_number_norm": "A-111", "part_number_display": "A-111 (FIRST)"},
                {"part_number_norm": "A-222", "part_number_display": "A-222 (SECOND)"},
            ]),
            resolved_unknown_indices=set(),
            unknown_list=_UnknownListStub([item0, item1]),
            status_unknowns=_LabelStub(),
        )

        parser_gui.MainWindow._mark_unknown_resolved(win, 0, "Added to Valid")
        self.assertEqual(item0.text, "✓ [Added to Valid] A-111 (FIRST)")
        self.assertEqual(win.status_unknowns.value, "2 (1 saved — re-run to refresh)")

        # Repeated mark replaces badge cleanly instead of stacking prefixes
        parser_gui.MainWindow._mark_unknown_resolved(win, 0, "Corrected -> A-999")
        self.assertEqual(item0.text, "✓ [Corrected -> A-999] A-111 (FIRST)")
        self.assertEqual(win.status_unknowns.value, "2 (1 saved — re-run to refresh)")

    def test_load_output_preview_loads_all_rows_without_truncation(self):
        class _LabelStub:
            def __init__(self):
                self.value = None

            def setText(self, val):
                self.value = val

        class _TableStub:
            def __init__(self):
                self.rows = 0
                self.cols = 0

            def blockSignals(self, _flag):
                pass

            def clear(self):
                pass

            def setColumnCount(self, n):
                self.cols = n

            def setHorizontalHeaderLabels(self, labels):
                pass

            def setRowCount(self, n):
                self.rows = n

            def setItem(self, r, c, item):
                pass

            def resizeColumnsToContents(self):
                pass

        with tempfile.TemporaryDirectory() as tmp:
            big_xlsx = Path(tmp) / "big.xlsx"
            small_xlsx = Path(tmp) / "small.xlsx"
            pd.DataFrame({"Amount": range(505)}).to_excel(big_xlsx, index=False)
            pd.DataFrame({"Amount": range(10)}).to_excel(small_xlsx, index=False)

            win = types.SimpleNamespace(
                output_table=_TableStub(),
                status_rows=_LabelStub(),
                preview_header_label=_LabelStub(),
                output_doc=output_editor.OutputTableDocument(),
                _updating_table=False,
                _update_output_action_states=lambda: None,
                logs=[],
            )
            win.log = win.logs.append
            win._render_output_table = (
                lambda select_rows=None, focus_col=None: parser_gui.MainWindow._render_output_table(
                    win, select_rows=select_rows, focus_col=focus_col
                )
            )

            win.current_output_xlsx = big_xlsx
            parser_gui.MainWindow.load_output_preview(win)
            self.assertEqual(win.status_rows.value, "505")
            self.assertEqual(win.output_table.rows, 505)
            self.assertEqual(len(win.output_doc.rows), 505)
            self.assertFalse(win.output_doc.is_dirty)

            win.current_output_xlsx = small_xlsx
            parser_gui.MainWindow.load_output_preview(win)
            self.assertEqual(win.status_rows.value, "10")
            self.assertEqual(win.output_table.rows, 10)
            self.assertEqual(len(win.output_doc.rows), 10)

    def test_gui_duplicate_set_type_and_save_output_flow(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "sample_output.xlsx"
            headers = ["Amount", "Type", "Part #", "P.O. Number", "Notes", "Boxes/PC"]
            rows = [
                ["2", "", "A-100 (BOLT)", "613938", "", ""],
                ["5", "B", "A-200 (WASHER)", "", "", ""],
            ]
            output_editor.save_output_workbook(out_xlsx, headers, rows)

            doc = output_editor.OutputTableDocument()
            loaded_h, loaded_r = output_editor.load_output_workbook(out_xlsx)
            doc.load(loaded_h, loaded_r)

            selected_holder = {"rows": [0], "col": 1}
            renders = []
            logs = []
            status_msgs = []
            action_updates = []

            table_stub = types.SimpleNamespace(
                currentColumn=lambda: selected_holder["col"],
                setFocus=lambda: None,
                hasFocus=lambda: False,
                clearFocus=lambda: None,
            )

            win = types.SimpleNamespace(
                current_output_xlsx=out_xlsx,
                output_doc=doc,
                output_table=table_stub,
                _selected_output_rows=lambda: list(selected_holder["rows"]),
                _render_output_table=lambda select_rows=None, focus_col=None: (
                    renders.append((select_rows, focus_col)),
                    selected_holder.__setitem__("rows", select_rows or []),
                ),
                _update_output_action_states=lambda: action_updates.append(doc.is_dirty),
                _show_status_message=lambda text, timeout_ms=5000: status_msgs.append(text),
                log=logs.append,
            )

            parser_gui.MainWindow.duplicate_selected_rows(win)
            self.assertEqual(len(doc.rows), 3)
            self.assertEqual(selected_holder["rows"], [1])
            self.assertTrue(doc.is_dirty)

            parser_gui.MainWindow.apply_type_to_selected_rows(win, "LBL")
            self.assertEqual(doc.rows[1][1], "LBL")
            self.assertEqual(doc.rows[0][1], "")

            # Save writes updated Excel file and clears dirty state
            parser_gui.MainWindow.save_output_changes(win)
            self.assertFalse(doc.is_dirty)

            reloaded_h, reloaded_r = output_editor.load_output_workbook(out_xlsx)
            self.assertEqual(reloaded_h, headers)
            self.assertEqual(len(reloaded_r), 3)
            self.assertEqual(reloaded_r[1][1], "LBL")
            self.assertEqual(reloaded_r[1][2], "A-100 (BOLT)")

    def test_on_parser_finished_toggles_state_and_reloads_only_on_success(self):
        class _ProcStub:
            def readAllStandardOutput(self):
                return b"stdout line"

            def readAllStandardError(self):
                return b""

        orig_critical = parser_gui.QMessageBox.critical
        critical_calls = []
        parser_gui.QMessageBox.critical = staticmethod(lambda *args: critical_calls.append(args))
        try:
            running_states = []
            reloads = []
            status_msgs = []
            logs = []

            win = types.SimpleNamespace(
                parser_process=_ProcStub(),
                _set_running_state=running_states.append,
                reload_outputs=lambda force=False: reloads.append(force),
                _show_status_message=lambda text, timeout_ms=5000: status_msgs.append(text),
                log=logs.append,
            )
            win._on_parser_stdout = lambda: parser_gui.MainWindow._on_parser_stdout(win)
            win._on_parser_stderr = lambda: parser_gui.MainWindow._on_parser_stderr(win)

            # Success case
            parser_gui.MainWindow._on_parser_finished(win, 0, parser_gui.QProcess.NormalExit)
            self.assertEqual(running_states, [False])
            self.assertIsNone(win.parser_process)
            self.assertEqual(len(reloads), 1)
            self.assertEqual(critical_calls, [])
            self.assertIn("stdout line", logs)

            # Error case
            win.parser_process = _ProcStub()
            parser_gui.MainWindow._on_parser_finished(win, 2, parser_gui.QProcess.NormalExit)
            self.assertEqual(running_states, [False, False])
            self.assertIsNone(win.parser_process)
            self.assertEqual(len(reloads), 1)
            self.assertEqual(len(critical_calls), 1)
        finally:
            parser_gui.QMessageBox.critical = orig_critical


class TestOutputEditor(unittest.TestCase):
    def test_workbook_roundtrip_preserves_all_rows_types_and_closes_handle(self):
        from openpyxl import load_workbook

        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "roundtrip_output.xlsx"
            headers = list(output_editor.DEFAULT_HEADERS)
            rows = [
                [str(i), "LBL" if i % 2 == 0 else "", f"A-{i:05d} (PART {i})", f"00613{i}", "", ""]
                for i in range(1, 510)
            ]
            output_editor.save_output_workbook(xlsx, headers, rows)

            # Verify Amount is written as integer and P.O. Number stays a string with leading zeros
            wb = load_workbook(xlsx, data_only=True)
            try:
                ws = wb.active
                self.assertEqual(ws.cell(row=2, column=1).value, 1)
                self.assertIsInstance(ws.cell(row=2, column=1).value, int)
                self.assertEqual(ws.cell(row=2, column=4).value, "006131")
                self.assertIsInstance(ws.cell(row=2, column=4).value, str)
            finally:
                wb.close()

            loaded_headers, loaded_rows = output_editor.load_output_workbook(xlsx)
            self.assertEqual(loaded_headers, headers)
            self.assertEqual(len(loaded_rows), 509)
            self.assertEqual(loaded_rows[0], ["1", "", "A-00001 (PART 1)", "006131", "", ""])
            self.assertEqual(loaded_rows[-1][0], "509")

    def test_document_edit_duplicate_delete_type_undo_redo_and_cap(self):
        doc = output_editor.OutputTableDocument(max_undo=3)
        headers = list(output_editor.DEFAULT_HEADERS)
        doc.load(headers, [
            ["1", "", "A-100", "111", "", ""],
            ["2", "B", "A-200", "111", "", ""],
            ["3", "", "A-300", "111", "", ""],
            ["4", "", "A-400", "111", "", ""],
        ])
        self.assertFalse(doc.is_dirty)
        self.assertFalse(doc.can_undo)

        # Cell edit + undo back to clean + redo
        self.assertFalse(doc.set_cell(0, 3, "111"))  # unchanged
        self.assertFalse(doc.is_dirty)
        self.assertTrue(doc.set_cell(0, 3, "999"))
        self.assertTrue(doc.is_dirty)
        self.assertTrue(doc.undo())
        self.assertFalse(doc.is_dirty)
        self.assertEqual(doc.rows[0][3], "111")
        self.assertTrue(doc.redo())
        self.assertTrue(doc.is_dirty)
        self.assertEqual(doc.rows[0][3], "999")
        doc.undo()

        # Duplicate single row 3 times sequentially (Ctrl+= x3 workflow)
        sel = [0]
        for _ in range(3):
            sel = doc.duplicate_rows(sel)
        self.assertEqual(len(doc.rows), 7)
        self.assertEqual(sel, [3])
        self.assertEqual([r[2] for r in doc.rows[:4]], ["A-100", "A-100", "A-100", "A-100"])

        # Undo cap enforced at max_undo=3
        self.assertEqual(len(doc.undo_stack), 3)
        doc.undo()
        doc.undo()
        doc.undo()
        self.assertFalse(doc.can_undo)
        self.assertEqual(len(doc.rows), 4)

        # Multi-row duplicate inserts copy right after each selected row
        new_indices = doc.duplicate_rows([1, 3, 99])
        self.assertEqual(new_indices, [2, 5])
        self.assertEqual(
            [r[2] for r in doc.rows],
            ["A-100", "A-200", "A-200", "A-300", "A-400", "A-400"],
        )
        doc.undo()
        self.assertEqual(len(doc.rows), 4)

        # Delete multi-row and undo
        next_row = doc.delete_rows([1, 2])
        self.assertEqual(next_row, 1)
        self.assertEqual([r[2] for r in doc.rows], ["A-100", "A-400"])
        doc.undo()
        self.assertEqual(len(doc.rows), 4)

        # Set Type across multiple rows + Clear + no-op does not push undo
        self.assertEqual(doc.set_type_for_rows([0, 2, 3], "driveline"), 3)
        self.assertEqual([r[1] for r in doc.rows], ["DRIVELINE", "B", "DRIVELINE", "DRIVELINE"])
        undo_depth = len(doc.undo_stack)
        self.assertEqual(doc.set_type_for_rows([0, 2], "DRIVELINE"), 0)
        self.assertEqual(len(doc.undo_stack), undo_depth)

        # Clear type
        self.assertEqual(doc.set_type_for_rows([0], ""), 1)
        self.assertEqual(doc.rows[0][1], "")

        # mark_saved clears dirty flag; further edit dirties; undo returns clean
        doc.mark_saved()
        self.assertFalse(doc.is_dirty)
        doc.set_type_for_rows([0], "BH")
        self.assertTrue(doc.is_dirty)
        doc.undo()
        self.assertFalse(doc.is_dirty)

        # Missing Type column raises ValueError
        no_type_doc = output_editor.OutputTableDocument()
        no_type_doc.load(["Amount", "Part #"], [["1", "A-1"]])
        with self.assertRaises(ValueError):
            no_type_doc.set_type_for_rows([0], "LBL")


class TestToolsScripts(unittest.TestCase):
    def test_converter_skips_blank_lines_and_cli_help_works(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_path = Path(tmp) / "in.jsonl"
            out_path = Path(tmp) / "sub" / "out.csv"
            lines = [
                "",
                "   ",
                json.dumps({"Part Number": "a-123 (foo)", "Part Description": "WIDGET"}),
                json.dumps({"Part Number": "A-123", "Part Description": "SECOND"}),
                "",
            ]
            in_path.write_text("\n".join(lines), encoding="utf-8")

            count = converter.jsonl_to_csv(in_path, out_path)
            self.assertEqual(count, 1)
            df = pd.read_csv(out_path, dtype=str, keep_default_na=False)
            self.assertEqual(df.loc[0, "Part Number"], "A-123")
            self.assertEqual(df.loc[0, "Part Description"], "WIDGET")

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "tools" / "converter.py"), "--help"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr)

    def test_expand_duplicate_parts_empty_blank_and_dedupe(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_empty = Path(tmp) / "dup_empty.csv"
            out_empty = Path(tmp) / "out_empty.csv"
            in_empty.write_text("part_number,types\n", encoding="utf-8-sig")
            self.assertEqual(expand_duplicate_parts.expand_duplicate_parts(in_empty, out_empty), 0)

            in_csv = Path(tmp) / "dup.csv"
            out_csv = Path(tmp) / "out.csv"
            in_csv.write_text(
                "Part Number,Types\nA-100,b+lbl+B\nA-200,\n,\n",
                encoding="utf-8-sig",
            )
            self.assertEqual(expand_duplicate_parts.expand_duplicate_parts(in_csv, out_csv), 2)
            df = pd.read_csv(out_csv, dtype=str, keep_default_na=False)
            self.assertEqual(df.to_dict("records"), [
                {"part_number": "A-100", "type": "B"},
                {"part_number": "A-100", "type": "LBL"},
            ])

    def test_mine_part_rules_empty_append_and_and_threshold(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_dir = Path(tmp) / "excels"
            out_dir = Path(tmp) / "rules"
            in_dir.mkdir()
            out_dir.mkdir()

            # Pre-seed rules with BOM, blank rows, and lowercase
            (out_dir / "valid_part_numbers.csv").write_text(
                "Part Number\n  a-001  \n\n",
                encoding="utf-8-sig",
            )
            (out_dir / "part_number_frequency.csv").write_text(
                "Part Number,Count\n  a-001  ,2\n\n,0\n",
                encoding="utf-8-sig",
            )
            (out_dir / "part_type_frequency.csv").write_text(
                "Part Number,Type,Count,Pct\n  a-001  ,label,2,1.0\n\n,,0,0\n",
                encoding="utf-8-sig",
            )
            (out_dir / "duplicate_parts.csv").write_text(
                "Part Number,Types\n  a-001  ,label+b\n\n,\n",
                encoding="utf-8-sig",
            )

            # Empty input dir with append_mode must not crash or emit NAN
            mine_part_rules.mine_rules(
                input_dir=in_dir,
                out_dir=out_dir,
                recursive=False,
                min_part_len=4,
                min_dupe_docs=3,
                min_dupe_rate=0.30,
                require_type_for_dupes=False,
                write_mapping_report=False,
                append_mode=True,
            )
            valid_df = pd.read_csv(out_dir / "valid_part_numbers.csv", dtype=str, keep_default_na=False)
            self.assertEqual(valid_df["part_number"].tolist(), ["A-001"])

            freq_df = pd.read_csv(out_dir / "part_number_frequency.csv", dtype=str, keep_default_na=False)
            self.assertEqual(freq_df["part_number"].tolist(), ["A-001"])

            # Single workbook with 2 types for A-SINGLE should NOT bypass min_dupe_docs=3
            xlsx_dir = Path(tmp) / "one_doc"
            xlsx_out = Path(tmp) / "one_out"
            xlsx_dir.mkdir()
            pd.DataFrame([
                {"Part #": "A-SINGLE", "Type": "B"},
                {"Part #": "A-SINGLE", "Type": "LBL"},
            ]).to_excel(xlsx_dir / "single.xlsx", index=False)

            mine_part_rules.mine_rules(
                input_dir=xlsx_dir,
                out_dir=xlsx_out,
                recursive=False,
                min_part_len=4,
                min_dupe_docs=3,
                min_dupe_rate=0.30,
                require_type_for_dupes=False,
                write_mapping_report=False,
                append_mode=False,
            )
            dupe_df = pd.read_csv(xlsx_out / "duplicate_parts.csv", dtype=str, keep_default_na=False)
            self.assertTrue(dupe_df.empty)


if __name__ == "__main__":
    unittest.main()
