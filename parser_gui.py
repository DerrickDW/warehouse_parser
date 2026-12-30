import sys
from pathlib import Path
from typing import Optional

import pandas as pd
from PySide6.QtCore import QProcess, Qt
from PySide6.QtGui import QKeySequence, QShortcut

from output_editor import (
    QUICK_TYPES,
    OutputTableDocument,
    load_output_workbook,
    save_output_workbook,
)
from rules_io import (
    HYPHENS_RE,
    add_manual_duplicate_rule,
    add_valid_part_rule,
    count_csv_rows,
    normalize_part_number,
    read_rule_csv,
    remove_description_override,
    remove_manual_duplicate_rules,
    upsert_correction_rule,
    upsert_description_override,
    write_rule_csv,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QFileDialog,
    QListWidget,
    QListWidgetItem,
    QTextEdit,
    QFormLayout,
    QGroupBox,
    QComboBox,
)


class DropArea(QLabel):
    def __init__(self, on_file_dropped):
        super().__init__("Drop PDF here\n\nor click 'Open PDF'")
        self.on_file_dropped = on_file_dropped
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignCenter)
        self.setStyleSheet(
            "QLabel { border: 2px dashed #888; padding: 24px; font-size: 16px; min-height: 150px; }"
        )

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith(".pdf"):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith(".pdf"):
                self.on_file_dropped(Path(path))
                event.acceptProposedAction()
                return
        event.ignore()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Warehouse Parser Dashboard")
        self.resize(1400, 850)

        self.current_pdf: Optional[Path] = None
        self.current_output_xlsx: Optional[Path] = None
        self.current_unknown_csv: Optional[Path] = None
        self.current_audit_csv: Optional[Path] = None
        self.current_unknown_df = pd.DataFrame()
        self.current_audit_df = pd.DataFrame()
        self.parser_process: Optional[QProcess] = None
        self.resolved_unknown_indices: set[int] = set()
        self.output_doc = OutputTableDocument()
        self._updating_table = False
        self._shortcuts: list[QShortcut] = []

        self.base_dir = Path(__file__).resolve().parent
        self.rules_dir = self.base_dir / "Rules"
        self.parser_path = self.base_dir / "parser.py"

        self._build_ui()
        self._setup_shortcuts()
        self.refresh_rule_counts()

    def _build_ui(self):
        root = QWidget()
        root_layout = QVBoxLayout(root)

        # Top controls
        top_bar = QHBoxLayout()
        self.pdf_path_edit = QLineEdit()
        self.pdf_path_edit.setPlaceholderText("Select or drop a PDF...")
        self.pdf_path_edit.setReadOnly(True)

        self.open_btn = QPushButton("Open PDF")
        self.open_btn.clicked.connect(self.choose_pdf)

        self.run_btn = QPushButton("Run Parser")
        self.run_btn.clicked.connect(self.run_parser)

        self.refresh_btn = QPushButton("Reload Unknowns")
        self.refresh_btn.clicked.connect(self.reload_outputs)

        top_bar.addWidget(self.pdf_path_edit)
        top_bar.addWidget(self.open_btn)
        top_bar.addWidget(self.run_btn)
        top_bar.addWidget(self.refresh_btn)

        root_layout.addLayout(top_bar)

        splitter = QSplitter()
        root_layout.addWidget(splitter)

        # Left panel
        left = QWidget()
        left_layout = QVBoxLayout(left)
        self.drop_area = DropArea(self.set_pdf)
        left_layout.addWidget(self.drop_area)

        status_group = QGroupBox("Status")
        status_layout = QFormLayout(status_group)
        self.status_pdf = QLabel("—")
        self.status_rows = QLabel("—")
        self.status_unknowns = QLabel("—")
        self.status_valid = QLabel("—")
        self.status_corrections = QLabel("—")
        self.status_conf_high = QLabel("—")
        self.status_conf_low = QLabel("—")
        self.status_desc_overrides = QLabel("—")
        status_layout.addRow("Current PDF:", self.status_pdf)
        status_layout.addRow("Parsed rows:", self.status_rows)
        status_layout.addRow("Unknown parts:", self.status_unknowns)
        status_layout.addRow("Valid parts:", self.status_valid)
        status_layout.addRow("Corrections:", self.status_corrections)
        status_layout.addRow("Confidence high:", self.status_conf_high)
        status_layout.addRow("Confidence low:", self.status_conf_low)
        status_layout.addRow("Desc overrides:", self.status_desc_overrides)
        left_layout.addWidget(status_group)

        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        left_layout.addWidget(self.log_box, stretch=1)

        splitter.addWidget(left)

        # Middle panel
        middle = QWidget()
        self.middle_panel = middle
        middle_layout = QVBoxLayout(middle)
        self.preview_header_label = QLabel("Parsed Output Preview")
        middle_layout.addWidget(self.preview_header_label)

        # Toolbar Row 1: Row Edit / Undo / Redo / Save
        edit_bar = QHBoxLayout()
        self.dup_row_btn = QPushButton("Duplicate Row (Ctrl+=)")
        self.dup_row_btn.clicked.connect(self.duplicate_selected_rows)

        self.del_row_btn = QPushButton("Delete Row (Ctrl+-)")
        self.del_row_btn.clicked.connect(self.delete_selected_rows)

        self.undo_btn = QPushButton("Undo (Ctrl+Z)")
        self.undo_btn.clicked.connect(self.undo_output_edit)

        self.redo_btn = QPushButton("Redo (Ctrl+Y)")
        self.redo_btn.clicked.connect(self.redo_output_edit)

        self.save_output_btn = QPushButton("Push to Output (Ctrl+S)")
        self.save_output_btn.clicked.connect(self.save_output_changes)

        edit_bar.addWidget(self.dup_row_btn)
        edit_bar.addWidget(self.del_row_btn)
        edit_bar.addWidget(self.undo_btn)
        edit_bar.addWidget(self.redo_btn)
        edit_bar.addStretch(1)
        edit_bar.addWidget(self.save_output_btn)
        middle_layout.addLayout(edit_bar)

        # Toolbar Row 2: Quick Type buttons + custom type selector
        type_bar = QHBoxLayout()
        type_bar.addWidget(QLabel("Set Type:"))
        self.quick_type_buttons: list[QPushButton] = []
        for typ in QUICK_TYPES:
            btn = QPushButton(typ)
            btn.setStyleSheet("QPushButton { padding: 2px 6px; }")
            btn.clicked.connect(lambda _checked=False, t=typ: self.apply_type_to_selected_rows(t))
            type_bar.addWidget(btn)
            self.quick_type_buttons.append(btn)

        clear_type_btn = QPushButton("Clear")
        clear_type_btn.setStyleSheet("QPushButton { padding: 2px 6px; }")
        clear_type_btn.clicked.connect(lambda _checked=False: self.apply_type_to_selected_rows(""))
        type_bar.addWidget(clear_type_btn)
        self.quick_type_buttons.append(clear_type_btn)

        self.custom_type_combo = QComboBox()
        self.custom_type_combo.setEditable(True)
        self.custom_type_combo.addItems(["BX", "BOX", "BAG", "CASE", "KIT", "PALLET"])
        self.custom_type_combo.setCurrentText("")
        line_edit = self.custom_type_combo.lineEdit()
        if line_edit is not None:
            line_edit.setPlaceholderText("Custom...")
            line_edit.returnPressed.connect(self.apply_custom_type_to_selected_rows)
        self.custom_type_combo.setMaximumWidth(95)
        type_bar.addWidget(self.custom_type_combo)

        self.apply_custom_type_btn = QPushButton("Set")
        self.apply_custom_type_btn.setStyleSheet("QPushButton { padding: 2px 6px; }")
        self.apply_custom_type_btn.clicked.connect(self.apply_custom_type_to_selected_rows)
        type_bar.addWidget(self.apply_custom_type_btn)
        type_bar.addStretch(1)
        middle_layout.addLayout(type_bar)

        self.output_table = QTableWidget()
        self.output_table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.output_table.itemChanged.connect(self._on_output_item_changed)
        middle_layout.addWidget(self.output_table)
        splitter.addWidget(middle)

        # Right panel
        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.addWidget(QLabel("Unknown Parts Review"))

        self.unknown_list = QListWidget()
        self.unknown_list.currentRowChanged.connect(self.show_unknown_details)
        right_layout.addWidget(self.unknown_list)

        details_group = QGroupBox("Selected Unknown")
        details_layout = QFormLayout(details_group)
        self.detail_before = QLineEdit()
        self.detail_after = QLineEdit()
        self.detail_display = QLineEdit()
        self.detail_po = QLineEdit()
        self.detail_source = QLineEdit()
        for w in [self.detail_before, self.detail_after, self.detail_display, self.detail_po, self.detail_source]:
            w.setReadOnly(True)
        self.detail_raw = QTextEdit()
        self.detail_raw.setReadOnly(True)

        details_layout.addRow("Before correction:", self.detail_before)
        details_layout.addRow("Current normalized:", self.detail_after)
        details_layout.addRow("Display part:", self.detail_display)
        details_layout.addRow("PO:", self.detail_po)
        details_layout.addRow("Source PDF:", self.detail_source)
        details_layout.addRow("Raw OCR line:", self.detail_raw)
        right_layout.addWidget(details_group)

        actions_group = QGroupBox("Rule Actions")
        actions_layout = QVBoxLayout(actions_group)

        self.add_valid_btn = QPushButton("Add current normalized to valid parts")
        self.add_valid_btn.clicked.connect(self.add_selected_to_valid_parts)

        self.correction_target_edit = QLineEdit()
        self.correction_target_edit.setPlaceholderText("Correct part number, e.g. A-H135423")

        self.add_correction_btn = QPushButton("Add correction (before → target)")
        self.add_correction_btn.clicked.connect(self.add_selected_correction)

        actions_layout.addWidget(self.add_valid_btn)
        actions_layout.addWidget(self.correction_target_edit)
        actions_layout.addWidget(self.add_correction_btn)

        duplicate_group = QGroupBox("Duplicate Rule Editor")
        duplicate_layout = QVBoxLayout(duplicate_group)

        self.duplicate_part_edit = QLineEdit()
        self.duplicate_part_edit.setPlaceholderText("Part number for duplicate rule")

        self.duplicate_type_combo = QComboBox()
        self.duplicate_type_combo.setEditable(True)
        self.duplicate_type_combo.addItems(QUICK_TYPES)

        self.add_duplicate_btn = QPushButton("Add duplicate type for selected part")
        self.add_duplicate_btn.clicked.connect(self.add_selected_duplicate_rule)

        self.remove_duplicate_btn = QPushButton("Remove all manual duplicate rules for selected part")
        self.remove_duplicate_btn.clicked.connect(self.remove_selected_duplicate_rules)

        duplicate_layout.addWidget(self.duplicate_part_edit)
        duplicate_layout.addWidget(self.duplicate_type_combo)
        duplicate_layout.addWidget(self.add_duplicate_btn)
        duplicate_layout.addWidget(self.remove_duplicate_btn)

        actions_layout.addWidget(duplicate_group)

        description_group = QGroupBox("Description Override Editor")
        description_layout = QVBoxLayout(description_group)

        self.description_part_edit = QLineEdit()
        self.description_part_edit.setPlaceholderText("Part number for description override")

        self.description_override_edit = QLineEdit()
        self.description_override_edit.setPlaceholderText("Override description text")

        self.save_description_btn = QPushButton("Save description override")
        self.save_description_btn.clicked.connect(self.save_selected_description_override)

        self.remove_description_btn = QPushButton("Remove description override")
        self.remove_description_btn.clicked.connect(self.remove_selected_description_override)

        description_layout.addWidget(self.description_part_edit)
        description_layout.addWidget(self.description_override_edit)
        description_layout.addWidget(self.save_description_btn)
        description_layout.addWidget(self.remove_description_btn)

        actions_layout.addWidget(description_group)
        right_layout.addWidget(actions_group)

        splitter.addWidget(right)
        splitter.setSizes([300, 650, 450])

        self.setCentralWidget(root)
        self._update_output_action_states()

    def _setup_shortcuts(self):
        self._shortcuts = []

        def _bind(seq: str, slot, parent, context):
            sc = QShortcut(QKeySequence(seq), parent)
            sc.setContext(context)
            sc.activated.connect(slot)
            self._shortcuts.append(sc)

        # Scoped to the preview panel so Ctrl+Z in right-panel text boxes keeps native text undo.
        _bind("Ctrl+=", self.duplicate_selected_rows, self.middle_panel, Qt.WidgetWithChildrenShortcut)
        _bind("Ctrl++", self.duplicate_selected_rows, self.middle_panel, Qt.WidgetWithChildrenShortcut)
        _bind("Ctrl+-", self.delete_selected_rows, self.middle_panel, Qt.WidgetWithChildrenShortcut)
        _bind("Ctrl+Z", self.undo_output_edit, self.middle_panel, Qt.WidgetWithChildrenShortcut)
        _bind("Ctrl+Y", self.redo_output_edit, self.middle_panel, Qt.WidgetWithChildrenShortcut)
        _bind("Ctrl+Shift+Z", self.redo_output_edit, self.middle_panel, Qt.WidgetWithChildrenShortcut)

        _bind("Ctrl+S", self.save_output_changes, self, Qt.WindowShortcut)

    def log(self, text: str):
        self.log_box.append(text)

    def choose_pdf(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select PDF", str(self.base_dir), "PDF Files (*.pdf)")
        if path:
            self.set_pdf(Path(path))

    def set_pdf(self, path: Path):
        self.current_pdf = path
        self.pdf_path_edit.setText(str(path))
        self.status_pdf.setText(path.name)
        self.log(f"Selected PDF: {path}")

    def _show_status_message(self, text: str, timeout_ms: int = 5000):
        bar = self.statusBar() if hasattr(self, "statusBar") else None
        if bar is not None:
            bar.showMessage(text, timeout_ms)

    def _confirm_discard_unsaved_output(self) -> bool:
        if not self.output_doc.is_dirty:
            return True
        reply = QMessageBox.question(
            self,
            "Unsaved Output Edits",
            "You have unsaved changes in the output preview. Discard them?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        return reply == QMessageBox.Yes

    def _set_running_state(self, running: bool):
        self.open_btn.setEnabled(not running)
        self.run_btn.setEnabled(not running)
        self.refresh_btn.setEnabled(not running)
        self.drop_area.setEnabled(not running)
        self.dup_row_btn.setEnabled(not running)
        self.del_row_btn.setEnabled(not running)
        self.run_btn.setText("Running..." if running else "Run Parser")
        if running:
            self.undo_btn.setEnabled(False)
            self.redo_btn.setEnabled(False)
            self.save_output_btn.setEnabled(False)
        else:
            self._update_output_action_states()

    def run_parser(self):
        if self.parser_process is not None and self.parser_process.state() != QProcess.NotRunning:
            QMessageBox.information(self, "Parser running", "Wait for the current parser run to finish.")
            return

        if not self.current_pdf:
            QMessageBox.warning(self, "No PDF selected", "Select or drop a PDF first.")
            return

        if not self.parser_path.exists():
            QMessageBox.critical(self, "Missing parser.py", f"Could not find parser.py at:\n{self.parser_path}")
            return

        if not self._confirm_discard_unsaved_output():
            return

        self.log("Running parser...")
        self._show_status_message("Running parser...", 0)

        proc = QProcess(self)
        proc.setWorkingDirectory(str(self.base_dir))
        proc.readyReadStandardOutput.connect(self._on_parser_stdout)
        proc.readyReadStandardError.connect(self._on_parser_stderr)
        proc.finished.connect(self._on_parser_finished)
        proc.errorOccurred.connect(self._on_parser_error)

        self.parser_process = proc
        self._set_running_state(True)
        proc.start(sys.executable, [str(self.parser_path), str(self.current_pdf)])

    def _on_parser_stdout(self):
        if self.parser_process is None:
            return
        data = bytes(self.parser_process.readAllStandardOutput()).decode("utf-8", errors="replace").strip()
        if data:
            self.log(data)

    def _on_parser_stderr(self):
        if self.parser_process is None:
            return
        data = bytes(self.parser_process.readAllStandardError()).decode("utf-8", errors="replace").strip()
        if data:
            self.log(data)

    def _on_parser_error(self, error):
        if error == QProcess.FailedToStart:
            self._set_running_state(False)
            self.parser_process = None
            self._show_status_message("Parser failed to launch")
            QMessageBox.critical(self, "Parser failed to launch", f"Could not launch:\n{sys.executable}")

    def _on_parser_finished(self, exit_code: int, exit_status):
        self._on_parser_stdout()
        self._on_parser_stderr()
        self._set_running_state(False)
        self.parser_process = None

        if exit_status != QProcess.NormalExit or exit_code != 0:
            self._show_status_message(f"Parser error (exit {exit_code})")
            QMessageBox.critical(self, "Parser error", f"Parser exited with code {exit_code}.")
            return

        self._show_status_message("Parser finished")
        self.reload_outputs(force=True)

    def closeEvent(self, event):
        if not self._confirm_discard_unsaved_output():
            event.ignore()
            return
        if self.parser_process is not None and self.parser_process.state() != QProcess.NotRunning:
            self.parser_process.terminate()
            self.parser_process.waitForFinished(2000)
        super().closeEvent(event)

    def reload_outputs(self, force: bool = False):
        if not self.current_pdf:
            return
        if not force and not self._confirm_discard_unsaved_output():
            return

        self.current_output_xlsx = self.current_pdf.with_name(self.current_pdf.stem + "_output.xlsx")
        self.current_unknown_csv = self.current_pdf.with_name(self.current_pdf.stem + "_unknown_parts.csv")
        self.current_audit_csv = self.current_pdf.with_name(self.current_pdf.stem + "_correction_audit.csv")

        if self.current_audit_csv.exists():
            self.log(f"Found correction audit: {self.current_audit_csv.name}")

        self.load_output_preview()
        self.load_unknowns()
        self.load_correction_audit_summary()
        self.refresh_rule_counts()

    def _selected_output_rows(self) -> list[int]:
        selected = sorted({idx.row() for idx in self.output_table.selectedIndexes() if idx.row() >= 0})
        if selected:
            return selected
        current = self.output_table.currentRow()
        return [current] if current >= 0 else []

    def _update_output_action_states(self):
        dirty = self.output_doc.is_dirty
        if dirty:
            self.preview_header_label.setText("Parsed Output Preview — ● Unsaved changes")
        else:
            self.preview_header_label.setText("Parsed Output Preview")

        self.undo_btn.setEnabled(self.output_doc.can_undo)
        self.redo_btn.setEnabled(self.output_doc.can_redo)
        can_save = bool(self.current_output_xlsx and dirty)
        self.save_output_btn.setEnabled(can_save)
        if dirty:
            self.save_output_btn.setStyleSheet("QPushButton { font-weight: bold; }")
        else:
            self.save_output_btn.setStyleSheet("")

    def _render_output_table(
        self,
        select_rows: Optional[list[int]] = None,
        focus_col: Optional[int] = None,
    ):
        self._updating_table = True
        self.output_table.blockSignals(True)
        try:
            headers = self.output_doc.headers
            rows = self.output_doc.rows
            self.output_table.clear()
            self.output_table.setColumnCount(len(headers))
            if headers:
                self.output_table.setHorizontalHeaderLabels(headers)
            self.output_table.setRowCount(len(rows))
            for r_idx, row in enumerate(rows):
                for c_idx, value in enumerate(row):
                    self.output_table.setItem(r_idx, c_idx, QTableWidgetItem(value))

            if select_rows:
                valid_rows = [r for r in select_rows if 0 <= r < len(rows)]
                if valid_rows and headers:
                    col = focus_col if focus_col is not None and 0 <= focus_col < len(headers) else 0
                    self.output_table.clearSelection()
                    self.output_table.setCurrentCell(valid_rows[0], col)
                    for r in valid_rows:
                        self.output_table.selectRow(r)
        finally:
            self.output_table.blockSignals(False)
            self._updating_table = False

        self.status_rows.setText(str(len(self.output_doc.rows)))
        self._update_output_action_states()

    def _on_output_item_changed(self, item: QTableWidgetItem):
        if self._updating_table or item is None:
            return
        if self.output_doc.set_cell(item.row(), item.column(), item.text()):
            self._update_output_action_states()

    def duplicate_selected_rows(self):
        rows = self._selected_output_rows()
        if not rows:
            self._show_status_message("Select a row in the output preview first.")
            return
        col = max(self.output_table.currentColumn(), 0)
        new_rows = self.output_doc.duplicate_rows(rows)
        if not new_rows:
            return
        self._render_output_table(select_rows=new_rows, focus_col=col)
        self.output_table.setFocus()
        msg = f"Duplicated {len(new_rows)} row(s)"
        self.log(msg)
        self._show_status_message(msg)

    def delete_selected_rows(self):
        rows = self._selected_output_rows()
        if not rows:
            self._show_status_message("Select one or more rows in the output preview first.")
            return
        col = max(self.output_table.currentColumn(), 0)
        next_row = self.output_doc.delete_rows(rows)
        select = [next_row] if next_row is not None else None
        self._render_output_table(select_rows=select, focus_col=col)
        self.output_table.setFocus()
        msg = f"Deleted {len(rows)} row(s)"
        self.log(msg)
        self._show_status_message(msg)

    def apply_type_to_selected_rows(self, type_value: str):
        rows = self._selected_output_rows()
        if not rows:
            self._show_status_message("Select one or more rows in the output preview first.")
            return
        try:
            changed = self.output_doc.set_type_for_rows(rows, type_value)
        except ValueError as e:
            QMessageBox.warning(self, "Cannot set type", str(e))
            self.log(f"Failed setting type: {e}")
            return

        label = str(type_value or "").strip().upper() or "(blank)"
        if changed > 0:
            self._render_output_table(select_rows=rows, focus_col=self.output_doc.type_column_index())
            msg = f"Set Type to {label} on {changed} row(s)"
        else:
            msg = f"Selected row(s) already have Type {label}"
        self.output_table.setFocus()
        self.log(msg)
        self._show_status_message(msg)

    def apply_custom_type_to_selected_rows(self):
        val = self.custom_type_combo.currentText().strip().upper()
        if not val:
            self._show_status_message("Enter a custom type first.")
            return
        self.apply_type_to_selected_rows(val)

    def undo_output_edit(self):
        if not self.output_doc.undo():
            self._show_status_message("Nothing to undo.")
            return
        self._render_output_table()
        self.output_table.setFocus()
        self._show_status_message("Undid last output edit")

    def redo_output_edit(self):
        if not self.output_doc.redo():
            self._show_status_message("Nothing to redo.")
            return
        self._render_output_table()
        self.output_table.setFocus()
        self._show_status_message("Redid output edit")

    def save_output_changes(self):
        if not self.current_output_xlsx:
            QMessageBox.warning(self, "No output file", "Run the parser on a PDF first.")
            return

        if hasattr(self.output_table, "hasFocus") and self.output_table.hasFocus():
            self.output_table.clearFocus()

        try:
            save_output_workbook(
                self.current_output_xlsx,
                self.output_doc.headers,
                self.output_doc.rows,
            )
        except PermissionError as e:
            QMessageBox.critical(
                self,
                "File in use",
                f"Could not save {self.current_output_xlsx.name}.\n"
                "Close the Excel file if it is open in Excel and try again.\n\n"
                f"{e}",
            )
            self.log(f"Failed saving output workbook (file locked): {e}")
            return
        except Exception as e:
            QMessageBox.critical(
                self,
                "Save failed",
                f"Could not save {self.current_output_xlsx.name}:\n{e}",
            )
            self.log(f"Failed saving output workbook: {e}")
            return

        self.output_doc.mark_saved()
        self._update_output_action_states()
        msg = f"Saved {len(self.output_doc.rows)} rows to {self.current_output_xlsx.name}"
        self.log(msg)
        self._show_status_message(msg)

    def load_output_preview(self):
        if not self.current_output_xlsx or not self.current_output_xlsx.exists():
            self.output_doc.clear()
            self._render_output_table()
            return

        try:
            headers, rows = load_output_workbook(self.current_output_xlsx)
        except Exception as e:
            self.log(f"Failed reading output workbook: {e}")
            return

        self.output_doc.load(headers, rows)
        self._render_output_table()
        self.output_table.resizeColumnsToContents()

    def load_unknowns(self):
        self.unknown_list.clear()
        self.current_unknown_df = pd.DataFrame()
        self.resolved_unknown_indices = set()

        if not self.current_unknown_csv or not self.current_unknown_csv.exists():
            self.status_unknowns.setText("0")
            self.clear_unknown_details()
            return

        try:
            df = pd.read_csv(self.current_unknown_csv, encoding="utf-8-sig", dtype=str, keep_default_na=False)
        except pd.errors.EmptyDataError:
            df = pd.DataFrame()
        except Exception as e:
            self.log(f"Failed reading unknown parts CSV: {e}")
            self.clear_unknown_details()
            return

        self.current_unknown_df = df
        self.status_unknowns.setText(str(len(self.current_unknown_df)))

        for _, row in self.current_unknown_df.iterrows():
            label = str(row.get("part_number_display") or row.get("part_number_norm") or "(unknown)")
            item = QListWidgetItem(label)
            self.unknown_list.addItem(item)

        if len(self.current_unknown_df) > 0:
            self.unknown_list.setCurrentRow(0)
        else:
            self.clear_unknown_details()

    def load_correction_audit_summary(self):
        self.current_audit_df = pd.DataFrame()
        self.status_conf_high.setText("0")
        self.status_conf_low.setText("0")

        if not self.current_audit_csv or not self.current_audit_csv.exists():
            return

        try:
            df = pd.read_csv(self.current_audit_csv, encoding="utf-8-sig", dtype=str, keep_default_na=False)
        except pd.errors.EmptyDataError:
            return
        except Exception as e:
            self.log(f"Failed reading correction audit CSV: {e}")
            return

        self.current_audit_df = df
        if "confidence" not in self.current_audit_df.columns:
            self.log("Correction audit CSV missing 'confidence' column.")
            return

        confidence_counts = (
            self.current_audit_df["confidence"]
            .astype(str)
            .str.strip()
            .str.lower()
            .value_counts()
        )

        self.status_conf_high.setText(str(int(confidence_counts.get("high", 0))))
        self.status_conf_low.setText(str(int(confidence_counts.get("low", 0))))

    def clear_unknown_details(self):
        self.detail_before.clear()
        self.detail_after.clear()
        self.detail_display.clear()
        self.detail_po.clear()
        self.detail_source.clear()
        self.detail_raw.clear()
        self.correction_target_edit.clear()
        self.duplicate_part_edit.clear()
        self.description_part_edit.clear()
        self.description_override_edit.clear()

    def show_unknown_details(self, row_index: int):
        if row_index < 0 or self.current_unknown_df.empty or row_index >= len(self.current_unknown_df):
            self.clear_unknown_details()
            return

        row = self.current_unknown_df.iloc[row_index]
        before = str(row.get("part_number_before_correction", ""))
        after = str(row.get("part_number_norm", ""))

        self.detail_before.setText(before)
        self.detail_after.setText(after)
        self.detail_display.setText(str(row.get("part_number_display", "")))
        self.detail_po.setText(str(row.get("po", "")))
        self.detail_source.setText(str(row.get("source_pdf", "")))
        self.detail_raw.setPlainText(str(row.get("raw_line", "")))
        self.correction_target_edit.setText(after)
        self.duplicate_part_edit.setText(after)
        self.description_part_edit.setText(after)
        self.description_override_edit.setText("")

    def refresh_rule_counts(self):
        def _fmt(count: Optional[int]) -> str:
            if count is None:
                return "missing"
            if count < 0:
                return "error"
            return str(count)

        valid_path = self.rules_dir / "valid_part_numbers.csv"
        corrections_path = self.rules_dir / "part_corrections.csv"
        desc_overrides_path = self.rules_dir / "description_overrides.csv"

        self.status_valid.setText(_fmt(self.safe_count_rows(valid_path)))
        self.status_corrections.setText(_fmt(self.safe_count_rows(corrections_path)))
        self.status_desc_overrides.setText(_fmt(self.safe_count_rows(desc_overrides_path)))

    def safe_count_rows(self, path: Path) -> Optional[int]:
        count = count_csv_rows(path)
        if count is not None and count < 0:
            self.log(f"Failed counting rows in {path.name}")
        return count

    def _mark_unknown_resolved(self, idx: int, badge: str):
        if idx < 0 or self.current_unknown_df.empty or idx >= len(self.current_unknown_df):
            return
        self.resolved_unknown_indices.add(idx)
        row = self.current_unknown_df.iloc[idx]
        base_label = str(row.get("part_number_display") or row.get("part_number_norm") or "(unknown)")
        item = self.unknown_list.item(idx)
        if item is not None:
            item.setText(f"✓ [{badge}] {base_label}")
        total = len(self.current_unknown_df)
        self.status_unknowns.setText(f"{total} ({len(self.resolved_unknown_indices)} saved — re-run to refresh)")

    def add_selected_to_valid_parts(self):
        idx = self.unknown_list.currentRow()
        if idx < 0 or self.current_unknown_df.empty or idx >= len(self.current_unknown_df):
            QMessageBox.information(self, "No selection", "Select an unknown part first.")
            return

        value = str(self.current_unknown_df.iloc[idx].get("part_number_norm", "")).strip()
        try:
            added, norm_part = add_valid_part_rule(self.rules_dir, value)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid rule", str(e))
            self.log(f"Failed adding valid part: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not save valid_part_numbers.csv:\n{e}")
            self.log(f"Failed saving valid_part_numbers.csv: {e}")
            return

        if added:
            msg = f"Added to valid parts: {norm_part}"
        else:
            msg = f"Already in valid parts: {norm_part}"
        self.log(msg)
        self._show_status_message(msg)
        self._mark_unknown_resolved(idx, "Added to Valid")
        self.refresh_rule_counts()

    def add_selected_correction(self):
        idx = self.unknown_list.currentRow()
        if idx < 0 or self.current_unknown_df.empty or idx >= len(self.current_unknown_df):
            QMessageBox.information(self, "No selection", "Select an unknown part first.")
            return

        target = self.correction_target_edit.text().strip()
        before = str(self.current_unknown_df.iloc[idx].get("part_number_before_correction", "")).strip()
        if not before:
            before = str(self.current_unknown_df.iloc[idx].get("part_number_norm", "")).strip()

        try:
            action, bad, good = upsert_correction_rule(self.rules_dir, before, target)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid correction", str(e))
            self.log(f"Failed saving correction: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not save part_corrections.csv:\n{e}")
            self.log(f"Failed saving part_corrections.csv: {e}")
            return

        msg = f"{action.capitalize()} correction: {bad} -> {good}"
        self.log(msg)
        self._show_status_message(msg)
        self._mark_unknown_resolved(idx, f"Corrected -> {good}")
        self.refresh_rule_counts()

    def add_duplicate_rule(self, part_number: str, rule_type: str):
        try:
            added, part_norm, type_norm = add_manual_duplicate_rule(self.rules_dir, part_number, rule_type)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid duplicate rule", str(e))
            self.log(f"Failed saving duplicate rule: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not save duplicate_parts_manual.csv:\n{e}")
            self.log(f"Failed saving duplicate_parts_manual.csv: {e}")
            return

        if added:
            msg = f"Added duplicate rule: {part_norm} -> {type_norm}"
        else:
            msg = f"Duplicate rule already exists: {part_norm} -> {type_norm}"
        self.log(msg)
        self._show_status_message(msg)
        self.refresh_rule_counts()

    def add_selected_duplicate_rule(self):
        part_number = self.duplicate_part_edit.text().strip()
        rule_type = self.duplicate_type_combo.currentText().strip()

        if not part_number:
            QMessageBox.warning(self, "Missing part", "Select an unknown part or type a part number first.")
            return

        self.add_duplicate_rule(part_number, rule_type)

    def remove_selected_duplicate_rules(self):
        part_number = self.duplicate_part_edit.text().strip()
        if not part_number:
            QMessageBox.warning(self, "Missing part", "Select an unknown part or type a part number first.")
            return

        try:
            removed, part_norm = remove_manual_duplicate_rules(self.rules_dir, part_number)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid part", str(e))
            self.log(f"Failed removing duplicate rules: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not update duplicate_parts_manual.csv:\n{e}")
            self.log(f"Failed updating duplicate_parts_manual.csv: {e}")
            return

        if removed == 0:
            msg = f"No manual duplicate rules found for: {part_norm}"
            self.log(msg)
            self._show_status_message(msg)
            return

        msg = f"Removed {removed} manual duplicate rule(s) for: {part_norm}"
        self.log(msg)
        self._show_status_message(msg)
        self.refresh_rule_counts()

    def save_selected_description_override(self):
        part_number = self.description_part_edit.text().strip()
        description_text = self.description_override_edit.text().strip()

        try:
            action, part_norm = upsert_description_override(self.rules_dir, part_number, description_text)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid description override", str(e))
            self.log(f"Failed saving description override: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not save description_overrides.csv:\n{e}")
            self.log(f"Failed saving description_overrides.csv: {e}")
            return

        msg = f"{action.capitalize()} description override: {part_norm}"
        self.log(msg)
        self._show_status_message(msg)
        self.refresh_rule_counts()

    def remove_selected_description_override(self):
        part_number = self.description_part_edit.text().strip()
        if not part_number:
            QMessageBox.warning(self, "Missing part", "Select an unknown part or type a part number first.")
            return

        try:
            removed, part_norm = remove_description_override(self.rules_dir, part_number)
        except ValueError as e:
            QMessageBox.warning(self, "Invalid part", str(e))
            self.log(f"Failed removing description override: {e}")
            return
        except Exception as e:
            QMessageBox.critical(self, "Save failed", f"Could not update description_overrides.csv:\n{e}")
            self.log(f"Failed updating description_overrides.csv: {e}")
            return

        if removed == 0:
            msg = f"No description override found for: {part_norm}"
            self.log(msg)
            self._show_status_message(msg)
            return

        msg = f"Removed description override: {part_norm}"
        self.log(msg)
        self._show_status_message(msg)
        self.refresh_rule_counts()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
