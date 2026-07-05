# -*- coding: utf-8 -*-
"""
Amelia SQL 报价同步工具 — PySide6 桌面应用。
"""

from __future__ import annotations

import copy
import sys
from pathlib import Path
from typing import List, Optional, Set, Tuple

from PySide6.QtCore import Qt
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QStackedWidget,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from amelia_app.backup import app_backup_root, list_backup_timestamps, restore_backup, save_backup
from amelia_app.core_import import Log, run_import
from amelia_app.core_modify import (
    ModifyMode,
    apply_hide_restore,
    apply_modification,
    build_service_extra_tree,
    parse_decimal_input,
    resolve_extra_indices,
)
from amelia_app.core_import import _validate_category_input, _all_category_ids
from amelia_app.sql_io import (
    TABLE_EXTRAS,
    TABLE_SERVICES,
    SqlDump,
    load_sql_dump,
    validate_uploaded_pair,
    write_sql_dump,
)
from amelia_app.util import validate_output_dir

EXTRAS_FN = "adh_amelia_extras.sql"
SERVICES_FN = "adh_amelia_services.sql"


class DropZone(QLabel):
    def __init__(self, parent: "MainWindow") -> None:
        super().__init__(
            "将 adh_amelia_extras.sql 与 adh_amelia_services.sql\n拖放到此处（需两个文件）"
        )
        self._parent = parent
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setAcceptDrops(True)
        self.setMinimumHeight(120)
        self.setStyleSheet(
            "QLabel { border: 2px dashed #888; border-radius: 8px; padding: 16px; }"
        )

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        paths = [Path(u.toLocalFile()) for u in event.mimeData().urls() if u.isLocalFile()]
        sqls = [p for p in paths if p.suffix.lower() == ".sql"]
        try:
            self._parent.on_sql_uploaded(sqls)
        except ValueError as e:
            QMessageBox.critical(self._parent, "上传错误", str(e))


class CategoryIdDialog(QDialog):
    def __init__(self, row_name: str, col_name: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.setWindowTitle("需要额外信息")
        lay = QVBoxLayout(self)
        lay.addWidget(
            QLabel(f"请确定【{row_name}】的【{col_name}】服务归属的 categoryId")
        )
        self.input = QLineEdit()
        self.input.setPlaceholderText("纯数值")
        lay.addWidget(self.input)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def value(self) -> str:
        return self.input.text().strip()


class MainWindow(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Amelia SQL 报价同步工具")
        self.resize(720, 560)

        self.extras_path: Optional[Path] = None
        self.services_path: Optional[Path] = None
        self.extras_dump: Optional[SqlDump] = None
        self.services_dump: Optional[SqlDump] = None
        self.quote_path: Optional[Path] = None
        self.pending_log = Log()

        self.stack = QStackedWidget()
        root = QVBoxLayout(self)
        root.addWidget(self.stack)

        self._build_start_page()
        self._build_backup_page()
        self._build_action_page()
        self._build_import_page()
        self._build_modify_menu_page()
        self._build_correct_page()
        self._build_hide_page()
        self._build_output_page()

        self.stack.setCurrentIndex(0)

    # --- pages ---

    def _build_start_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<h2>Amelia SQL 工具</h2>"))
        lay.addWidget(QLabel("选择备份恢复，或拖放上传两个 SQL 文件开始。"))
        btn_backup = QPushButton("从备份恢复（最近 14 天）")
        btn_backup.clicked.connect(lambda: self._goto_backup())
        lay.addWidget(btn_backup)
        self.drop_zone = DropZone(self)
        lay.addWidget(self.drop_zone)
        btn_pick = QPushButton("浏览选择 SQL 文件…")
        btn_pick.clicked.connect(self._pick_sql_files)
        lay.addWidget(btn_pick)
        lay.addStretch()
        self.stack.addWidget(w)

    def _build_backup_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>选择备份时间戳</b>"))
        self.backup_list = QComboBox()
        lay.addWidget(self.backup_list)
        row = QHBoxLayout()
        btn_back = QPushButton("返回")
        btn_back.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        btn_go = QPushButton("下一步：选择输出目录")
        btn_go.clicked.connect(self._backup_to_output)
        row.addWidget(btn_back)
        row.addWidget(btn_go)
        lay.addLayout(row)
        lay.addStretch()
        self.stack.addWidget(w)

    def _build_action_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>已加载 SQL 文件</b>"))
        self.loaded_label = QLabel("")
        lay.addWidget(self.loaded_label)
        btn_import = QPushButton("导入（按报价 Excel 更新）")
        btn_import.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_import))
        btn_modify = QPushButton("修改（修正 / 隐藏·恢复）")
        btn_modify.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_modify_menu))
        lay.addWidget(btn_import)
        lay.addWidget(btn_modify)
        btn_back = QPushButton("返回首页")
        btn_back.clicked.connect(self._reset_session)
        lay.addWidget(btn_back)
        lay.addStretch()
        self._page_action = w
        self.stack.addWidget(w)

    def _build_import_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>导入报价表</b>"))
        self.quote_label = QLabel("未选择 Excel")
        lay.addWidget(self.quote_label)
        btn_quote = QPushButton("选择报价 Excel…")
        btn_quote.clicked.connect(self._pick_quote)
        lay.addWidget(btn_quote)
        btn_run = QPushButton("执行导入")
        btn_run.clicked.connect(self._run_import_flow)
        lay.addWidget(btn_run)
        btn_back = QPushButton("返回")
        btn_back.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_action))
        lay.addWidget(btn_back)
        lay.addStretch()
        self._page_import = w
        self.stack.addWidget(w)

    def _build_modify_menu_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>修改模式</b>"))
        btn_correct = QPushButton("修正")
        btn_correct.clicked.connect(self._open_correct_page)
        btn_hide = QPushButton("隐藏 / 恢复")
        btn_hide.clicked.connect(self._open_hide_page)
        lay.addWidget(btn_correct)
        lay.addWidget(btn_hide)
        note = QLabel("隐藏/恢复：目前仅支持 service（adh_amelia_services）。")
        note.setWordWrap(True)
        lay.addWidget(note)
        btn_back = QPushButton("返回")
        btn_back.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_action))
        lay.addWidget(btn_back)
        lay.addStretch()
        self._page_modify_menu = w
        self.stack.addWidget(w)

    def _build_correct_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>勾选要修正的 extra</b>（勾选 service 表示其下全部 extra）"))
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["条目"])
        lay.addWidget(self.tree, stretch=1)
        self.chk_tree_all = QCheckBox("全选")
        self.chk_tree_all.stateChanged.connect(self._tree_select_all)
        lay.addWidget(self.chk_tree_all)

        lay.addWidget(QLabel("<b>选择要修改的字段（单选）</b>"))
        self.field_group = QButtonGroup(self)
        self.field_box = QWidget()
        self.field_layout = QVBoxLayout(self.field_box)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(self.field_box)
        scroll.setMaximumHeight(140)
        lay.addWidget(scroll)

        mode_box = QGroupBox("修改方式")
        mode_lay = QVBoxLayout(mode_box)
        self.rb_exact = QRadioButton("精确值 — 直接设为输入值（可为文本）")
        self.rb_delta = QRadioButton("变化值 — 在原值上增减（最多两位小数）")
        self.rb_percent = QRadioButton("百分比 — 如 99 表示 +99%，-10 表示 -10%")
        self.rb_exact.setChecked(True)
        for rb in (self.rb_exact, self.rb_delta, self.rb_percent):
            mode_lay.addWidget(rb)
        lay.addWidget(mode_box)

        self.chk_pressure = QCheckBox("是否自动改写为压力价位（个位为 9）")
        lay.addWidget(self.chk_pressure)
        pressure_row = QHBoxLayout()
        self.rb_p_down = QRadioButton("向下取整")
        self.rb_p_up = QRadioButton("向上取整")
        self.rb_p_near = QRadioButton("四舍五入（相邻）")
        self.rb_p_near.setChecked(True)
        self.pressure_group = QButtonGroup(self)
        for i, rb in enumerate((self.rb_p_down, self.rb_p_up, self.rb_p_near)):
            self.pressure_group.addButton(rb, i)
            pressure_row.addWidget(rb)
        self.pressure_widget = QWidget()
        self.pressure_widget.setLayout(pressure_row)
        self.pressure_widget.setVisible(False)
        lay.addWidget(self.pressure_widget)
        self.chk_pressure.stateChanged.connect(
            lambda: self.pressure_widget.setVisible(self.chk_pressure.isChecked())
        )
        self.rb_delta.toggled.connect(self._update_value_ui)
        self.rb_percent.toggled.connect(self._update_value_ui)

        val_row = QHBoxLayout()
        val_row.addWidget(QLabel("输入值:"))
        self.value_input = QLineEdit()
        val_row.addWidget(self.value_input)
        self.percent_suffix = QLabel("%")
        self.percent_suffix.setVisible(False)
        val_row.addWidget(self.percent_suffix)
        lay.addLayout(val_row)

        btn_apply = QPushButton("应用修正")
        btn_apply.clicked.connect(self._apply_correct)
        lay.addWidget(btn_apply)
        btn_back = QPushButton("返回")
        btn_back.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_modify_menu))
        lay.addWidget(btn_back)
        self._page_correct = w
        self.stack.addWidget(w)

    def _build_hide_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>隐藏 / 恢复 service</b>"))
        lay.addWidget(QLabel("目前只支持对 service 的隐藏与恢复。"))
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        self.hide_checks_layout = QVBoxLayout(inner)
        scroll.setWidget(inner)
        lay.addWidget(scroll, stretch=1)
        self.chk_hide_all = QCheckBox("全选")
        self.chk_hide_all.stateChanged.connect(self._hide_select_all)
        lay.addWidget(self.chk_hide_all)
        row = QHBoxLayout()
        btn_hide = QPushButton("隐藏 (show=0)")
        btn_hide.clicked.connect(lambda: self._apply_hide_restore(hide=True))
        btn_restore = QPushButton("恢复 (show=1)")
        btn_restore.clicked.connect(lambda: self._apply_hide_restore(hide=False))
        row.addWidget(btn_hide)
        row.addWidget(btn_restore)
        lay.addLayout(row)
        btn_back = QPushButton("返回")
        btn_back.clicked.connect(lambda: self.stack.setCurrentWidget(self._page_modify_menu))
        lay.addWidget(btn_back)
        self.hide_checks: List[Tuple[QCheckBox, int]] = []
        self._page_hide = w
        self.stack.addWidget(w)

    def _build_output_page(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(QLabel("<b>选择输出目录</b>"))
        lay.addWidget(QLabel("输出目录不能与输入 SQL 文件或其所在目录相同。"))
        self.output_label = QLabel("未选择")
        lay.addWidget(self.output_label)
        btn = QPushButton("选择输出目录…")
        btn.clicked.connect(self._pick_output_dir)
        lay.addWidget(btn)
        btn_save = QPushButton("保存并导出")
        btn_save.clicked.connect(self._save_output)
        lay.addWidget(btn_save)
        self.output_dir: Optional[Path] = None
        self._pending_after_output: Optional[str] = None
        self._page_output = w
        self.stack.addWidget(w)

    # --- navigation helpers ---

    def _goto_backup(self) -> None:
        ts_list = list_backup_timestamps()
        self.backup_list.clear()
        if not ts_list:
            root = app_backup_root()
            QMessageBox.information(
                self,
                "备份",
                f"暂无最近 14 天内的备份。\n\n备份目录:\n{root}\n\n"
                "完成一次「保存并导出」后会在此目录自动留档。",
            )
            return
        self.backup_list.addItems(ts_list)
        self.stack.setCurrentWidget(self.stack.widget(1))

    def _backup_to_output(self) -> None:
        ts = self.backup_list.currentText()
        if not ts:
            QMessageBox.warning(self, "备份", "请选择时间戳")
            return
        self._pending_after_output = f"backup:{ts}"
        self.stack.setCurrentWidget(self._page_output)

    def _reset_session(self) -> None:
        self.extras_path = None
        self.services_path = None
        self.extras_dump = None
        self.services_dump = None
        self.quote_path = None
        self.output_dir = None
        self._pending_after_output = None
        self.stack.setCurrentIndex(0)

    def _load_dumps(self) -> None:
        assert self.extras_path and self.services_path
        self.extras_dump = copy.deepcopy(load_sql_dump(self.extras_path, TABLE_EXTRAS))
        self.services_dump = copy.deepcopy(load_sql_dump(self.services_path, TABLE_SERVICES))

    def on_sql_uploaded(self, paths: List[Path]) -> None:
        ex, sv = validate_uploaded_pair(paths)
        self.extras_path = ex
        self.services_path = sv
        self._load_dumps()
        self.loaded_label.setText(f"{ex.name}\n{sv.name}")
        idx = self.stack.indexOf(self._page_action)
        self.stack.setCurrentIndex(idx)

    def _pick_sql_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择 SQL 文件", "", "SQL (*.sql)"
        )
        if files:
            try:
                self.on_sql_uploaded([Path(f) for f in files])
            except ValueError as e:
                QMessageBox.critical(self, "上传错误", str(e))

    def _pick_quote(self) -> None:
        f, _ = QFileDialog.getOpenFileName(self, "选择报价 Excel", "", "Excel (*.xlsx *.xlsm)")
        if f:
            self.quote_path = Path(f)
            self.quote_label.setText(self.quote_path.name)

    def _pick_output_dir(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if d:
            self.output_dir = Path(d)
            self.output_label.setText(str(self.output_dir))

    def _goto_output(self, tag: str) -> None:
        self._pending_after_output = tag
        self.stack.setCurrentWidget(self._page_output)

    def _input_paths_for_validation(self) -> List[Path]:
        paths = []
        if self.extras_path:
            paths.append(self.extras_path)
        if self.services_path:
            paths.append(self.services_path)
        if self.quote_path:
            paths.append(self.quote_path)
        return paths

    def _save_output(self) -> None:
        if not self.output_dir:
            QMessageBox.warning(self, "输出", "请选择输出目录")
            return
        try:
            validate_output_dir(self.output_dir, self._input_paths_for_validation())
        except ValueError as e:
            QMessageBox.critical(self, "输出", str(e))
            return

        tag = self._pending_after_output or ""
        try:
            if tag.startswith("backup:"):
                ts = tag.split(":", 1)[1]
                restore_backup(ts, self.output_dir)
                QMessageBox.information(
                    self, "完成", f"已从备份 {ts} 导出到\n{self.output_dir}"
                )
                return

            if self.extras_dump is None or self.services_dump is None:
                raise RuntimeError("未加载 SQL 数据")

            out_ex = self.output_dir / EXTRAS_FN
            out_sv = self.output_dir / SERVICES_FN
            write_sql_dump(self.extras_dump, out_ex)
            write_sql_dump(self.services_dump, out_sv)

            log_path = self.output_dir / "modification_log.txt"
            if self.pending_log.lines:
                self.pending_log.flush(log_path)
            else:
                log_path.write_text("（无修改记录）\n", encoding="utf-8")

            ts = save_backup(out_ex, out_sv, log_path)
            backup_dir = app_backup_root() / ts
            QMessageBox.information(
                self,
                "完成",
                f"已导出:\n{out_ex}\n{out_sv}\n{log_path}\n\n"
                f"已自动留档备份:\n{backup_dir}",
            )
        except Exception as e:
            QMessageBox.critical(self, "错误", str(e))

    # --- import ---

    def _run_import_flow(self) -> None:
        if not self.quote_path:
            QMessageBox.warning(self, "导入", "请先选择报价 Excel")
            return
        if self.extras_dump is None or self.services_dump is None:
            QMessageBox.warning(self, "导入", "请先上传 SQL 文件")
            return

        extras = copy.deepcopy(self.extras_dump)
        services = copy.deepcopy(self.services_dump)
        log = Log()

        def prompt(row_name: str, col_name: str):
            dlg = CategoryIdDialog(row_name, col_name, self)
            if dlg.exec() != QDialog.DialogCode.Accepted:
                raise RuntimeError("用户取消输入 categoryId")
            valid = _all_category_ids(services)
            return _validate_category_input(dlg.value(), valid)

        try:
            run_import(self.quote_path, services, extras, log, prompt)
        except Exception as e:
            QMessageBox.critical(self, "导入失败", str(e))
            return

        self.extras_dump = extras
        self.services_dump = services
        self.pending_log = log
        self._goto_output("import")

    # --- correct ---

    def _open_correct_page(self) -> None:
        if self.extras_dump is None or self.services_dump is None:
            QMessageBox.warning(self, "修正", "请先上传 SQL")
            return
        self.tree.clear()
        tree_data = build_service_extra_tree(self.services_dump, self.extras_dump)
        for node in tree_data:
            sitem = QTreeWidgetItem([f"[Service] {node['name']} (id={node['id']})"])
            sitem.setData(0, Qt.ItemDataRole.UserRole, ("service", node["service_idx"]))
            sitem.setFlags(sitem.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            sitem.setCheckState(0, Qt.CheckState.Unchecked)
            for ex in node["extras"]:
                eitem = QTreeWidgetItem([f"  {ex['name']} (id={ex['id']})"])
                eitem.setData(0, Qt.ItemDataRole.UserRole, ("extra", ex["extra_idx"]))
                eitem.setFlags(eitem.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                eitem.setCheckState(0, Qt.CheckState.Unchecked)
                sitem.addChild(eitem)
            self.tree.addTopLevelItem(sitem)

        while self.field_layout.count():
            item = self.field_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self.field_group = QButtonGroup(self)
        for col in self.extras_dump.columns:
            rb = QRadioButton(col)
            self.field_group.addButton(rb)
            self.field_layout.addWidget(rb)
            if col == "price":
                rb.setChecked(True)

        self.stack.setCurrentWidget(self._page_correct)

    def _tree_select_all(self, state: int) -> None:
        check = Qt.CheckState.Checked if state else Qt.CheckState.Unchecked
        for i in range(self.tree.topLevelItemCount()):
            item = self.tree.topLevelItem(i)
            item.setCheckState(0, check)
            for j in range(item.childCount()):
                item.child(j).setCheckState(0, check)

    def _collect_tree_selection(self) -> Tuple[Set[int], Set[int]]:
        services: Set[int] = set()
        extras: Set[int] = set()
        for i in range(self.tree.topLevelItemCount()):
            sitem = self.tree.topLevelItem(i)
            data = sitem.data(0, Qt.ItemDataRole.UserRole)
            if sitem.checkState(0) == Qt.CheckState.Checked and data:
                services.add(data[1])
            for j in range(sitem.childCount()):
                citem = sitem.child(j)
                cdata = citem.data(0, Qt.ItemDataRole.UserRole)
                if citem.checkState(0) == Qt.CheckState.Checked and cdata:
                    extras.add(cdata[1])
        return services, extras

    def _update_value_ui(self) -> None:
        self.percent_suffix.setVisible(self.rb_percent.isChecked())
        self.chk_pressure.setEnabled(not self.rb_exact.isChecked())
        self.pressure_widget.setVisible(
            self.chk_pressure.isChecked() and not self.rb_exact.isChecked()
        )

    def _apply_correct(self) -> None:
        if self.extras_dump is None or self.services_dump is None:
            return
        sel_svc, sel_ext = self._collect_tree_selection()
        if not sel_svc and not sel_ext:
            QMessageBox.warning(self, "修正", "请至少勾选一项")
            return
        field_btn = self.field_group.checkedButton()
        if not field_btn:
            QMessageBox.warning(self, "修正", "请选择要修改的字段")
            return
        field = field_btn.text()

        raw = self.value_input.text().strip()
        if not raw and self.rb_exact.isChecked():
            QMessageBox.warning(self, "修正", "请输入值")
            return

        mode: ModifyMode
        if self.rb_exact.isChecked():
            mode = "exact"
        elif self.rb_delta.isChecked():
            mode = "delta"
        else:
            mode = "percent"

        pressure = self.chk_pressure.isChecked() and mode != "exact"
        pmode = None
        if pressure:
            if self.rb_p_down.isChecked():
                pmode = "down"
            elif self.rb_p_up.isChecked():
                pmode = "up"
            else:
                pmode = "nearest"

        indices = resolve_extra_indices(
            self.services_dump,
            self.extras_dump,
            sel_svc,
            sel_ext,
            parent_select_all_children=True,
        )
        if not indices:
            QMessageBox.warning(self, "修正", "未选中任何 extra 条目")
            return

        try:
            if mode != "exact":
                parse_decimal_input(raw, allow_percent=(mode == "percent"))
            logs = apply_modification(
                self.extras_dump,
                indices,
                field,
                mode,
                raw,
                pressure=pressure,
                pressure_mode=pmode,
            )
            self.pending_log.lines.extend(logs)
        except Exception as e:
            QMessageBox.critical(self, "修正失败", str(e))
            return

        self._goto_output("correct")

    # --- hide ---

    def _open_hide_page(self) -> None:
        if self.services_dump is None:
            return
        while self.hide_checks_layout.count():
            item = self.hide_checks_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self.hide_checks.clear()
        for si, row in enumerate(self.services_dump.rows):
            name = row.get("name", "")
            sid = row.get("id", "")
            show = row.get("show", "")
            cb = QCheckBox(f"{name} (id={sid}, show={show})")
            self.hide_checks_layout.addWidget(cb)
            self.hide_checks.append((cb, si))
        self.stack.setCurrentWidget(self._page_hide)

    def _hide_select_all(self, state: int) -> None:
        for cb, _ in self.hide_checks:
            cb.setChecked(bool(state))

    def _apply_hide_restore(self, *, hide: bool) -> None:
        if self.services_dump is None:
            return
        selected = [si for cb, si in self.hide_checks if cb.isChecked()]
        if not selected:
            QMessageBox.warning(self, "隐藏/恢复", "请至少选择一项 service")
            return
        logs = apply_hide_restore(self.services_dump, selected, hide=hide)
        self.pending_log.lines.extend(logs)
        self._goto_output("hide")

    def _page_index(self, widget: QWidget) -> int:
        return self.stack.indexOf(widget)


def main() -> None:
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
