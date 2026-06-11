"""
Tab2：大模型使用未达标人员清单
"""

import os
import pandas as pd
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QMessageBox,
    QLabel, QComboBox,
)
from PyQt5.QtCore import QThread, pyqtSignal

from ui.widgets import FileSelectRow, DateSelectRow, LogBox, ParamGroup
from core.noncompliant import process as nc_process, write_output as nc_write, DEFAULT_CONFIG as NC_DEFAULTS
from core.excel_style import fuzzy_match_col, normalize_col_name, detect_header_row
import config


class Worker(QThread):
    """后台处理线程"""
    log = pyqtSignal(str)
    finished_ok = pyqtSignal(str)
    finished_err = pyqtSignal(str)

    def __init__(self, a_path, b_path, output_path, cfg, b_skiprows=0):
        super().__init__()
        self.a_path = a_path
        self.b_path = b_path
        self.output_path = output_path
        self.cfg = cfg
        self.b_skiprows = b_skiprows

    def run(self):
        try:
            df_result, df_out, stats, df_filtered_all = nc_process(
                self.a_path, self.b_path,
                log_cb=self.log.emit, cfg=self.cfg,
                b_skiprows=self.b_skiprows,
            )
            nc_write(df_result, df_out, self.output_path, log_cb=self.log.emit, cfg=self.cfg)

            # 保存处理结果供 Tab3 缓存使用（df_filtered 全量数据，含达标+未达标）
            self._result_df = {"df": df_filtered_all, "cfg": self.cfg}

            self.finished_ok.emit(self.output_path)
        except Exception as e:
            self.finished_err.emit(str(e))


class NoncompliantTab(QWidget):
    """大模型使用未达标 Tab"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        self._b_skiprows = 0
        self._setup_ui()
        self._load_config()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        # ── 数据文件区 ──
        file_group = QWidget()
        file_layout = QVBoxLayout(file_group)
        file_layout.setContentsMargins(0, 0, 0, 0)
        file_layout.setSpacing(8)

        file_title = QLabel("📂 数据文件")
        file_title.setStyleSheet("font-weight: bold; font-size: 13px;")
        file_layout.addWidget(file_title)

        # a表（固定）
        self.a_file = FileSelectRow("a表（人员表）:", placeholder="未找到 data/a.xlsx", readonly=True)
        file_layout.addWidget(self.a_file)

        # b表（上传）
        self.b_file = FileSelectRow("b表（大模型概况）:", placeholder="请选择大模型使用概况表")
        self.b_file.file_selected.connect(self._on_b_selected)
        file_layout.addWidget(self.b_file)

        layout.addWidget(file_group)

        # ── 日期选择 ──
        self.date_row = DateSelectRow("数据日期:")
        layout.addWidget(self.date_row)

        # ── 参数面板 ──
        self.params = ParamGroup("⚙ 参数设置")
        self.params.add_combo_field("b_sheet_name", "b表工作表:", default=NC_DEFAULTS["b_sheet_name"])
        self.params.add_combo_field("b_mssid_col", "MSSID 列:", default=NC_DEFAULTS["b_mssid_col"])
        self.params.add_combo_field("b_name_col", "b表姓名列:", default=NC_DEFAULTS["b_name_col"])
        self.params.add_combo_field("filter_mode", "筛选模式:", items=["AND", "OR"], default=NC_DEFAULTS["filter_mode"])
        self.params.add_spin_field("normal_indicator_threshold", "常规指标阈值:", default=NC_DEFAULTS["normal_indicator_threshold"], minimum=0, maximum=9999)
        self.params.add_spin_field("code_completion_threshold", "代码补全阈值:", default=NC_DEFAULTS["code_completion_threshold"], minimum=0, maximum=9999)
        layout.addWidget(self.params)

        # ── 操作按钮 ──
        btn_layout = QHBoxLayout()
        self.btn_process = QPushButton("▶ 开始处理")
        self.btn_process.setFixedHeight(36)
        self.btn_process.setStyleSheet("""
            QPushButton {
                background-color: #4472C4; color: white;
                border-radius: 4px; font-weight: bold; font-size: 13px;
                padding: 0 24px;
            }
            QPushButton:hover { background-color: #2F5496; }
            QPushButton:disabled { background-color: #a0a0a0; }
        """)
        self.btn_process.clicked.connect(self._on_process)
        btn_layout.addWidget(self.btn_process)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        # ── 日志区 ──
        log_title = QLabel("📋 处理日志")
        log_title.setStyleSheet("font-weight: bold; font-size: 13px;")
        layout.addWidget(log_title)
        self.log_box = LogBox()
        layout.addWidget(self.log_box)

        layout.addStretch()

    def refresh_a_status(self, a_path):
        """由主窗口调用，刷新 a表 状态"""
        if a_path and os.path.exists(a_path):
            self.a_file.set_path(a_path)
            try:
                rows = len(pd.read_excel(a_path, dtype=str))
                self.a_file.set_status(True, f"✅ {rows} 行")
            except Exception:
                self.a_file.set_status(False, "❌ 读取失败")
        else:
            self.a_file.set_path("")
            self.a_file.set_status(False, "❌ 缺失")

    def _on_b_selected(self, path):
        """b表选完后自动检测列名"""
        try:
            # 检测工作表
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            sheet_names = wb.sheetnames
            wb.close()

            combo_sheet = self.params._fields.get("b_sheet_name")
            if combo_sheet:
                combo_sheet.clear()
                combo_sheet.addItems(sheet_names)
                # 智能匹配工作表名
                for sn in sheet_names:
                    if "用户使用" in sn or "使用清单" in sn:
                        combo_sheet.setCurrentText(sn)
                        break

            target_sheet = combo_sheet.currentText() if combo_sheet else NC_DEFAULTS["b_sheet_name"]
            self._update_b_columns(path, target_sheet)

        except Exception as e:
            self.log_box.append_log(f"读取 b表信息失败: {e}")

    def _update_b_columns(self, path, sheet_name):
        """更新b表的列名下拉框（含表头检测和模糊匹配）"""
        try:
            # 1. 检测表头行
            skiprows = detect_header_row(path, sheet_name=sheet_name)
            if skiprows > 0:
                self.log_box.append_log(f"⚠ 检测到表头不在第1行，自动跳过前 {skiprows} 行")
            self._b_skiprows = skiprows

            # 2. 读取真实表头
            df = pd.read_excel(path, sheet_name=sheet_name, dtype=str, skiprows=skiprows, nrows=0)
            cols = list(df.columns)

            # 3. 填充下拉框
            for field_name in ["b_mssid_col", "b_name_col"]:
                combo = self.params._fields.get(field_name)
                if combo:
                    combo.clear()
                    combo.addItems(cols)

            # 4. 模糊匹配默认值
            for target, field_name in [("MSSID", "b_mssid_col"), ("姓名", "b_name_col")]:
                matched, is_fuzzy = fuzzy_match_col(cols, target)
                if matched:
                    self.params.set_value(field_name, matched)
                    if is_fuzzy:
                        self.log_box.append_log(f"  ⚠ 列名 '{target}' → 自动匹配到 '{matched}'")
                else:
                    for col in cols:
                        if target in col or normalize_col_name(target) in normalize_col_name(col):
                            self.params.set_value(field_name, col)
                            break

            self.log_box.append_log(f"已读取 b表列名（跳过{skiprows}行）: {', '.join(cols[:5])}{'...' if len(cols) > 5 else ''}")
        except Exception as e:
            self.log_box.append_log(f"读取 b表列名失败: {e}")

    def _get_cfg(self):
        """从界面收集配置"""
        return {
            "a_sheet_name": NC_DEFAULTS["a_sheet_name"],
            "a_code_col": NC_DEFAULTS["a_code_col"],
            "a_name_col": NC_DEFAULTS["a_name_col"],
            "a_dept_col": NC_DEFAULTS["a_dept_col"],
            "a_level_col": NC_DEFAULTS["a_level_col"],
            "b_sheet_name": self.params.get_value("b_sheet_name") or NC_DEFAULTS["b_sheet_name"],
            "b_mssid_col": self.params.get_value("b_mssid_col") or NC_DEFAULTS["b_mssid_col"],
            "b_name_col": self.params.get_value("b_name_col") or NC_DEFAULTS["b_name_col"],
            "filter_mode": self.params.get_value("filter_mode") or NC_DEFAULTS["filter_mode"],
            "code_completion_threshold": self.params.get_value("code_completion_threshold") or NC_DEFAULTS["code_completion_threshold"],
            "normal_indicator_threshold": self.params.get_value("normal_indicator_threshold") or NC_DEFAULTS["normal_indicator_threshold"],
        }

    def _on_process(self):
        """开始处理"""
        a_path = self.a_file.get_path()
        b_path = self.b_file.get_path()

        if not a_path or not os.path.exists(a_path):
            QMessageBox.warning(self, "提示", "a表（人员表）不存在，请将 a.xlsx 放入 data/ 文件夹")
            return
        if not b_path:
            QMessageBox.warning(self, "提示", "请选择 b表（大模型使用概况表）")
            return
        if not os.path.exists(b_path):
            QMessageBox.warning(self, "提示", "b表文件不存在")
            return

        date_str = self.date_row.get_date_str()
        app_dir = os.environ.get("APP_DIR", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        output_dir = os.path.join(app_dir, "output")
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(output_dir, f"AI大模型活使用次数不足人员清单{date_str}.xlsx")

        cfg = self._get_cfg()

        self.log_box.clear_log()
        self.log_box.append_log(f"数据日期: {self.date_row.get_display_date()}")
        self.log_box.append_log(f"输出文件: {os.path.basename(output_path)}")
        self.log_box.append_log("---")

        self.btn_process.setEnabled(False)
        self._worker = Worker(a_path, b_path, output_path, cfg, self._b_skiprows)
        self._worker.log.connect(self.log_box.append_log)
        self._worker.finished_ok.connect(self._on_done)
        self._worker.finished_err.connect(self._on_error)
        self._worker.start()

    def _on_done(self, output_path):
        self.btn_process.setEnabled(True)
        self.log_box.append_log(f"\n✅ 处理完成！输出文件: {output_path}")
        self._save_config()
        QMessageBox.information(self, "完成", f"报表已生成：\n{output_path}")

    def _on_error(self, err_msg):
        self.btn_process.setEnabled(True)
        self.log_box.append_log(f"\n❌ 处理失败: {err_msg}")
        QMessageBox.critical(self, "错误", f"处理失败：\n{err_msg}")

    def _save_config(self):
        saved = config.load_config()
        saved.setdefault("tab_noncompliant", {})
        for key in ["b_sheet_name", "b_mssid_col", "b_name_col", "filter_mode",
                     "code_completion_threshold", "normal_indicator_threshold"]:
            val = self.params.get_value(key)
            if val is not None:
                saved["tab_noncompliant"][key] = val
        config.save_config(saved)

    def _load_config(self):
        saved = config.load_config().get("tab_noncompliant", {})
        for key, val in saved.items():
            try:
                self.params.set_value(key, val)
            except Exception:
                pass
