"""
Tab1：活跃天数未达标人员清单
"""

import os
import pandas as pd
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QMessageBox,
    QFileDialog, QLabel,
)
from PyQt5.QtCore import QThread, pyqtSignal

from ui.widgets import FileSelectRow, DateSelectRow, LogBox, ParamGroup
from core.inactive import process as inactive_process, write_output as inactive_write, DEFAULT_CONFIG as INACTIVE_DEFAULTS
from core.excel_style import fuzzy_match_col, normalize_col_name, detect_header_row
import config


class Worker(QThread):
    """后台处理线程"""
    log = pyqtSignal(str)
    finished_ok = pyqtSignal(str)  # 输出文件路径
    finished_err = pyqtSignal(str)  # 错误信息

    def __init__(self, a_path, c_path, output_path, cfg, c_skiprows=0):
        super().__init__()
        self.a_path = a_path
        self.c_path = c_path
        self.output_path = output_path
        self.cfg = cfg
        self.c_skiprows = c_skiprows

    def run(self):
        try:
            self.log.emit("读取 a表...")
            df_a = pd.read_excel(self.a_path, dtype=str)
            self.log.emit(f"  a表: {len(df_a)} 行")

            self.log.emit("读取 c表...")
            df_c = pd.read_excel(self.c_path, dtype=str, skiprows=self.c_skiprows)
            self.log.emit(f"  c表: {len(df_c)} 行")

            final, hl_mask, analysis, merged_all = inactive_process(df_a, df_c, log_cb=self.log.emit, cfg=self.cfg)
            inactive_write(final, hl_mask, analysis, self.output_path, log_cb=self.log.emit, cfg=self.cfg)

            # 保存处理结果供 Tab3 缓存使用（merged 全量数据，含达标+未达标）
            self._result_df = {"df": merged_all, "cfg": self.cfg}

            self.finished_ok.emit(self.output_path)
        except Exception as e:
            self.finished_err.emit(str(e))


class InactiveTab(QWidget):
    """活跃天数未达标 Tab"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        self._c_skiprows = 0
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

        # c表（上传）
        self.c_file = FileSelectRow("c表（活动数据）:", placeholder="请选择活动数据表")
        self.c_file.file_selected.connect(self._on_c_selected)
        file_layout.addWidget(self.c_file)

        layout.addWidget(file_group)

        # ── 日期选择 ──
        self.date_row = DateSelectRow("数据日期:")
        layout.addWidget(self.date_row)

        # ── 参数面板 ──
        self.params = ParamGroup("⚙ 参数设置")
        self.params.add_combo_field("a_col_id", "人力编码列:", default=INACTIVE_DEFAULTS["a_col_id"])
        self.params.add_combo_field("c_col_mssid", "MSSID 列:", default=INACTIVE_DEFAULTS["c_col_mssid"])
        self.params.add_combo_field("c_col_name_ori", "c表姓名列:", default=INACTIVE_DEFAULTS["c_col_name_ori"])
        self.params.add_spin_field("activity_threshold", "天数阈值:", default=INACTIVE_DEFAULTS["activity_threshold"], minimum=1, maximum=999)
        self.params.add_text_field("highlight_levels", "高亮等级(逗号分隔):", default="未认证,已过期")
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
                df = pd.read_excel(a_path, dtype=str, nrows=0)
                rows = len(pd.read_excel(a_path, dtype=str))
                self.a_file.set_status(True, f"✅ {rows} 行")
            except Exception:
                self.a_file.set_status(False, "❌ 读取失败")
        else:
            self.a_path = ""
            self.a_file.set_path("")
            self.a_file.set_status(False, "❌ 缺失")

    def _on_c_selected(self, path):
        """c表选完后自动检测表头行和列名，填充下拉框"""
        try:
            # 1. 检测表头行位置
            skiprows = detect_header_row(path)
            if skiprows > 0:
                self.log_box.append_log(f"⚠ 检测到表头不在第1行，自动跳过前 {skiprows} 行")
            self._c_skiprows = skiprows

            # 2. 读取真实表头
            df = pd.read_excel(path, dtype=str, skiprows=skiprows, nrows=0)
            cols = list(df.columns)

            # 3. 填充下拉框
            for field_name in ["c_col_mssid", "c_col_name_ori"]:
                combo = self.params._fields.get(field_name)
                if combo:
                    combo.clear()
                    combo.addItems(cols)

            # 4. 智能匹配默认值（模糊匹配）
            for target, field_name in [("MSSID", "c_col_mssid"), ("姓名", "c_col_name_ori")]:
                matched, is_fuzzy = fuzzy_match_col(cols, target)
                if matched:
                    self.params.set_value(field_name, matched)
                    if is_fuzzy:
                        self.log_box.append_log(f"  ⚠ 列名 '{target}' → 自动匹配到 '{matched}'")
                else:
                    # 包含关键词匹配
                    for col in cols:
                        if target in col or normalize_col_name(target) in normalize_col_name(col):
                            self.params.set_value(field_name, col)
                            break

            self.log_box.append_log(f"已读取 c表列名（跳过{skiprows}行）: {', '.join(cols[:5])}{'...' if len(cols) > 5 else ''}")
        except Exception as e:
            self.log_box.append_log(f"读取 c表表头失败: {e}")

    def _get_cfg(self):
        """从界面收集配置"""
        hl_text = self.params.get_value("highlight_levels") or "未认证,已过期"
        return {
            "a_col_id": self.params.get_value("a_col_id") or INACTIVE_DEFAULTS["a_col_id"],
            "a_col_name": INACTIVE_DEFAULTS["a_col_name"],
            "a_col_dept": INACTIVE_DEFAULTS["a_col_dept"],
            "a_col_level": INACTIVE_DEFAULTS["a_col_level"],
            "c_col_mssid": self.params.get_value("c_col_mssid") or INACTIVE_DEFAULTS["c_col_mssid"],
            "c_col_name_ori": self.params.get_value("c_col_name_ori") or INACTIVE_DEFAULTS["c_col_name_ori"],
            "highlight_levels": [s.strip() for s in hl_text.split(",") if s.strip()],
            "activity_threshold": self.params.get_value("activity_threshold") or 8,
        }

    def _on_process(self):
        """开始处理"""
        a_path = self.a_file.get_path()
        c_path = self.c_file.get_path()

        if not a_path or not os.path.exists(a_path):
            QMessageBox.warning(self, "提示", "a表（人员表）不存在，请将 a.xlsx 放入 data/ 文件夹")
            return
        if not c_path:
            QMessageBox.warning(self, "提示", "请选择 c表（活动数据表）")
            return
        if not os.path.exists(c_path):
            QMessageBox.warning(self, "提示", "c表文件不存在")
            return

        date_str = self.date_row.get_date_str()
        app_dir = os.environ.get("APP_DIR", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        output_dir = os.path.join(app_dir, "output")
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(output_dir, f"研发云活跃度天数未达标人员{date_str}.xlsx")

        cfg = self._get_cfg()

        self.log_box.clear_log()
        self.log_box.append_log(f"数据日期: {self.date_row.get_display_date()}")
        self.log_box.append_log(f"输出文件: {os.path.basename(output_path)}")
        self.log_box.append_log("---")

        self.btn_process.setEnabled(False)
        self._worker = Worker(a_path, c_path, output_path, cfg, self._c_skiprows)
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
        """保存当前参数到配置文件"""
        saved = config.load_config()
        saved.setdefault("tab_inactive", {})
        for key in ["a_col_id", "c_col_mssid", "c_col_name_ori", "activity_threshold", "highlight_levels"]:
            val = self.params.get_value(key)
            if val is not None:
                saved["tab_inactive"][key] = val
        config.save_config(saved)

    def _load_config(self):
        """从配置文件加载上次参数"""
        saved = config.load_config().get("tab_inactive", {})
        for key, val in saved.items():
            try:
                self.params.set_value(key, val)
            except Exception:
                pass
