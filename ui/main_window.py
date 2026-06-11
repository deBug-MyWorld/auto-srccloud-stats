"""
主窗口 — Tab 管理 + a表自动检测 + 数据缓存
"""

import os
from PyQt5.QtWidgets import (
    QMainWindow, QTabWidget, QWidget, QVBoxLayout, QLabel,
)
from PyQt5.QtCore import Qt

from ui.tab_inactive import InactiveTab
from ui.tab_noncompliant import NoncompliantTab
from ui.tab_analysis import AnalysisTab


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("auto-srccloud-stats v1.0")
        self.setMinimumSize(720, 680)
        self.resize(860, 760)

        # 居中
        from PyQt5.QtWidgets import QApplication, QDesktopWidget
        screen = QDesktopWidget().availableGeometry()
        self.move(
            (screen.width() - self.width()) // 2,
            (screen.height() - self.height()) // 2,
        )

        # 数据缓存：Tab1/Tab2 处理完成后写入，Tab3 读取
        self._inactive_result = None       # {"df": DataFrame, "cfg": dict}
        self._noncompliant_result = None   # {"df": DataFrame, "cfg": dict}

        self._setup_ui()
        self._check_a_file()

    def _setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        # 标题
        title = QLabel("研发云平台数据通报工具")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 18px; font-weight: bold; color: #2F5496; padding: 4px 0;")
        layout.addWidget(title)

        # a表状态栏
        self.a_status_label = QLabel("")
        self.a_status_label.setAlignment(Qt.AlignCenter)
        self.a_status_label.setStyleSheet("font-size: 11px; padding: 2px 0;")
        layout.addWidget(self.a_status_label)

        # Tab 页
        self.tabs = QTabWidget()
        self.tab_inactive = InactiveTab()
        self.tab_noncompliant = NoncompliantTab()
        self.tab_analysis = AnalysisTab()
        self.tabs.addTab(self.tab_inactive, "📅 活跃天数未达标")
        self.tabs.addTab(self.tab_noncompliant, "🤖 大模型使用未达标")
        self.tabs.addTab(self.tab_analysis, "📊 数据分析")
        layout.addWidget(self.tabs)

        # 监听 Tab1/Tab2 完成信号，写入缓存
        self._connect_tab_signals()

    def _connect_tab_signals(self):
        """连接 Tab1/Tab2 的完成信号，将处理结果写入缓存"""
        # Tab1: 活跃天数
        orig_tab1_done = self.tab_inactive._on_done
        def tab1_wrapper(output_path):
            orig_tab1_done(output_path)
            worker = self.tab_inactive._worker
            if worker and hasattr(worker, '_result_df') and worker._result_df:
                self._inactive_result = worker._result_df
        self.tab_inactive._on_done = tab1_wrapper

        # Tab2: 大模型使用
        orig_tab2_done = self.tab_noncompliant._on_done
        def tab2_wrapper(output_path):
            orig_tab2_done(output_path)
            worker = self.tab_noncompliant._worker
            if worker and hasattr(worker, '_result_df') and worker._result_df:
                self._noncompliant_result = worker._result_df
        self.tab_noncompliant._on_done = tab2_wrapper

    def _check_a_file(self):
        """检查 data/a.xlsx 并刷新两个 Tab 的状态"""
        app_dir = os.environ.get("APP_DIR", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        a_path = os.path.join(app_dir, "data", "a.xlsx")

        if os.path.exists(a_path):
            self.a_status_label.setText(f"✅ 人员表已就绪: data/a.xlsx")
            self.a_status_label.setStyleSheet("font-size: 11px; padding: 2px 0; color: green;")
            self._a_path = a_path
        else:
            self.a_status_label.setText("❌ 未找到人员表，请将 a.xlsx 放入 data/ 文件夹")
            self.a_status_label.setStyleSheet("font-size: 11px; padding: 2px 0; color: red;")
            self._a_path = ""

        # 刷新两个 Tab
        self.tab_inactive.refresh_a_status(self._a_path)
        self.tab_noncompliant.refresh_a_status(self._a_path)
