"""
研发云平台数据通报工具 — 入口
"""

import sys
import os


def get_app_dir():
    """获取应用根目录（兼容 PyInstaller 打包和源码运行）"""
    if getattr(sys, 'frozen', False):
        # PyInstaller 打包后，exe 所在目录
        return os.path.dirname(sys.executable)
    else:
        # 源码运行，项目根目录
        return os.path.dirname(os.path.abspath(__file__))


# 确保项目根目录在 sys.path 中（源码模式）
project_root = get_app_dir()
if project_root not in sys.path:
    sys.path.insert(0, project_root)

# 将 app_dir 注入到全局，供其他模块使用
os.environ["APP_DIR"] = project_root

from PyQt5.QtWidgets import QApplication
from PyQt5.QtGui import QFont
from ui.main_window import MainWindow


def main():
    app = QApplication(sys.argv)

    # 全局字体
    font = QFont("微软雅黑", 9)
    app.setFont(font)

    # 全局样式
    app.setStyleSheet("""
        QMainWindow {
            background-color: #f5f5f5;
        }
        QTabWidget::pane {
            border: 1px solid #d0d0d0;
            border-radius: 4px;
            background-color: #ffffff;
        }
        QTabBar::tab {
            min-width: 180px;
            padding: 8px 16px;
            font-size: 13px;
            border: 1px solid #d0d0d0;
            border-bottom: none;
            border-top-left-radius: 6px;
            border-top-right-radius: 6px;
            background-color: #e8e8e8;
            margin-right: 2px;
        }
        QTabBar::tab:selected {
            background-color: #ffffff;
            font-weight: bold;
            color: #2F5496;
        }
        QTabBar::tab:hover:!selected {
            background-color: #d0d8e8;
        }
        QGroupBox {
            font-weight: bold;
            border: 1px solid #d0d0d0;
            border-radius: 6px;
            margin-top: 12px;
            padding-top: 16px;
        }
        QGroupBox::title {
            subcontrol-origin: margin;
            subcontrol-position: top left;
            padding: 0 8px;
        }
        QLineEdit, QComboBox, QSpinBox, QDateEdit {
            padding: 4px 8px;
            border: 1px solid #c0c0c0;
            border-radius: 4px;
            min-height: 24px;
        }
        QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDateEdit:focus {
            border-color: #4472C4;
        }
        QPushButton {
            padding: 6px 16px;
            border: 1px solid #c0c0c0;
            border-radius: 4px;
            background-color: #ffffff;
        }
        QPushButton:hover {
            background-color: #e8e8e8;
        }
    """)

    window = MainWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
