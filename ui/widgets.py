"""
公用 GUI 组件
"""

from PyQt5.QtWidgets import (
    QWidget, QHBoxLayout, QLabel, QLineEdit, QPushButton,
    QFileDialog, QTextEdit, QDateEdit, QGroupBox, QVBoxLayout,
    QFormLayout, QComboBox,
)
from PyQt5.QtCore import QDate, pyqtSignal, Qt
from PyQt5.QtGui import QFont, QTextCursor


class FileSelectRow(QWidget):
    """文件选择行：标签 + 路径显示 + 选择按钮"""
    file_selected = pyqtSignal(str)  # 文件路径

    def __init__(self, label, placeholder="未选择", readonly=False, parent=None):
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self.label = QLabel(label)
        self.label.setFixedWidth(100)
        layout.addWidget(self.label)

        self.path_edit = QLineEdit()
        self.path_edit.setReadOnly(True)
        self.path_edit.setPlaceholderText(placeholder)
        layout.addWidget(self.path_edit)

        if readonly:
            # 固定文件状态指示（如 a表）
            self.status_label = QLabel("")
            self.status_label.setFixedWidth(50)
            layout.addWidget(self.status_label)
        else:
            self.status_label = None
            self.btn = QPushButton("选择文件")
            self.btn.setFixedWidth(80)
            self.btn.clicked.connect(self._on_click)
            layout.addWidget(self.btn)

    def _on_click(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择文件", "", "Excel 文件 (*.xlsx *.xlsm);;所有文件 (*)"
        )
        if path:
            self.path_edit.setText(path)
            self.file_selected.emit(path)

    def set_path(self, path):
        self.path_edit.setText(path)

    def set_status(self, ok, text=""):
        if self.status_label:
            self.status_label.setText(text)
            self.status_label.setStyleSheet(
                "color: green; font-weight: bold;" if ok
                else "color: red; font-weight: bold;"
            )

    def get_path(self):
        return self.path_edit.text().strip()


class DateSelectRow(QWidget):
    """日期选择行"""

    def __init__(self, label="数据日期", parent=None):
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        lbl = QLabel(label)
        lbl.setFixedWidth(100)
        layout.addWidget(lbl)

        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("yyyy 年 MM 月 dd 日")
        self.date_edit.setDate(QDate.currentDate())
        layout.addWidget(self.date_edit)

    def get_date_str(self):
        """返回 YYMMDD 格式的日期字符串"""
        d = self.date_edit.date()
        return f"{d.year() % 100:02d}{d.month():02d}{d.day():02d}"

    def get_display_date(self):
        """返回 YYYY-MM-DD 格式"""
        d = self.date_edit.date()
        return f"{d.year()}-{d.month():02d}-{d.day():02d}"


class LogBox(QTextEdit):
    """日志输出框"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setReadOnly(True)
        self.setFont(QFont("Consolas", 9))
        self.setMaximumHeight(180)
        self.setStyleSheet("""
            QTextEdit {
                background-color: #1e1e1e;
                color: #d4d4d4;
                border: 1px solid #3c3c3c;
                border-radius: 4px;
                padding: 6px;
            }
        """)

    def append_log(self, text):
        self.append(text)
        self.moveCursor(QTextCursor.End)

    def clear_log(self):
        self.clear()


class ParamGroup(QGroupBox):
    """可折叠参数面板"""

    def __init__(self, title="参数设置", parent=None):
        super().__init__(title, parent)
        self.form = QFormLayout(self)
        self.form.setLabelAlignment(Qt.AlignRight)
        self._fields = {}
        self.setCheckable(True)
        self.setChecked(False)
        self.toggled.connect(self._on_toggle)

    def _on_toggle(self, checked):
        """折叠/展开"""
        for i in range(self.form.rowCount()):
            label_item = self.form.itemAt(i * 2)
            field_item = self.form.itemAt(i * 2 + 1)
            if label_item and label_item.widget():
                label_item.widget().setVisible(checked)
            if field_item and field_item.widget():
                field_item.widget().setVisible(checked)

    def add_text_field(self, name, label, default=""):
        edit = QLineEdit(default)
        self.form.addRow(label, edit)
        self._fields[name] = edit
        return edit

    def add_combo_field(self, name, label, items=None, default=""):
        combo = QComboBox()
        combo.setEditable(True)
        if items:
            combo.addItems(items)
        if default:
            combo.setCurrentText(default)
        self.form.addRow(label, combo)
        self._fields[name] = combo
        return combo

    def add_spin_field(self, name, label, default=0, minimum=0, maximum=9999):
        from PyQt5.QtWidgets import QSpinBox
        spin = QSpinBox()
        spin.setRange(minimum, maximum)
        spin.setValue(default)
        self.form.addRow(label, spin)
        self._fields[name] = spin
        return spin

    def get_value(self, name):
        w = self._fields.get(name)
        if w is None:
            return None
        if isinstance(w, QComboBox):
            return w.currentText()
        if hasattr(w, 'value'):  # QSpinBox
            return w.value()
        return w.text()

    def set_value(self, name, value):
        w = self._fields.get(name)
        if w is None:
            return
        if isinstance(w, QComboBox):
            w.setCurrentText(str(value))
        elif hasattr(w, 'setValue'):
            w.setValue(int(value))
        else:
            w.setText(str(value))

    def get_all_values(self):
        return {name: self.get_value(name) for name in self._fields}
