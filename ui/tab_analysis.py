"""
Tab3：可视化数据分析
"""

import os
import io
from datetime import datetime

from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel,
    QComboBox, QSpinBox, QScrollArea, QSizePolicy, QMessageBox,
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QPixmap

from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure

from core.analysis import (
    activity_compliance_stats, activity_level_distribution, activity_ranking,
    ai_compliance_stats, ai_indicator_ranking, ai_usage_ranking,
    activity_overview_cards, ai_overview_cards,
)
from core.charts import (
    chart_activity_donut, chart_activity_level_dist, chart_activity_ranking,
    chart_ai_donut, chart_ai_indicator_ranking, chart_ai_usage_ranking,
)


class Worker(QThread):
    """后台计算线程"""
    done = pyqtSignal(dict)   # 计算结果
    error = pyqtSignal(str)

    def __init__(self, data_type, data, cfg):
        super().__init__()
        self.data_type = data_type  # "activity" or "ai"
        self.data = data
        self.cfg = cfg

    def run(self):
        try:
            result = {}
            if self.data_type == "activity":
                df_merged = self.data["df"]
                threshold = self.cfg.get("activity_threshold", 8)
                highlight = self.cfg.get("highlight_levels", ["未认证", "已过期"])

                result["overview"] = activity_overview_cards(df_merged, threshold, highlight_levels=highlight)
                result["donut_stats"] = activity_compliance_stats(df_merged, threshold)
                result["level_dist"] = activity_level_distribution(df_merged, threshold)
                n = self.cfg.get("rank_n", 10)
                result["rank_top"] = activity_ranking(df_merged, n=n, top=True, threshold=threshold)
                result["rank_bottom"] = activity_ranking(df_merged, n=n, top=False, threshold=threshold)
                result["threshold"] = threshold

            elif self.data_type == "ai":
                df_filtered = self.data["df"]
                cfg = self.cfg

                result["overview"] = ai_overview_cards(df_filtered, cfg)
                result["donut_stats"] = ai_compliance_stats(df_filtered, cfg)
                result["indicator_rank"] = ai_indicator_ranking(df_filtered, cfg)
                n = cfg.get("rank_n", 10)
                result["rank_top"] = ai_usage_ranking(df_filtered, n=n, top=True, cfg=cfg)
                result["rank_bottom"] = ai_usage_ranking(df_filtered, n=n, top=False, cfg=cfg)
                result["cfg"] = cfg

            result["timestamp"] = datetime.now().strftime("%H:%M:%S")
            self.done.emit(result)
        except Exception as e:
            self.error.emit(str(e))


class StatCard(QLabel):
    """数字统计卡片"""
    def __init__(self, title, value="", parent=None):
        super().__init__(parent)
        self._title = title
        self._value = value
        self.setAlignment(Qt.AlignCenter)
        self.setMinimumSize(120, 70)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setStyleSheet("""
            QLabel {
                background-color: #F0F4F8;
                border: 1px solid #D6E4F0;
                border-radius: 6px;
                padding: 8px;
            }
        """)
        self._update_text()

    def set_value(self, value):
        self._value = str(value)
        self._update_text()

    def _update_text(self):
        self.setText(f'<div style="font-size:11px; color:#666;">{self._title}</div>'
                     f'<div style="font-size:18px; font-weight:bold; color:#1F4E79;">{self._value}</div>')


class AnalysisTab(QWidget):
    """可视化数据分析 Tab"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        self._rank_top = True  # True=TOP, False=BOTTOM
        self._cached_result = {}
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        # ── 操作栏 ──
        bar = QHBoxLayout()

        bar.addWidget(QLabel("数据来源:"))
        self.combo_source = QComboBox()
        self.combo_source.addItems(["活跃天数", "大模型使用"])
        self.combo_source.setFixedWidth(150)
        bar.addWidget(self.combo_source)

        self.btn_refresh = QPushButton("🔄 刷新图表")
        self.btn_refresh.setFixedHeight(32)
        self.btn_refresh.setStyleSheet("""
            QPushButton { background-color: #4472C4; color: white; border-radius: 4px;
                          font-weight: bold; padding: 0 16px; }
            QPushButton:hover { background-color: #2F5496; }
        """)
        self.btn_refresh.clicked.connect(self._on_refresh)
        bar.addWidget(self.btn_refresh)

        self.btn_export = QPushButton("💾 导出图片")
        self.btn_export.setFixedHeight(32)
        self.btn_export.setStyleSheet("""
            QPushButton { background-color: #70AD47; color: white; border-radius: 4px;
                          font-weight: bold; padding: 0 16px; }
            QPushButton:hover { background-color: #548235; }
        """)
        self.btn_export.clicked.connect(self._on_export)
        bar.addWidget(self.btn_export)

        bar.addStretch()

        self.label_time = QLabel("")
        self.label_time.setStyleSheet("color: #888; font-size: 11px;")
        bar.addWidget(self.label_time)
        layout.addLayout(bar)

        # ── 概览卡片区 ──
        cards_layout = QHBoxLayout()
        cards_layout.setSpacing(12)
        self.card1 = StatCard("总人数")
        self.card2 = StatCard("达标人数")
        self.card3 = StatCard("未达标人数")
        self.card4 = StatCard("目标人员")
        self.card5 = StatCard("人均使用量")
        for c in [self.card1, self.card2, self.card3, self.card4, self.card5]:
            cards_layout.addWidget(c)
        layout.addLayout(cards_layout)

        # ── 排行切换 + 人数 ──
        rank_bar = QHBoxLayout()
        rank_bar.addWidget(QLabel("排行:"))
        self.btn_top = QPushButton("TOP")
        self.btn_top.setFixedHeight(28)
        self.btn_top.setCheckable(True)
        self.btn_top.setChecked(True)
        self.btn_top.setStyleSheet(self._rank_btn_style(True))
        self.btn_top.clicked.connect(lambda: self._set_rank_mode(True))
        rank_bar.addWidget(self.btn_top)

        self.btn_bottom = QPushButton("BOTTOM")
        self.btn_bottom.setFixedHeight(28)
        self.btn_bottom.setCheckable(True)
        self.btn_bottom.setChecked(False)
        self.btn_bottom.setStyleSheet(self._rank_btn_style(False))
        self.btn_bottom.clicked.connect(lambda: self._set_rank_mode(False))
        rank_bar.addWidget(self.btn_bottom)

        rank_bar.addWidget(QLabel("人数:"))
        self.spin_n = QSpinBox()
        self.spin_n.setRange(5, 50)
        self.spin_n.setValue(10)
        self.spin_n.setFixedWidth(60)
        rank_bar.addWidget(self.spin_n)

        rank_bar.addStretch()
        layout.addLayout(rank_bar)

        # ── 图表滚动区 ──
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("QScrollArea { border: none; }")

        self._chart_container = QWidget()
        self._chart_layout = QVBoxLayout(self._chart_container)
        self._chart_layout.setSpacing(20)
        self._chart_layout.setAlignment(Qt.AlignTop)

        # 占位提示
        self._placeholder = QLabel("请先在 Tab1 / Tab2 中处理数据，然后点击「刷新图表」")
        self._placeholder.setAlignment(Qt.AlignCenter)
        self._placeholder.setStyleSheet("color: #999; font-size: 14px; padding: 40px;")
        self._chart_layout.addWidget(self._placeholder)

        scroll.setWidget(self._chart_container)
        layout.addWidget(scroll, stretch=1)

    @staticmethod
    def _rank_btn_style(active):
        if active:
            return ("QPushButton { background-color: #4472C4; color: white; border-radius: 3px; "
                    "font-weight: bold; padding: 0 12px; border: none; }")
        return ("QPushButton { background-color: #E8E8E8; color: #555; border-radius: 3px; "
                "padding: 0 12px; border: none; } "
                "QPushButton:hover { background-color: #D0D0D0; }")

    def _set_rank_mode(self, is_top):
        self._rank_top = is_top
        self.btn_top.setChecked(is_top)
        self.btn_bottom.setChecked(not is_top)
        self.btn_top.setStyleSheet(self._rank_btn_style(is_top))
        self.btn_bottom.setStyleSheet(self._rank_btn_style(not is_top))
        # 如果有缓存结果，重新渲染排行图
        if self._cached_result:
            self._render_rank_chart()

    def _get_data(self):
        """从主窗口获取缓存数据"""
        main = self.window()
        if not hasattr(main, '_inactive_result') and not hasattr(main, '_noncompliant_result'):
            return None, None

        source = self.combo_source.currentText()
        if source == "活跃天数":
            data = getattr(main, '_inactive_result', None)
            return "activity", data
        else:
            data = getattr(main, '_noncompliant_result', None)
            return "ai", data

    def _on_refresh(self):
        data_type, data = self._get_data()
        if data is None:
            QMessageBox.warning(self, "提示", "请先在对应 Tab 中处理数据后再刷新图表")
            return

        # 构建 cfg
        if data_type == "activity":
            cfg = data.get("cfg", {})
            cfg["rank_n"] = self.spin_n.value()
        else:
            cfg = data.get("cfg", {})
            cfg["rank_n"] = self.spin_n.value()

        self.btn_refresh.setEnabled(False)
        self._worker = Worker(data_type, data, cfg)
        self._worker.done.connect(self._on_result)
        self._worker.error.connect(self._on_error)
        self._worker.start()

    def _on_result(self, result):
        self.btn_refresh.setEnabled(True)
        self._cached_result = result
        self.label_time.setText(f"数据时间: {result.get('timestamp', '')}")
        self._render_all()

    def _on_error(self, err):
        self.btn_refresh.setEnabled(True)
        QMessageBox.critical(self, "错误", f"计算失败: {err}")

    def _render_all(self):
        r = self._cached_result
        if not r:
            return

        # 更新概览卡片
        ov = r.get("overview", {})
        self.card1.set_value(ov.get("总人数", "-"))
        self.card2.set_value(f'{ov.get("达标人数", "-")} ({ov.get("达标率", "-")}%)')
        self.card3.set_value(f'{ov.get("未达标人数", "-")} ({ov.get("未达标率", "-")}%)')
        self.card4.set_value(ov.get("目标人员", "-"))
        self.card5.set_value(ov.get("人均使用量", "-"))

        # 清空旧图表
        self._clear_charts()

        # 判断数据类型
        source = self.combo_source.currentText()

        if source == "活跃天数":
            # A1: 饼图
            fig1 = chart_activity_donut(r["donut_stats"])
            self._add_chart(fig1)
            # A2: 堆叠柱状图
            fig2 = chart_activity_level_dist(r["level_dist"])
            self._add_chart(fig2)
            # A3: 排行
            self._render_rank_chart()
        else:
            # B1: 饼图
            fig1 = chart_ai_donut(r["donut_stats"])
            self._add_chart(fig1)
            # B2: 指标排行
            cfg = r.get("cfg", {})
            fig2 = chart_ai_indicator_ranking(
                r["indicator_rank"],
                normal_threshold=cfg.get("normal_indicator_threshold", 3),
                code_threshold=cfg.get("code_completion_threshold", 10),
            )
            self._add_chart(fig2)
            # B3: 使用量排行
            self._render_rank_chart()

    def _render_rank_chart(self):
        """渲染/更新排行图"""
        r = self._cached_result
        if not r:
            return
        source = self.combo_source.currentText()
        rank_key = "rank_top" if self._rank_top else "rank_bottom"
        df_rank = r.get(rank_key)

        if df_rank is None or len(df_rank) == 0:
            return

        # 删除旧的排行图（最后一个 chart widget）
        if hasattr(self, '_rank_canvas') and self._rank_canvas is not None:
            self._rank_canvas.setParent(None)
            self._rank_canvas = None

        if source == "活跃天数":
            fig = chart_activity_ranking(df_rank, threshold=r.get("threshold", 8))
        else:
            fig = chart_ai_usage_ranking(df_rank)

        self._rank_canvas = self._make_canvas(fig)
        self._chart_layout.addWidget(self._rank_canvas)

    def _add_chart(self, fig):
        """添加一个 matplotlib 图表到布局"""
        canvas = self._make_canvas(fig)
        self._chart_layout.addWidget(canvas)

    def _make_canvas(self, fig):
        canvas = FigureCanvas(fig)
        canvas.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        canvas.setMinimumHeight(int(fig.get_size_inches()[1] * 100))
        return canvas

    def _clear_charts(self):
        """清空所有图表"""
        while self._chart_layout.count():
            item = self._chart_layout.takeAt(0)
            w = item.widget()
            if w:
                w.setParent(None)
        self._rank_canvas = None
        self._placeholder = None

    def _on_export(self):
        """导出当前所有图表为 PNG"""
        if not self._cached_result:
            QMessageBox.warning(self, "提示", "请先刷新图表")
            return

        from PyQt5.QtWidgets import QFileDialog
        source = self.combo_source.currentText()
        default_name = f"数据分析_{source}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"

        path, _ = QFileDialog.getSaveFileName(
            self, "导出图片", default_name, "PNG (*.png);;All Files (*)"
        )
        if not path:
            return

        # 收集所有 FigureCanvas，拼成一张图
        canvases = []
        for i in range(self._chart_layout.count()):
            w = self._chart_layout.itemAt(i).widget()
            if isinstance(w, FigureCanvas):
                canvases.append(w)

        if not canvases:
            return

        # 拼接所有图表为一张大图
        try:
            import matplotlib.pyplot as plt
            from matplotlib.gridspec import GridSpec

            total_height = sum(c.figure.get_size_inches()[1] for c in canvases)
            max_width = max(c.figure.get_size_inches()[0] for c in canvases)

            fig_export, axes = plt.subplots(
                len(canvases), 1,
                figsize=(max_width, total_height),
            )
            if len(canvases) == 1:
                axes = [axes]

            for ax, canvas in zip(axes, canvases):
                # 从 FigureCanvas 中提取图像数据
                buf = io.BytesIO()
                canvas.figure.savefig(buf, format='png', dpi=DPI, bbox_inches='tight',
                                      facecolor=canvas.figure.get_facecolor())
                buf.seek(0)
                img = plt.imread(buf)
                ax.imshow(img)
                ax.axis('off')

            fig_export.tight_layout(pad=0.5)
            # 去掉所有空白
            fig_export.savefig(path, dpi=DPI, bbox_inches='tight',
                               facecolor='white', edgecolor='none')
            plt.close(fig_export)

            QMessageBox.information(self, "完成", f"图表已导出：\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"导出失败: {e}")


from core.charts import DPI
