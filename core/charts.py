"""
可视化数据分析 — matplotlib 图表绘制函数
每个函数接收分析结果 DataFrame，返回 matplotlib Figure 对象
"""

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import rcParams
import matplotlib.font_manager as fm

# ===== 中文字体配置 =====
def _setup_font():
    """配置 matplotlib 中文字体"""
    rcParams['axes.unicode_minus'] = False
    # 尝试按优先级设定字体
    for font_name in ['Microsoft YaHei', 'SimHei', 'WenQuanYi Micro Hei', 'Noto Sans CJK SC']:
        try:
            fp = fm.findfont(font_name)
            if fp and 'LastResort' not in fp:
                rcParams['font.sans-serif'] = [font_name] + rcParams['font.sans-serif']
                return
        except Exception:
            continue

_setup_font()

# ===== 配色常量 =====
COLOR_BLUE = '#4472C4'
COLOR_ORANGE = '#ED7D31'
COLOR_LIGHT_BLUE = '#8FAADC'
COLOR_LIGHT_ORANGE = '#F4B183'
COLOR_GRAY = '#A5A5A5'
COLOR_THRESHOLD = '#C00000'
COLOR_BG = '#FAFAFA'

DPI = 100


def chart_activity_donut(stats):
    """
    A1: 活跃天数达标占比 - 环形饼图
    stats: {"达标": int, "未达标": int, "总数": int, ...}
    """
    compliant = stats["达标"]
    non_compliant = stats["未达标"]
    total = stats["总数"]

    fig, ax = plt.subplots(figsize=(5, 4), facecolor=COLOR_BG)
    sizes = [compliant, non_compliant]
    labels = [f'达标\n{compliant}人 ({compliant/total*100:.1f}%)' if total else '达标\n0人',
              f'未达标\n{non_compliant}人 ({non_compliant/total*100:.1f}%)' if total else '未达标\n0人']
    colors = [COLOR_BLUE, COLOR_ORANGE]
    explode = (0.02, 0.02)

    wedges, texts = ax.pie(sizes, labels=None, colors=colors, startangle=90,
                           explode=explode, pctdistance=0.75,
                           wedgeprops=dict(width=0.4, edgecolor='white', linewidth=2))

    # 中心文字
    ax.text(0, 0.05, f'{total}', ha='center', va='center', fontsize=22, fontweight='bold', color='#333')
    ax.text(0, -0.12, '总人数', ha='center', va='center', fontsize=11, color='#666')

    # 图例
    ax.legend(wedges, labels, loc='lower center', ncol=2, fontsize=10,
              frameon=False, bbox_to_anchor=(0.5, -0.08))

    ax.set_title('活跃天数达标占比', fontsize=14, fontweight='bold', pad=15)
    fig.tight_layout()
    return fig


def chart_activity_level_dist(df_days, threshold=8):
    """
    A2: 活跃天数统计 - 柱状图（按时天数分组，达标/未达标着色）
    df_days: DataFrame 列 [活跃天数, 人数, 占比(%), 是否达标]
    """
    fig, ax = plt.subplots(figsize=(7, 4.5), facecolor=COLOR_BG)

    days = df_days['活跃天数'].tolist()
    counts = df_days['人数'].tolist()
    is_compliant = df_days['是否达标'].tolist()
    colors = [COLOR_BLUE if c else COLOR_ORANGE for c in is_compliant]

    x = range(len(days))
    bars = ax.bar(x, counts, color=colors, edgecolor='white', linewidth=0.5)

    # 柱顶人数标签
    for i, cnt in enumerate(counts):
        ax.text(i, cnt + 0.3, str(cnt), ha='center', va='bottom', fontsize=9, color='#333')

    # 阈值线
    if threshold in days:
        thresh_idx = days.index(threshold)
        ax.axvline(x=thresh_idx, color=COLOR_THRESHOLD, linestyle='--', linewidth=1.5, alpha=0.7)
        ax.text(thresh_idx, max(counts) * 1.05, f'达标线={threshold}',
                ha='center', fontsize=9, color=COLOR_THRESHOLD)
    elif len(days) > 0:
        # 阈值不在现有天数中，画在最近位置
        import numpy as np
        # 将阈值映射到 x 轴位置（连续坐标）
        # 找到阈值应该插入的位置
        insert_pos = 0
        for i, d in enumerate(days):
            if d < threshold:
                insert_pos = i + 0.5
            elif d == threshold:
                insert_pos = i
                break
        else:
            insert_pos = len(days) - 0.5
        ax.axvline(x=insert_pos, color=COLOR_THRESHOLD, linestyle='--', linewidth=1.5, alpha=0.7)
        ax.text(insert_pos, max(counts) * 1.05, f'达标线={threshold}',
                ha='center', fontsize=9, color=COLOR_THRESHOLD)

    ax.set_xticks(x)
    ax.set_xticklabels([str(d) for d in days], fontsize=9)
    ax.set_xlabel('活跃天数', fontsize=11)
    ax.set_ylabel('人数', fontsize=11)
    ax.set_title('活跃天数统计', fontsize=14, fontweight='bold', pad=12)
    # 图例
    from matplotlib.patches import Patch
    legend_elements = [Patch(facecolor=COLOR_BLUE, label='达标'),
                       Patch(facecolor=COLOR_ORANGE, label='未达标')]
    ax.legend(handles=legend_elements, loc='upper right', fontsize=10)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.set_facecolor(COLOR_BG)
    fig.tight_layout()
    return fig


def chart_activity_ranking(df_rank, threshold=8):
    """
    A3: 活跃天数排行 - 水平条形图
    df_rank: DataFrame 列 [姓名, 部门, 满足天数, 达标]
    """
    fig, ax = plt.subplots(figsize=(7, max(3, len(df_rank) * 0.5 + 1)), facecolor=COLOR_BG)

    labels = [f'{row["姓名"]}（{row["部门"]}）' if pd.notna(row["部门"]) else str(row["姓名"])
              for _, row in df_rank.iterrows()]
    values = df_rank['满足天数'].tolist()
    is_compliant = df_rank['达标'].tolist()
    colors = [COLOR_BLUE if c else COLOR_ORANGE for c in is_compliant]

    y_pos = range(len(labels) - 1, -1, -1)
    bars = ax.barh(y_pos, values, color=colors, edgecolor='white', linewidth=0.5, height=0.65)

    # 数值标签
    for i, (v, c) in enumerate(zip(values, is_compliant)):
        ax.text(v + 0.3, len(labels) - 1 - i, str(int(v)), va='center', fontsize=9, color='#333')

    # 阈值线
    ax.axvline(x=threshold, color=COLOR_THRESHOLD, linestyle='--', linewidth=1.5, alpha=0.7)
    ax.text(threshold, len(labels) - 0.3, f'阈值={threshold}', ha='center', va='bottom',
            fontsize=9, color=COLOR_THRESHOLD)

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=9)
    ax.set_xlabel('满足天数', fontsize=11)
    ax.set_title('活跃天数排行', fontsize=14, fontweight='bold', pad=12)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.set_facecolor(COLOR_BG)
    fig.tight_layout()
    return fig


def chart_ai_donut(stats):
    """
    B1: 大模型使用达标占比 - 环形饼图
    stats: {"达标": int, "未达标": int, "总数": int, ...}
    """
    compliant = stats["达标"]
    non_compliant = stats["未达标"]
    total = stats["总数"]

    fig, ax = plt.subplots(figsize=(5, 4), facecolor=COLOR_BG)
    sizes = [compliant, non_compliant]
    labels = [f'达标\n{compliant}人 ({compliant/total*100:.1f}%)' if total else '达标\n0人',
              f'未达标\n{non_compliant}人 ({non_compliant/total*100:.1f}%)' if total else '未达标\n0人']
    colors = [COLOR_BLUE, COLOR_ORANGE]
    explode = (0.02, 0.02)

    wedges, texts = ax.pie(sizes, labels=None, colors=colors, startangle=90,
                           explode=explode, pctdistance=0.75,
                           wedgeprops=dict(width=0.4, edgecolor='white', linewidth=2))

    ax.text(0, 0.05, f'{total}', ha='center', va='center', fontsize=22, fontweight='bold', color='#333')
    ax.text(0, -0.12, '总人数', ha='center', va='center', fontsize=11, color='#666')

    ax.legend(wedges, labels, loc='lower center', ncol=2, fontsize=10,
              frameon=False, bbox_to_anchor=(0.5, -0.08))

    ax.set_title('大模型使用达标占比', fontsize=14, fontweight='bold', pad=15)
    fig.tight_layout()
    return fig


def chart_ai_indicator_ranking(df_ind, normal_threshold=3, code_threshold=10):
    """
    B2: 大模型指标排行 - 水平条形图
    df_ind: DataFrame 列 [指标, 人均使用次数, 达标, 指标全名]
    """
    fig, ax = plt.subplots(figsize=(8, max(4, len(df_ind) * 0.42 + 1)), facecolor=COLOR_BG)

    labels = df_ind['指标'].tolist()
    values = df_ind['人均使用次数'].tolist()
    full_names = df_ind['指标全名'].tolist() if '指标全名' in df_ind.columns else labels
    is_compliant = df_ind['达标'].tolist()
    colors = [COLOR_BLUE if c else COLOR_ORANGE for c in is_compliant]

    y_pos = range(len(labels) - 1, -1, -1)
    bars = ax.barh(y_pos, values, color=colors, edgecolor='white', linewidth=0.5, height=0.6)

    # 数值标签
    for i, v in enumerate(values):
        ax.text(v + 0.1, len(labels) - 1 - i, f'{v:.1f}', va='center', fontsize=9, color='#333')

    # 阈值线（通用阈值）
    ax.axvline(x=normal_threshold, color=COLOR_THRESHOLD, linestyle='--', linewidth=1.5, alpha=0.5,
               label=f'常规阈值={normal_threshold}')

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=9)
    ax.set_xlabel('人均使用次数', fontsize=11)
    ax.set_title('大模型各指标人均使用排行', fontsize=14, fontweight='bold', pad=12)
    ax.legend(loc='lower right', fontsize=9)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.set_facecolor(COLOR_BG)
    fig.tight_layout()
    return fig


def chart_ai_usage_ranking(df_rank):
    """
    B3: 大模型使用量排行 - 水平条形图
    df_rank: DataFrame 列 [姓名, 部门, 总使用量, 达标]
    """
    fig, ax = plt.subplots(figsize=(7, max(3, len(df_rank) * 0.5 + 1)), facecolor=COLOR_BG)

    labels = [f'{row["姓名"]}（{row["部门"]}）' if pd.notna(row["部门"]) else str(row["姓名"])
              for _, row in df_rank.iterrows()]
    values = df_rank['总使用量'].tolist()
    is_compliant = df_rank['达标'].tolist()
    colors = [COLOR_BLUE if c else COLOR_ORANGE for c in is_compliant]

    y_pos = range(len(labels) - 1, -1, -1)
    bars = ax.barh(y_pos, values, color=colors, edgecolor='white', linewidth=0.5, height=0.65)

    for i, v in enumerate(values):
        ax.text(v + 0.5, len(labels) - 1 - i, str(int(v)), va='center', fontsize=9, color='#333')

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=9)
    ax.set_xlabel('总使用量', fontsize=11)
    ax.set_title('大模型使用量排行', fontsize=14, fontweight='bold', pad=12)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.set_facecolor(COLOR_BG)
    fig.tight_layout()
    return fig


# import for df_rank
import pandas as pd
