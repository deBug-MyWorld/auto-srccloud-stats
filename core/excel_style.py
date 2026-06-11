"""
公用 Excel 样式 & 工具函数
"""

from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ==================== 样式常量 ====================
THIN_SIDE = Side(style="thin", color="000000")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
SUBTITLE_FONT = Font(name="微软雅黑", bold=True, color="C00000", size=12)
DATA_FONT = Font(name="微软雅黑", size=10)
YELLOW_FILL = PatternFill("solid", fgColor="FFFF00")
ORANGE_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FONT = Font(name="微软雅黑", size=10, color="C00000", bold=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")
LEFT_ALIGN = Alignment(horizontal="left", vertical="center")
WRAP_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)


def auto_col_width(ws, max_col=None, max_width=50, max_row=None):
    """根据内容自动调整列宽（中文字符按2个宽度计算）"""
    max_col = max_col or ws.max_column
    scan_rows = max_row or ws.max_row
    # 保护：如果 max_row 看起来离谱（超过 10 万），尝试找实际数据末行
    if scan_rows > 100000:
        scan_rows = min(scan_rows, _find_data_end(ws, max_col))
    for c in range(1, max_col + 1):
        mx = 0
        for row in ws.iter_rows(min_col=c, max_col=c, max_row=scan_rows):
            for cell in row:
                if cell.value:
                    mx = max(mx, sum(2 if ord(ch) > 127 else 1 for ch in str(cell.value)))
        ws.column_dimensions[get_column_letter(c)].width = min(mx + 4, max_width)


def _find_data_end(ws, max_col=None, max_scan=10000):
    """从底部向上找有实际数据的最后一行，避免 max_row 返回百万级格式化空行"""
    mc = max_col or ws.max_column
    start_row = min(ws.max_row, 1048576)
    for r in range(start_row, 1, -1):
        has_value = any(ws.cell(row=r, column=c).value is not None
                        for c in range(1, mc + 1))
        if has_value:
            return r
        if start_row - r > max_scan:
            break
    return 1


def clean_id(series):
    """清洗编码：先填充 NaN → 转字符串 + 去首尾空格 + 过滤空值。
    返回一个全为字符串的 Series，NaN/None/空字符串统一为空字符串 ''。
    """
    # 先用 fillna 确保没有 NaN，再转 str
    s = series.fillna("").astype(str).str.strip()
    # 把 "nan"/"None" 等也视为空
    mask_empty = s.isin(["nan", "None", "none", "NaN", ""])
    s = s.where(~mask_empty, "")
    return s


# ==================== 容错工具 ====================

def normalize_col_name(name):
    """列名标准化：去空格、去下划线、去横线、转大写"""
    s = str(name).strip()
    for ch in (" ", "\u3000", "_", "-"):
        s = s.replace(ch, "")
    return s.upper()


def fuzzy_match_col(columns, target, log_cb=None):
    """
    在列名列表中模糊匹配目标列名。
    优先精确匹配，逐级放宽：标准化→去空格→包含→关键词前缀。
    返回 (实际列名, 是否模糊匹配)
    """
    _log = log_cb or (lambda s: None)

    # 1. 精确匹配
    if target in columns:
        return target, False

    # 2. 去首尾空格 + 忽略大小写
    target_strip = target.strip()
    for col in columns:
        if col.strip() == target_strip:
            _log(f"  ⚠ 列名 '{target}' → 自动匹配 '{col}'（忽略空格/大小写）")
            return col, True

    # 3. 标准化后匹配（去所有空格/下划线/横线 + 大写）
    target_norm = normalize_col_name(target)
    candidates = []
    for col in columns:
        if normalize_col_name(col) == target_norm:
            candidates.append(col)

    if len(candidates) == 1:
        _log(f"  ⚠ 列名 '{target}' → 自动匹配 '{candidates[0]}'（标准化匹配）")
        return candidates[0], True
    elif len(candidates) > 1:
        _log(f"  ⚠ 列名 '{target}' 多个标准化匹配: {candidates}，使用 '{candidates[0]}'")
        return candidates[0], True

    # 4. 去空格后的包含匹配（标准化target是标准化列名的子串，或反过来）
    for col in columns:
        col_norm = normalize_col_name(col)
        if target_norm and (target_norm in col_norm or col_norm in target_norm):
            _log(f"  ⚠ 列名 '{target}' → 自动匹配 '{col}'（包含匹配）")
            return col, True

    # 5. 关键词前缀匹配：把列名按大写字母/中文切词，检查是否包含target的各部分
    #    例如 "MISS ID" 切出 ["MISS","ID"]，target "MSSID" 切出 ["MSS","ID"]
    #    共有 "ID" → 匹配
    target_parts = _split_to_parts(target_norm)
    if target_parts:
        best_match = None
        best_overlap = 0
        for col in columns:
            col_parts = _split_to_parts(normalize_col_name(col))
            overlap = len(target_parts & col_parts)
            # 至少一半的关键词部分要匹配上
            if overlap >= max(len(target_parts) // 2, 1) and overlap > best_overlap:
                best_overlap = overlap
                best_match = col
        if best_match:
            _log(f"  ⚠ 列名 '{target}' → 自动匹配 '{best_match}'（关键词部分匹配）")
            return best_match, True

    return None, False


def _split_to_parts(name):
    """将标准化列名切分为有意义的片段集合。
    例如 'MSSID' → {'MSS','ID'} ; '编程助手使用次数' → {'编程','助手','使用','次数'}
    """
    import re
    # 按大写字母边界切英文：MSSID → M, SS, ID
    parts = set()
    # 英文部分：在大写字母前切
    en_parts = re.findall(r'[A-Z]+[a-z]*', name)
    for p in en_parts:
        if len(p) >= 2:
            parts.add(p)
    # 中文部分：每2-4个连续中文字
    cn_parts = re.findall(r'[\u4e00-\u9fff]{2,4}', name)
    for p in cn_parts:
        parts.add(p)
    return parts


def detect_header_row(file_path, max_scan=5, sheet_name=0):
    """
    检测表头所在行。
    只在 skiprows=0 的列名明显不像表头时才跳行（大量Unnamed或纯数字）。
    返回 skiprows 值。
    sheet_name: 传给 pd.read_excel 的 sheet_name，默认 0（第一个sheet）
    """
    import pandas as pd

    keywords = {
        "MSSID", "MISS", "姓名", "编码", "人力", "部门", "天数",
        "等级", "工程师", "CODE", "NAME", "ID", "DEPT",
        "活跃", "使用次数", "认证",
    }

    def _score_cols(cols):
        """给一组列名打分"""
        score = 0
        unnamed_count = 0
        for c in cols:
            s = str(c).strip()
            if not s or s.startswith("Unnamed"):
                unnamed_count += 1
                continue
            # 非纯数字
            if not s.replace(".", "").replace("-", "").isdigit():
                score += 2
            # 包含关键词
            sn = normalize_col_name(c)
            for kw in keywords:
                if normalize_col_name(kw) in sn:
                    score += 5
                    break
        # Unnamed 占比高 → 扣分
        if len(cols) > 0 and unnamed_count / len(cols) > 0.5:
            score -= 20
        return score

    # 先评估 skiprows=0
    try:
        df0 = pd.read_excel(file_path, dtype=str, skiprows=0, nrows=2, sheet_name=sheet_name)
        if len(df0) == 0:
            return 0
        cols0 = list(df0.columns)
        score0 = _score_cols(cols0)
    except Exception:
        return 0

    # 如果 skiprows=0 已经有明显关键词命中，直接用，不再检测
    # 这样避免正常文件的表头被误判
    if score0 >= 5:
        return 0

    # 逐行检查更好的表头
    best_row = 0
    best_score = score0

    for skip in range(1, max_scan):
        try:
            df = pd.read_excel(file_path, dtype=str, skiprows=skip, nrows=2, sheet_name=sheet_name)
            if len(df) == 0:
                break
            cols = list(df.columns)
            score = _score_cols(cols)

            if score > best_score + 3:  # 至少好 3 分才换
                best_score = score
                best_row = skip
        except Exception:
            break

    return best_row
