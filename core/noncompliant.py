"""
大模型使用未达标人员清单 — 核心逻辑
从 generate_noncompliant_list_v2.py 抽离的纯函数
"""

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from core.excel_style import THIN_BORDER, clean_id, fuzzy_match_col


# ==================== 默认配置 ====================
DEFAULT_CONFIG = {
    "a_sheet_name": "Sheet1",
    "a_code_col": "人力编码",
    "a_name_col": "人员姓名",
    "a_dept_col": "部门",
    "a_level_col": "工程师等级",
    "b_sheet_name": "用户使用清单",
    "b_mssid_col": "MSSID",
    "b_name_col": "姓名",
    "normal_indicators": [
        "CodeFree活跃天数", "编程助手使用次数", "编程问答使用次数", "代码注释使用次数", "代码解释使用次数",
        "代码优化使用次数", "智能编程使用次数", "单元测试使用次数", "行内编辑使用次数", "CodeFree CLI使用次数",
        "测试助手使用次数", "安全助手使用次数", "度量助手使用次数", "前端代码工程助手使用次数", "后端代码工程助手使用次数",
        "文档助手使用次数", "流水线助手使用次数", "代码评审助手使用次数", "智能问答使用次数", "需求文档助手使用次数",
        "工作项助手使用次数",
    ],
    "code_completion_indicator": "代码补全使用次数",
    "filter_mode": "AND",
    "expired_levels": ["未认证", "已过期"],
    "code_completion_threshold": 10,
    "normal_indicator_threshold": 3,
    "output_sheet_name": "活跃未达标人员清单",
}


# ==================== 辅助函数 ====================

def extract_code_pattern(mssid_value):
    """从脱敏MSSID提取可见前缀和后缀"""
    if pd.isna(mssid_value) or mssid_value is None:
        return None, None
    s = str(mssid_value).strip()
    s = s.split("@")[0] if "@" in s else s
    star_pos = s.find("*")
    if star_pos == -1:
        return s, ""
    last_star = s.rfind("*")
    return s[:star_pos], s[last_star + 1:]


def code_matches(code, vprefix, vsuffix):
    """检查完整编码是否匹配可见前缀和后缀"""
    code = str(code).strip()
    if vprefix and not code.startswith(vprefix):
        return False
    if vsuffix and not code.endswith(vsuffix):
        return False
    return True


def normalize_name(name):
    """姓名标准化：去空格"""
    if pd.isna(name) or name is None:
        return ""
    s = str(name).strip()
    return s.replace(" ", "").replace("\u3000", "")


def safe_int(value):
    """安全转为整数"""
    if pd.isna(value) or value is None:
        return 0
    s = str(value).strip().replace(",", "").replace(" ", "").replace("\uff0c", "")
    if s in ("", "-", "#N/A", "#REF!", "#VALUE!", "None"):
        return 0
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return 0


def _actual_data_rows(ws, max_threshold=10000):
    """计算工作表实际有数据的行数（排除仅含格式的空行）。
    从下往上扫描，但为了性能先用二分法快速定位。
    """
    # openpyxl 的 max_row 有时可超过 1048576，需要限制
    upper = min(ws.max_row, 1048576)
    if upper <= 2:
        return upper
    
    # 快速路径：如果 upper 很大（>1000），用二分法粗定位
    if upper > 1000:
        lo, hi = 2, upper
        while lo < hi:
            mid = (lo + hi + 1) // 2
            # 检查 mid 行是否有数据
            has_val = any(ws.cell(row=mid, column=c).value is not None
                         for c in range(1, ws.max_column + 1))
            if has_val:
                lo = mid
            else:
                hi = mid - 1
            # 安全阀
            if hi - lo > 100000:
                break
        return lo
    
    # 小文件直接反向扫描
    for r in range(upper, 1, -1):
        has_value = any(ws.cell(row=r, column=c).value is not None
                        for c in range(1, ws.max_column + 1))
        if has_value:
            return r
    return 1


def get_yellow_filled_rows(wb, sheet_name, data_rows=None):
    """识别工作表中黄色填充行（1-based行号，不含表头）。
    data_rows: 实际数据行数（不含表头），用于限制扫描范围。
    如果不传，使用 _actual_data_rows 自动检测。
    """
    ws = wb[sheet_name]
    yellow_rows = set()
    yellow_rgbs = {
        "FFFFFF00", "FFFFEB9C", "FFFFC000",
        "FFFFFFC0", "FFFFCC00", "FFFFD966", "FFFFF2CC",
    }
    scan_end = (data_rows + 1) if data_rows else _actual_data_rows(ws)
    for row in ws.iter_rows(min_row=2, max_row=scan_end):
        row_num = row[0].row
        for cell in row:
            fill = cell.fill
            if not fill or not fill.fgColor:
                continue
            fc = fill.fgColor
            if fc.type == "rgb" and fc.rgb and fc.rgb.upper() in yellow_rgbs:
                yellow_rows.add(row_num)
                break
            if fc.theme is not None and fc.theme in (4, 5):
                yellow_rows.add(row_num)
                break
    return yellow_rows


# ==================== 主流程 ====================

def process(a_path, b_path, log_cb=None, cfg=None, b_skiprows=0):
    """
    完整处理流程
    返回 (df_result, df_out, stats)
    """
    cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    _log = log_cb or (lambda s: None)

    A_CODE_COL = cfg["a_code_col"]
    A_NAME_COL = cfg["a_name_col"]
    A_DEPT_COL = cfg["a_dept_col"]
    A_LEVEL_COL = cfg["a_level_col"]
    B_MSSID_COL = cfg["b_mssid_col"]
    B_NAME_COL = cfg["b_name_col"]
    A_SHEET_NAME = cfg["a_sheet_name"]
    B_SHEET_NAME = cfg["b_sheet_name"]
    EXPIRED_LEVELS = cfg["expired_levels"]
    NORMAL_INDICATORS = cfg["normal_indicators"]
    CODE_COMPLETION_INDICATOR = cfg["code_completion_indicator"]
    FILTER_MODE = cfg["filter_mode"]
    CODE_COMPLETION_THRESHOLD = cfg["code_completion_threshold"]
    NORMAL_INDICATOR_THRESHOLD = cfg["normal_indicator_threshold"]

    # Step 1: 读取 a表
    _log("读取 a表...")
    wb_a = openpyxl.load_workbook(a_path)
    df_a = pd.read_excel(a_path, sheet_name=A_SHEET_NAME)
    # 清理 a表空行（Excel 格式化可能导致百万空行）
    a_before = len(df_a)
    df_a = df_a[df_a[A_CODE_COL].notna() & (df_a[A_CODE_COL].astype(str).str.strip() != "")].copy()
    if len(df_a) < a_before:
        _log(f"  a表清理空行: {a_before} → {len(df_a)} 行")
    # 用 pandas 的实际行数限制 openpyxl 扫描范围，避免百万行格式化的文件
    a_data_rows = len(df_a)
    yellow_rows = get_yellow_filled_rows(wb_a, A_SHEET_NAME, data_rows=a_data_rows)
    _log(f"  a表: {len(df_a)} 行，黄色填充（目标人员）: {len(yellow_rows)} 行")

    df_a["_is_target"] = df_a.index.map(lambda i: (i + 2) in yellow_rows)

    # 构建人员列表 + 姓名索引
    persons = []
    for _, row in df_a.iterrows():
        code = str(row[A_CODE_COL]).strip() if pd.notna(row[A_CODE_COL]) else ""
        name = normalize_name(row[A_NAME_COL])
        if code and name:
            level_str = str(row[A_LEVEL_COL]).strip() if pd.notna(row[A_LEVEL_COL]) else ""
            persons.append({
                "code": code,
                "name": name,
                "name_raw": row[A_NAME_COL],
                "dept": row[A_DEPT_COL],
                "level": row[A_LEVEL_COL],
                "target": row["_is_target"],
                "need_yellow": row["_is_target"] and level_str in EXPIRED_LEVELS,
            })
    wb_a.close()

    name_index = {}
    for p in persons:
        name_index.setdefault(p["name"], []).append(p)

    dup_names = {n: len(ps) for n, ps in name_index.items() if len(ps) > 1}
    if dup_names:
        _log(f"  重名人员: {len(dup_names)} 个姓名存在重复")
    _log(f"  人员总数: {len(persons)}")

    # Step 2: 读取 b表
    _log("读取 b表...")
    df_b = pd.read_excel(b_path, sheet_name=B_SHEET_NAME, dtype=str, skiprows=b_skiprows)
    _log(f"  b表: {len(df_b)} 行，{len(df_b.columns)} 列")

    # 列名容错：模糊匹配
    for target_key, target_name in [("b_mssid_col", B_MSSID_COL), ("b_name_col", B_NAME_COL)]:
        matched, is_fuzzy = fuzzy_match_col(list(df_b.columns), target_name, _log)
        if matched and is_fuzzy:
            cfg[target_key] = matched
            # 更新局部变量
            if target_key == "b_mssid_col":
                B_MSSID_COL = matched
            else:
                B_NAME_COL = matched
        elif matched is None:
            raise KeyError(f"b表中未找到列 '{target_name}'，可用列: {list(df_b.columns)}")

    if B_MSSID_COL not in df_b.columns:
        raise KeyError(f"b表中未找到 '{B_MSSID_COL}' 列")

    has_b_name = B_NAME_COL in df_b.columns
    if not has_b_name:
        _log(f"  注意: b表无 '{B_NAME_COL}' 列，所有行将无法匹配")

    # Step 3: 两级匹配
    _log("开始两级匹配（姓名唯一 → 姓名+编码前后缀）...")

    df_b["_match"] = ""
    df_b[A_NAME_COL] = ""
    df_b[A_DEPT_COL] = ""
    df_b[A_LEVEL_COL] = ""
    df_b["_is_target"] = False
    df_b["_need_yellow"] = False

    stats = {"name_only": 0, "name_code": 0, "ambiguous": 0, "unmatched": 0}
    ambiguous_log = []
    unmatched_log = []

    for idx, row in df_b.iterrows():
        b_name = normalize_name(row.get(B_NAME_COL)) if has_b_name else ""
        mssid_val = row.get(B_MSSID_COL, "")
        vprefix, vsuffix = extract_code_pattern(mssid_val)
        match_person = None
        match_method = ""

        if not b_name or b_name not in name_index:
            b_name_raw = row.get(B_NAME_COL, "")
            unmatched_log.append(f"行{idx+2}: {b_name_raw} | MSSID={mssid_val}")
            stats["unmatched"] += 1
            match_method = "未匹配"
        else:
            candidates = name_index[b_name]

            if len(candidates) == 1:
                match_person = candidates[0]
                match_method = "姓名唯一匹配"
                stats["name_only"] += 1
            else:
                if vprefix or vsuffix:
                    filtered = [p for p in candidates if code_matches(p["code"], vprefix, vsuffix)]
                    if len(filtered) == 1:
                        match_person = filtered[0]
                        match_method = "姓名+编码前后缀匹配"
                        stats["name_code"] += 1
                    elif len(filtered) > 1:
                        codes_str = ", ".join(p["code"] for p in filtered)
                        ambiguous_log.append(f"行{idx+2}: {row.get(B_NAME_COL,'')} | MSSID={mssid_val} | 候选=[{codes_str}]")
                        stats["ambiguous"] += 1
                        match_method = "待人工确认"
                    else:
                        unmatched_log.append(f"行{idx+2}: {row.get(B_NAME_COL,'')} | MSSID={mssid_val} | 编码不匹配")
                        stats["unmatched"] += 1
                        match_method = "姓名匹配但编码不匹配"
                else:
                    all_codes = ", ".join(p["code"] for p in candidates)
                    ambiguous_log.append(f"行{idx+2}: {row.get(B_NAME_COL,'')} | MSSID={mssid_val} | 姓名{len(candidates)}人重复无编码辅助")
                    stats["ambiguous"] += 1
                    match_method = "待人工确认(无编码)"

        if match_person:
            df_b.at[idx, A_NAME_COL] = match_person["name_raw"]
            df_b.at[idx, A_DEPT_COL] = match_person["dept"]
            df_b.at[idx, A_LEVEL_COL] = match_person["level"]
            df_b.at[idx, "_is_target"] = match_person["target"]
            df_b.at[idx, "_need_yellow"] = match_person["need_yellow"]
            df_b.at[idx, "_match"] = match_method
        else:
            df_b.at[idx, "_match"] = match_method

    _log(f"  匹配统计:")
    _log(f"    姓名唯一匹配: {stats['name_only']} 条")
    _log(f"    姓名+编码前后缀匹配: {stats['name_code']} 条")
    _log(f"    待人工确认: {stats['ambiguous']} 条")
    _log(f"    未匹配: {stats['unmatched']} 条")

    # Step 4: 筛除未匹配行
    success_methods = ["姓名唯一匹配", "姓名+编码前后缀匹配"]
    df_filtered = df_b[df_b["_match"].isin(success_methods)].copy().reset_index(drop=True)
    _log(f"筛除未匹配行后剩余: {len(df_filtered)} 条")

    # Step 5: 指标筛选
    _log(f"指标筛选（模式: {FILTER_MODE}）...")

    # 指标列名容错：模糊匹配
    all_ind_cols = NORMAL_INDICATORS + [CODE_COMPLETION_INDICATOR]
    resolved_indicators = []
    unresolved = []
    for col_name in all_ind_cols:
        matched, is_fuzzy = fuzzy_match_col(list(df_filtered.columns), col_name, _log)
        if matched:
            resolved_indicators.append(matched)
        else:
            unresolved.append(col_name)

    if unresolved:
        _log(f"  以下指标列未找到: {unresolved}")
        raise KeyError(f"以下指标列未找到: {unresolved}，可用列: {list(df_filtered.columns)}")

    # 更新为实际列名
    resolved_normal = resolved_indicators[:-1]
    resolved_completion = resolved_indicators[-1]

    _log(f"  常规指标 < {NORMAL_INDICATOR_THRESHOLD} 人数统计:")
    for col in resolved_normal:
        cnt = (df_filtered[col].apply(safe_int) < NORMAL_INDICATOR_THRESHOLD).sum()
        _log(f"    {col}: {cnt} 人")

    code_below = (df_filtered[resolved_completion].apply(safe_int) < CODE_COMPLETION_THRESHOLD).sum()
    _log(f"  代码补全 < {CODE_COMPLETION_THRESHOLD}: {code_below} 人")

    def is_non_compliant(row):
        if safe_int(row[resolved_completion]) >= CODE_COMPLETION_THRESHOLD:
            return False
        if FILTER_MODE == "AND":
            return all(safe_int(row[c]) < NORMAL_INDICATOR_THRESHOLD for c in resolved_normal)
        else:
            return any(safe_int(row[c]) < NORMAL_INDICATOR_THRESHOLD for c in resolved_normal)

    df_filtered["_non_compliant"] = df_filtered.apply(is_non_compliant, axis=1)
    df_result = df_filtered[df_filtered["_non_compliant"] == True].copy().reset_index(drop=True)
    compliant = (df_filtered["_non_compliant"] == False).sum()
    _log(f"  达标: {compliant} 人 | 未达标: {len(df_result)} 人")

    # 整理输出列
    helper_cols = {"_match", "_is_target", "_need_yellow", "_non_compliant",
                   A_NAME_COL, A_DEPT_COL, A_LEVEL_COL}
    output_cols = [A_NAME_COL, A_DEPT_COL, A_LEVEL_COL]
    for col in df_b.columns:
        if col not in helper_cols:
            output_cols.append(col)
    output_cols = [c for c in output_cols if c in df_result.columns]
    df_out = df_result[output_cols].reset_index(drop=True)

    return df_result, df_out, stats, df_filtered


def write_output(df_result, df_out, output_path, log_cb=None, cfg=None):
    """写入 Excel 并美化格式"""
    cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    _log = log_cb or (lambda s: None)

    _log(f"正在写入: {output_path}")

    HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    HEADER_FONT_OBJ = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    NORMAL_FONT_OBJ = Font(name="微软雅黑", size=10)
    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = cfg["output_sheet_name"]

    # 表头
    for ci, col_name in enumerate(df_out.columns, 1):
        cell = ws.cell(row=1, column=ci, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT_OBJ
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    # 数据行
    for ri, (orig_idx, row_data) in enumerate(df_result.iterrows()):
        excel_row = ri + 2
        need_yellow = row_data["_need_yellow"]
        for ci, col_name in enumerate(df_out.columns, 1):
            val = row_data.get(col_name, "")
            if pd.isna(val):
                val = ""
            cell = ws.cell(row=excel_row, column=ci, value=val)
            cell.font = NORMAL_FONT_OBJ
            cell.border = THIN_BORDER
            cell.alignment = LEFT
            if need_yellow:
                cell.fill = YELLOW_FILL

    # 自动列宽
    for ci in range(1, len(df_out.columns) + 1):
        col_letter = get_column_letter(ci)
        max_len = len(str(ws.cell(row=1, column=ci).value or ""))
        for r in range(2, ws.max_row + 1):
            v = ws.cell(row=r, column=ci).value
            if v:
                cjk = sum(1 for ch in str(v) if "\u4e00" <= ch <= "\u9fff")
                length = len(str(v)) + cjk
                if length > max_len:
                    max_len = length
        ws.column_dimensions[col_letter].width = min(max_len + 3, 45)

    ws.freeze_panes = "A2"
    last_col = get_column_letter(len(df_out.columns))
    ws.auto_filter.ref = f"A1:{last_col}{ws.max_row}"

    wb.save(output_path)

    yellow_count = int(df_result["_need_yellow"].sum())
    _log(f"输出完成！未达标总人数: {len(df_out)}，黄色标记: {yellow_count} 人")
