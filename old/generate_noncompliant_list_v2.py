#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
研发工程师大模型活跃未达标人员清单 — 自动生成脚本 v3
匹配策略：姓名唯一匹配 -> 姓名+编码前后缀（重名范围内）-> 待人工确认
依赖安装：pip install openpyxl pandas
"""

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
import sys

# ╔════════════════════════════════════════════════════════════╗
# ║                 【配置区域】请根据实际修改                   ║
# ╚════════════════════════════════════════════════════════════╝

# ---------- 文件路径 ----------
A_TABLE_PATH  = "./data/a.xlsx"   # 研发工程师人员表路径
B_TABLE_PATH  = "./data/b.xlsx"   # 大模型使用活跃概况表路径
OUTPUT_PATH   = "AI大模型活使用次数不足人员清单260609.xlsx"  # 输出文件路径

# ---------- a表 列名配置 ----------
A_SHEET_NAME  = "Sheet1"     # a表工作表名（如不确定可先打开Excel查看底部标签）
A_CODE_COL    = "人力编码"    # 人力编码所在列名
A_NAME_COL    = "人员姓名"    # 人员姓名所在列名
A_DEPT_COL    = "部门"        # 部门所在列名
A_LEVEL_COL   = "工程师等级"  # 工程师等级所在列名

# ---------- b表 列名配置 ----------
B_SHEET_NAME  = "用户使用清单"     # b表工作表名
B_MSSID_COL   = "MSSID"      # MSSID 所在列名（格式如 71****28@AB）
B_NAME_COL    = "姓名"        # b表原有姓名列名

# ---------- 指标配置 ----------
# ⚠️ 请将下方列表替换为 b表 中 19 个常规指标的实际列名
# 这些指标的阈值：使用次数 < 3 算未达标
NORMAL_INDICATORS = [
    "CodeFree活跃天数","编程助手使用次数","编程问答使用次数","代码注释使用次数","代码解释使用次数",
    "代码优化使用次数","智能编程使用次数","单元测试使用次数","行内编辑使用次数","CodeFree CLI使用次数",
    "测试助手使用次数","安全助手使用次数","度量助手使用次数","前端代码工程助手使用次数","后端代码工程助手使用次数",
    "文档助手使用次数","流水线助手使用次数","代码评审助手使用次数","智能问答使用次数","需求文档助手使用次数",
    "工作项助手使用次数"
]

# 1 个特殊指标（代码补全功能）：使用次数 < 10 算未达标
CODE_COMPLETION_INDICATOR = "代码补全使用次数"  # ⚠️ 替换为实际列名

# ---------- 筛选模式 ----------
# "AND": 19个常规指标全部 < 3 且 代码补全 < 10 → 未达标（与 Excel 多列筛选一致）
# "OR" : 19个常规指标中任一个 < 3 且 代码补全 < 10 → 未达标（更宽松）
FILTER_MODE = "AND"

EXPIRED_LEVELS = ["未认证", "已过期"]
CODE_COMPLETION_THRESHOLD = 10
NORMAL_INDICATOR_THRESHOLD = 3


# ╔════════════════════════════════════════════════════════════╗
# ║                    辅助函数                                ║
# ╚════════════════════════════════════════════════════════════╝

def extract_code_pattern(mssid_value):
    """
    从脱敏MSSID提取可见前缀和后缀
    '71****28@AB' -> ('71', '28')
    '12345678@CD' -> ('12345678', '')
    """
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
    s = s.replace(" ", "").replace("\u3000", "")
    return s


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


def get_yellow_filled_rows(wb, sheet_name):
    """识别工作表中黄色填充行（1-based行号，不含表头）"""
    ws = wb[sheet_name]
    yellow_rows = set()
    yellow_rgbs = {
        "FFFFFF00", "FFFFEB9C", "FFFFC000",
        "FFFFFFC0", "FFFFCC00", "FFFFD966", "FFFFF2CC",
    }
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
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


def check_required_cols(df, cols, label="列"):
    missing = [c for c in cols if c not in df.columns]
    if missing:
        print(f"\n  错误：以下{label}在数据中未找到：")
        for c in missing:
            print(f"    - {c}")
        print(f"\n  当前可用列名：")
        for c in df.columns:
            print(f"    - {c}")
        return False
    return True


# ╔════════════════════════════════════════════════════════════╗
# ║                        主流程                              ║
# ╚════════════════════════════════════════════════════════════╝

def main():
    print("=" * 70)
    print("   研发工程师大模型活跃未达标人员清单 - 自动生成工具 v3")
    print("=" * 70)

    # ── Step 0: 文件检查 ──
    for path, name in [(A_TABLE_PATH, "a表"), (B_TABLE_PATH, "b表")]:
        if not os.path.exists(path):
            print(f"\n  错误：文件不存在 -> {path}")
            sys.exit(1)
    print(f"\n  文件确认：")
    print(f"    a表 -> {os.path.abspath(A_TABLE_PATH)}")
    print(f"    b表 -> {os.path.abspath(B_TABLE_PATH)}")

    # ── Step 1: 读取 a表 ──
    print(f"\n[Step 1/5] 读取 a表...")
    wb_a = openpyxl.load_workbook(A_TABLE_PATH)
    df_a = pd.read_excel(A_TABLE_PATH, sheet_name=A_SHEET_NAME)
    yellow_rows = get_yellow_filled_rows(wb_a, A_SHEET_NAME)
    print(f"    数据行数：{len(df_a)}，黄色填充（目标人员）：{len(yellow_rows)} 行")

    df_a["_is_target"] = df_a.index.map(lambda i: (i + 2) in yellow_rows)

    if not check_required_cols(df_a, [A_CODE_COL, A_NAME_COL, A_DEPT_COL, A_LEVEL_COL], "a表列"):
        sys.exit(1)

    # 构建 a表 人员列表 + 姓名索引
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

    # 姓名索引：姓名 -> [person, ...]
    name_index = {}
    for p in persons:
        name_index.setdefault(p["name"], []).append(p)

    # 统计重名
    dup_names = {n: len(ps) for n, ps in name_index.items() if len(ps) > 1}
    if dup_names:
        print(f"    重名人员：{len(dup_names)} 个姓名存在重复")
        for n, cnt in list(dup_names.items())[:10]:
            codes = [p["code"] for p in name_index[n]]
            print(f"      {n}: {cnt}人 (编码: {', '.join(codes)})")
    print(f"    人员总数：{len(persons)}")

    # ── Step 2: 读取 b表 ──
    print(f"\n[Step 2/5] 读取 b表...")
    df_b = pd.read_excel(B_TABLE_PATH, sheet_name=B_SHEET_NAME)
    print(f"    数据行数：{len(df_b)}，列数：{len(df_b.columns)}")

    if B_MSSID_COL not in df_b.columns:
        print(f"\n  错误：b表中未找到 '{B_MSSID_COL}' 列")
        check_required_cols(df_b, [B_MSSID_COL], "b表列")
        sys.exit(1)

    has_b_name = B_NAME_COL in df_b.columns
    if not has_b_name:
        print(f"    注意：b表无 '{B_NAME_COL}' 列，所有行将无法匹配")

    # ── Step 3: 两级匹配 ──
    print(f"\n[Step 3/5] 两级匹配（姓名唯一 -> 姓名+编码前后缀）...")

    df_b["_match"]       = ""
    df_b[A_NAME_COL]     = ""
    df_b[A_DEPT_COL]     = ""
    df_b[A_LEVEL_COL]    = ""
    df_b["_is_target"]   = False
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
            # b表无姓名 或 姓名在a表中不存在 -> 未匹配
            b_name_raw = row.get(B_NAME_COL, "")
            unmatched_log.append(
                f"    行{idx+2}: {b_name_raw} | MSSID={mssid_val} | "
                f"{'无姓名' if not b_name else '姓名在a表中不存在'}")
            stats["unmatched"] += 1
            match_method = "未匹配"

        else:
            candidates = name_index[b_name]

            if len(candidates) == 1:
                # ====== 第一级：姓名唯一 -> 直接命中 ======
                match_person = candidates[0]
                match_method = "姓名唯一匹配"
                stats["name_only"] += 1

            else:
                # ====== 第二级：姓名重复 -> 编码前后缀辅助 ======
                if vprefix or vsuffix:
                    filtered = [p for p in candidates
                                if code_matches(p["code"], vprefix, vsuffix)]
                    if len(filtered) == 1:
                        match_person = filtered[0]
                        match_method = "姓名+编码前后缀匹配"
                        stats["name_code"] += 1
                    elif len(filtered) > 1:
                        codes_str = ", ".join(p["code"] for p in filtered)
                        ambiguous_log.append(
                            f"    行{idx+2}: {row.get(B_NAME_COL,'')} | "
                            f"MSSID={mssid_val} | 候选=[{codes_str}]")
                        stats["ambiguous"] += 1
                        match_method = "待人工确认"
                    else:
                        # 编码前后缀排除了所有重名候选人
                        all_codes = ", ".join(p["code"] for p in candidates)
                        unmatched_log.append(
                            f"    行{idx+2}: {row.get(B_NAME_COL,'')} | "
                            f"MSSID={mssid_val} | "
                            f"姓名匹配但编码不匹配 (a表编码:[{all_codes}])")
                        stats["unmatched"] += 1
                        match_method = "姓名匹配但编码不匹配"
                else:
                    # 姓名重复但无编码信息辅助
                    all_codes = ", ".join(p["code"] for p in candidates)
                    ambiguous_log.append(
                        f"    行{idx+2}: {row.get(B_NAME_COL,'')} | "
                        f"MSSID={mssid_val} | "
                        f"姓名重复({len(candidates)}人)无编码辅助 "
                        f"(a表编码:[{all_codes}])")
                    stats["ambiguous"] += 1
                    match_method = "待人工确认(无编码)"

        # 回填信息
        if match_person:
            df_b.at[idx, A_NAME_COL]     = match_person["name_raw"]
            df_b.at[idx, A_DEPT_COL]     = match_person["dept"]
            df_b.at[idx, A_LEVEL_COL]    = match_person["level"]
            df_b.at[idx, "_is_target"]   = match_person["target"]
            df_b.at[idx, "_need_yellow"] = match_person["need_yellow"]
            df_b.at[idx, "_match"]       = match_method
        else:
            df_b.at[idx, "_match"] = match_method

    # 打印匹配统计
    print(f"\n    匹配统计：")
    print(f"      姓名唯一匹配：          {stats['name_only']} 条")
    print(f"      姓名+编码前后缀匹配：   {stats['name_code']} 条")
    print(f"      待人工确认：            {stats['ambiguous']} 条")
    print(f"      未匹配：                {stats['unmatched']} 条")

    if ambiguous_log:
        print(f"\n    待人工确认（共{len(ambiguous_log)}条，最多20条）：")
        for line in ambiguous_log[:20]:
            print(line)

    if unmatched_log:
        print(f"\n    未匹配（共{len(unmatched_log)}条，最多15条）：")
        for line in unmatched_log[:15]:
            print(line)

    # ── Step 4: 筛除未匹配行 ──
    success_methods = ["姓名唯一匹配", "姓名+编码前后缀匹配"]
    df_filtered = df_b[df_b["_match"].isin(success_methods)].copy().reset_index(drop=True)
    removed = len(df_b) - len(df_filtered)
    print(f"\n[Step 4/5] 筛除未匹配行：移除 {removed} 条，剩余 {len(df_filtered)} 条")

    # ── Step 5: 指标筛选 ──
    print(f"\n[Step 5/5] 指标筛选（模式：{FILTER_MODE}）...")

    all_ind_cols = NORMAL_INDICATORS + [CODE_COMPLETION_INDICATOR]
    if not check_required_cols(df_filtered, all_ind_cols, "指标列"):
        sys.exit(1)

    print(f"\n    常规指标 < {NORMAL_INDICATOR_THRESHOLD} 的人数统计：")
    for col in NORMAL_INDICATORS:
        cnt = (df_filtered[col].apply(safe_int) < NORMAL_INDICATOR_THRESHOLD).sum()
        print(f"      {col}: {cnt} 人")

    code_below = (df_filtered[CODE_COMPLETION_INDICATOR].apply(safe_int)
                  < CODE_COMPLETION_THRESHOLD).sum()
    print(f"\n    代码补全 < {CODE_COMPLETION_THRESHOLD} 的人数：{code_below} 人")

    def is_non_compliant(row):
        if safe_int(row[CODE_COMPLETION_INDICATOR]) >= CODE_COMPLETION_THRESHOLD:
            return False
        if FILTER_MODE == "AND":
            return all(safe_int(row[c]) < NORMAL_INDICATOR_THRESHOLD
                       for c in NORMAL_INDICATORS)
        else:
            return any(safe_int(row[c]) < NORMAL_INDICATOR_THRESHOLD
                       for c in NORMAL_INDICATORS)

    df_filtered["_non_compliant"] = df_filtered.apply(is_non_compliant, axis=1)
    df_result = df_filtered[df_filtered["_non_compliant"] == True].copy()
    df_result = df_result.reset_index(drop=True)
    compliant = (df_filtered["_non_compliant"] == False).sum()
    print(f"\n    达标：{compliant} 人 | 未达标：{len(df_result)} 人（将输出）")

    # ── 生成 Excel ──
    print(f"\n  正在生成 Excel 文件...")

    helper_cols = {"_match", "_is_target", "_need_yellow", "_non_compliant",
                   A_NAME_COL, A_DEPT_COL, A_LEVEL_COL}
    output_cols = [A_NAME_COL, A_DEPT_COL, A_LEVEL_COL]
    for col in df_b.columns:
        if col not in helper_cols:
            output_cols.append(col)
    output_cols = [c for c in output_cols if c in df_result.columns]
    df_out = df_result[output_cols].reset_index(drop=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "活跃未达标人员清单"

    YELLOW_FILL  = PatternFill(start_color="FFFF00", end_color="FFFF00",
                               fill_type="solid")
    HEADER_FILL  = PatternFill(start_color="4472C4", end_color="4472C4",
                               fill_type="solid")
    HEADER_FONT  = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    NORMAL_FONT  = Font(name="微软雅黑", size=10)
    BORDER = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT   = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # 写表头
    for ci, col_name in enumerate(df_out.columns, 1):
        cell = ws.cell(row=1, column=ci, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER

    # 写数据行
    for ri, (orig_idx, row_data) in enumerate(df_result.iterrows()):
        excel_row = ri + 2
        need_yellow = row_data["_need_yellow"]
        for ci, col_name in enumerate(df_out.columns, 1):
            val = row_data.get(col_name, "")
            if pd.isna(val):
                val = ""
            cell = ws.cell(row=excel_row, column=ci, value=val)
            cell.font = NORMAL_FONT
            cell.border = BORDER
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

    # 冻结首行 + 自动筛选
    ws.freeze_panes = "A2"
    last_col = get_column_letter(len(df_out.columns))
    ws.auto_filter.ref = f"A1:{last_col}{ws.max_row}"

    wb.save(OUTPUT_PATH)

    # ── 汇总输出 ──
    yellow_count = int(df_result["_need_yellow"].sum())
    print(f"\n{'=' * 70}")
    print(f"  处理完成！")
    print(f"{'=' * 70}")
    print(f"  输出文件：{OUTPUT_PATH}")
    print(f"  未达标总人数：{len(df_out)}")
    print(f"  黄色标记（目标人员-未认证/已过期）：{yellow_count} 人")
    print(f"{'=' * 70}")
    print(f"\n  数据流汇总：")
    print(f"    a表总人数          {len(df_a)}")
    print(f"    a表目标人员        {int(df_a['_is_target'].sum())}")
    print(f"    b表总记录          {len(df_b)}")
    print(f"    匹配成功          {stats['name_only'] + stats['name_code']}")
    print(f"      其中-姓名唯一   {stats['name_only']}")
    print(f"      其中-姓名+编码  {stats['name_code']}")
    print(f"    待人工确认        {stats['ambiguous']}")
    print(f"    未匹配            {stats['unmatched']}")
    print(f"    指标筛选-达标     {int(compliant)}")
    print(f"    指标筛选-未达标   {len(df_out)}  <- 最终输出")


if __name__ == "__main__":
    main()
