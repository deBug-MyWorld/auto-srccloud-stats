"""
活跃天数未达标人员清单 — 核心逻辑
从 generate_inactive_list.py 抽离的纯函数
"""

import pandas as pd
from openpyxl import load_workbook
from core.excel_style import (
    HEADER_FILL, HEADER_FONT, SUBTITLE_FONT, DATA_FONT,
    YELLOW_FILL, ORANGE_FILL, RED_FONT,
    THIN_BORDER, CENTER_ALIGN, LEFT_ALIGN, WRAP_ALIGN,
    auto_col_width, clean_id, fuzzy_match_col,
)


# ==================== 默认配置 ====================
DEFAULT_CONFIG = {
    "a_col_id": "人力编码",
    "a_col_name": "人员姓名",
    "a_col_dept": "部门",
    "a_col_level": "工程师等级",
    "c_col_mssid": "MSSID",
    "c_col_name_ori": "姓名",
    "highlight_levels": ["未认证", "已过期"],
    "activity_threshold": 8,
    "output_sheet_name": "未达标人员清单",
    "unmatched_sheet_name": "未匹配原因分析",
}


def analyze_unmatched(df_a, df_c, log_cb=None, cfg=None):
    """
    双向分析未匹配原因
    返回 {summary, c_detail, a_detail}
    """
    cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    _log = log_cb or (lambda s: None)

    A_COL_ID = cfg["a_col_id"]
    A_COL_NAME = cfg["a_col_name"]
    A_COL_DEPT = cfg["a_col_dept"]
    A_COL_LEVEL = cfg["a_col_level"]
    C_COL_MSSID = cfg["c_col_mssid"]
    C_COL_NAME_ORI = cfg["c_col_name_ori"]
    HIGHLIGHT_LEVELS = cfg["highlight_levels"]

    _log("开始分析未匹配原因...")

    a_ids = {x for x in clean_id(df_a[A_COL_ID]) if x}
    c_mssids = {x for x in clean_id(df_c[C_COL_MSSID]) if x}

    a_strip = {str(x).lstrip("0") or "0" for x in a_ids if x}
    c_strip = {str(x).lstrip("0") or "0" for x in c_mssids if x}

    # 方向一: c → a
    c_not_in_a = sorted(c_mssids - a_ids)
    rows_c = []
    for mssid in c_not_in_a:
        reason = "c表MSSID在a表人力编码中不存在"
        ms = str(mssid).lstrip("0") or "0"
        if ms in a_strip:
            reason = f"疑似编码格式不一致（前导零差异）：c表='{mssid}'"
        if mssid in a_strip:
            reason = "疑似编码格式不一致（前导零差异）：a表中存在去掉前导零后匹配的记录"
        mask = clean_id(df_c[C_COL_MSSID]) == mssid
        c_name = df_c.loc[mask, C_COL_NAME_ORI].iloc[0] if mask.sum() > 0 else ""
        rows_c.append({"MSSID": mssid, "c表姓名": c_name, "未匹配原因": reason})
    df_c_detail = pd.DataFrame(rows_c)

    _log(f"  c→a：{len(c_not_in_a)} 个MSSID在a表中找不到")

    # 方向二: a → c
    a_not_in_c = sorted(a_ids - c_mssids)
    df_a_clean = df_a.copy()
    df_a_clean["_cid"] = clean_id(df_a[A_COL_ID])
    rows_a = []
    for aid in a_not_in_c:
        reason = "a表人员在c表活动数据中无任何记录"
        a_s = str(aid).lstrip("0") or "0"
        if a_s in c_strip:
            reason = f"疑似编码格式不一致（前导零差异）：a表='{aid}'"
        if aid in c_strip:
            reason = "疑似编码格式不一致（前导零差异）：c表中存在去掉前导零后匹配的记录"
        row = df_a_clean[df_a_clean["_cid"] == aid]
        rows_a.append({
            A_COL_ID: aid,
            A_COL_NAME: row[A_COL_NAME].values[0] if len(row) > 0 else "",
            A_COL_DEPT: row[A_COL_DEPT].values[0] if len(row) > 0 else "",
            A_COL_LEVEL: row[A_COL_LEVEL].values[0] if len(row) > 0 else "",
            "未匹配原因": reason,
        })
    df_a_detail = pd.DataFrame(rows_a)
    df_a_detail["是否目标人员"] = df_a_detail[A_COL_LEVEL].isin(
        HIGHLIGHT_LEVELS
    ).map({True: "⚠ 是", False: "否"})

    target_count = (df_a_detail["是否目标人员"] == "⚠ 是").sum()
    _log(f"  a→c：{len(a_not_in_c)} 个人员无活动记录，其中目标人员 {target_count} 条")

    # 汇总
    matched = len(a_ids & c_mssids)
    summary = pd.DataFrame({
        "统计项": [
            "a表有效人力编码数", "c表有效MSSID数", "双向匹配成功数",
            "c→a 未匹配数（c表MSSID在a表中不存在）",
            "a→c 未匹配数（a表人员在c表中无活动记录）",
            "匹配率（a表视角）", "匹配率（c表视角）",
        ],
        "数值": [
            len(a_ids), len(c_mssids), matched,
            len(c_not_in_a), len(a_not_in_c),
            f"{matched / len(a_ids) * 100:.1f}%" if a_ids else "N/A",
            f"{matched / len(c_mssids) * 100:.1f}%" if c_mssids else "N/A",
        ],
    })

    _log(f"  匹配 {matched}/{len(a_ids)}(a表) | {matched}/{len(c_mssids)}(c表)")

    return {
        "summary": summary,
        "c_detail": df_c_detail,
        "a_detail": df_a_detail,
    }


def _resolve_columns(df_c, cfg, log_cb=None):
    """对 c表做列名模糊匹配，自动纠正配置中的列名"""
    _log = log_cb or (lambda s: None)
    resolved = dict(cfg)

    col_keys = ["c_col_mssid", "c_col_name_ori"]
    for key in col_keys:
        target = cfg.get(key, "")
        matched, is_fuzzy = fuzzy_match_col(list(df_c.columns), target, _log)
        if matched and is_fuzzy:
            resolved[key] = matched
        elif matched is None:
            _log(f"  ❌ 未找到列 '{target}'，可用列: {list(df_c.columns)}")
            raise KeyError(f"c表中未找到列 '{target}'，可用列: {list(df_c.columns)}")

    return resolved


def process(df_a, df_c, log_cb=None, cfg=None):
    """
    完整处理流程：关联 → 过滤 → 筛选 → 排序
    返回 (final_df, hl_mask, analysis)
    """
    cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    _log = log_cb or (lambda s: None)

    # 清理 a表空行（Excel 格式化可能导致百万空行）
    A_COL_ID = cfg["a_col_id"]
    before = len(df_a)
    df_a = df_a[df_a[A_COL_ID].notna() & (df_a[A_COL_ID].astype(str).str.strip() != "")].copy()
    if len(df_a) < before:
        _log(f"  a表清理空行: {before} → {len(df_a)} 行")

    # 列名容错：模糊匹配
    cfg = _resolve_columns(df_c, cfg, _log)

    A_COL_ID = cfg["a_col_id"]
    A_COL_NAME = cfg["a_col_name"]
    A_COL_DEPT = cfg["a_col_dept"]
    A_COL_LEVEL = cfg["a_col_level"]
    C_COL_MSSID = cfg["c_col_mssid"]
    HIGHLIGHT_LEVELS = cfg["highlight_levels"]
    ACTIVITY_THRESHOLD = cfg["activity_threshold"]

    # 1. 未匹配分析
    analysis = analyze_unmatched(df_a, df_c, _log, cfg)

    # 2. 关联两表
    _log("正在关联两表...")
    a_c = df_a.copy()
    a_c["_cid"] = clean_id(df_a[A_COL_ID])
    c_c = df_c.copy()
    c_c["_cmid"] = clean_id(df_c[C_COL_MSSID])
    sub = a_c[["_cid", A_COL_NAME, A_COL_DEPT, A_COL_LEVEL]].drop_duplicates("_cid")
    merged = pd.merge(c_c, sub, how="left", left_on="_cmid", right_on="_cid")
    merged.drop(columns=["_cid", "_cmid"], inplace=True)
    m = merged[A_COL_NAME].notna().sum()
    u = merged[A_COL_NAME].isna().sum()
    _log(f"  匹配成功: {m} 条 | 未匹配: {u} 条")

    # 3. 过滤未匹配
    valid = merged.dropna(subset=[A_COL_NAME]).copy()
    _log(f"  过滤未匹配行后剩余: {len(valid)} 条")

    # 4. 筛选满足天数 < 阈值
    col = "满足天数"
    if col not in valid.columns:
        hits = [c for c in valid.columns if "天数" in str(c)]
        if hits:
            col = hits[0]
            _log(f"  自动匹配到天数列: '{col}'")
        else:
            raise KeyError("在数据中找不到'满足天数'相关列，请检查列名配置")
    valid[col] = pd.to_numeric(valid[col], errors="coerce")
    before = len(valid)
    filtered = valid[valid[col] < ACTIVITY_THRESHOLD].copy()
    _log(f"  筛选满足天数 < {ACTIVITY_THRESHOLD}: {before} → {len(filtered)} 条")

    # 5. 高亮标记
    hl_mask = filtered[A_COL_LEVEL].isin(HIGHLIGHT_LEVELS)
    _log(f"  需标黄行数（{HIGHLIGHT_LEVELS}）: {hl_mask.sum()}")

    # 6. 列重排
    new_cols = [A_COL_NAME, A_COL_DEPT, A_COL_LEVEL]
    other_cols = [c for c in filtered.columns if c not in new_cols]
    final = filtered[new_cols + other_cols].reset_index(drop=True)

    return final, hl_mask, analysis, valid


def write_output(final_df, hl_mask, analysis, output_path, log_cb=None, cfg=None):
    """写入 Excel 并美化格式"""
    cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    _log = log_cb or (lambda s: None)
    sn = cfg["output_sheet_name"]
    usn = cfg["unmatched_sheet_name"]

    _log(f"正在写入: {output_path}")

    with pd.ExcelWriter(output_path, engine="openpyxl") as w:
        final_df.to_excel(w, index=False, sheet_name=sn)

        analysis["summary"].to_excel(w, index=False, sheet_name=usn, startrow=0)
        ws2 = w.sheets[usn]

        cd = analysis["c_detail"]
        r1 = len(analysis["summary"]) + 3
        ws2.cell(row=r1, column=1, value=f"【方向一】c→a 未匹配明细（共 {len(cd)} 条）")
        if len(cd) > 0:
            cd.to_excel(w, index=False, sheet_name=usn, startrow=r1 + 1)

        ad = analysis["a_detail"]
        r2 = r1 + 1 + len(cd) + 3
        ws2.cell(row=r2, column=1, value=f"【方向二】a→c 未匹配明细（共 {len(ad)} 条）")
        if len(ad) > 0:
            ad.to_excel(w, index=False, sheet_name=usn, startrow=r2 + 1)

    # 美化
    wb = load_workbook(output_path)
    _fmt_data(wb[sn], hl_mask)
    _fmt_analysis(wb[usn])
    wb.save(output_path)

    _log(f"输出完成！Sheet1 '{sn}': {len(final_df)} 条 | Sheet2 '{usn}': 未匹配分析")


def _fmt_data(ws, hl_mask):
    """美化 Sheet1：蓝色表头 + 黄色标高 + 冻结 + 筛选"""
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = THIN_BORDER

    for r in range(2, ws.max_row + 1):
        hl = hl_mask.iloc[r - 2] if r - 2 < len(hl_mask) else False
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.font = DATA_FONT
            cell.alignment = LEFT_ALIGN
            cell.border = THIN_BORDER
            if hl:
                cell.fill = YELLOW_FILL

    auto_col_width(ws, max_width=40)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _fmt_analysis(ws):
    """美化 Sheet2：汇总区 + 小标题 + 数据区 + 目标人员标橙"""
    for r in range(1, ws.max_row + 1):
        ca = ws.cell(r, 1)
        cb = ws.cell(r, 2)

        if ca.value and isinstance(ca.value, str) and str(ca.value).startswith("【"):
            ca.font = SUBTITLE_FONT
            continue

        is_hdr = (
            ca.value is not None
            and cb.value is not None
            and r > 1
            and ws.cell(r - 1, 2).value is None
        )
        if is_hdr:
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if cell.value is not None:
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.alignment = CENTER_ALIGN
                    cell.border = THIN_BORDER
            for rr in range(r + 1, ws.max_row + 1):
                na = ws.cell(rr, 1)
                if na.value and isinstance(na.value, str) and str(na.value).startswith("【"):
                    break
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(rr, c)
                    if cell.value is not None:
                        cell.font = DATA_FONT
                        cell.alignment = WRAP_ALIGN
                        cell.border = THIN_BORDER

        if r <= 2 and ca.value == "统计项":
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if cell.value is not None:
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.border = THIN_BORDER

        for c in range(1, ws.max_column + 1):
            if ws.cell(r, c).value == "⚠ 是":
                for cc in range(1, ws.max_column + 1):
                    ws.cell(r, cc).fill = ORANGE_FILL
                    ws.cell(r, cc).font = RED_FONT

    auto_col_width(ws, max_width=55)
