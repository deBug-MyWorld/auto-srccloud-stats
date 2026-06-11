"""
研发活跃度天数未达标人员清单生成脚本 (v3)
==========================================
修正：Border 样式定义方式

依赖安装：
  pip install pandas openpyxl
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path

# ============================================================
#  >>> 可配置区域 <<<
# ============================================================
FILE_A_PATH           = r"./data/a.xlsx"
FILE_C_PATH           = r"./data/c.xlsx"
OUTPUT_PATH           = r"./研发云活跃度天数未达标人员260609.xlsx"

A_COL_ID              = "人力编码"
A_COL_NAME            = "人员姓名"
A_COL_DEPT            = "部门"
A_COL_LEVEL           = "工程师等级"
C_COL_MSSID           = "MSSID"
C_COL_NAME_ORI        = "姓名"

HIGHLIGHT_LEVELS      = ["未认证", "已过期"]
ACTIVITY_THRESHOLD    = 8

OUTPUT_SHEET_NAME     = "未达标人员清单"
UNMATCHED_SHEET_NAME  = "未匹配原因分析"
# ============================================================


# ==================== 全局样式（只定义一次） ====================
# ✅ 关键修正：Side 对象必须单独创建，再传给 Border
THIN_SIDE   = Side(style="thin", color="000000")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FILL   = PatternFill("solid", fgColor="4472C4")
HEADER_FONT   = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
SUBTITLE_FONT = Font(name="微软雅黑", bold=True, color="C00000", size=12)
DATA_FONT     = Font(name="微软雅黑", size=10)
YELLOW_FILL   = PatternFill("solid", fgColor="FFFF00")
ORANGE_FILL   = PatternFill("solid", fgColor="FFF2CC")
RED_FONT      = Font(name="微软雅黑", size=10, color="C00000", bold=True)
CENTER_ALIGN  = Alignment(horizontal="center", vertical="center")
LEFT_ALIGN    = Alignment(horizontal="left", vertical="center")
WRAP_ALIGN    = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ==================== 工具函数 ====================

def clean_id(series):
    """清洗编码：转字符串 + 去首尾空格"""
    return series.astype(str).str.strip()


def auto_col_width(ws, max_col=None, max_width=50):
    """根据内容自动调整列宽（中文字符按2个宽度计算）"""
    max_col = max_col or ws.max_column
    for c in range(1, max_col + 1):
        mx = 0
        for row in ws.iter_rows(min_col=c, max_col=c, max_row=ws.max_row):
            for cell in row:
                if cell.value:
                    mx = max(mx, sum(2 if ord(ch) > 127 else 1 for ch in str(cell.value)))
        ws.column_dimensions[get_column_letter(c)].width = min(mx + 4, max_width)


# ==================== 读取 ====================

def read_source_files(file_a, file_c):
    print(f"📄 读取人员表: {file_a}")
    print(f"📄 读取活动数据表: {file_c}")
    df_a = pd.read_excel(file_a, dtype=str)
    df_c = pd.read_excel(file_c, dtype=str)
    print(f"✅ a 表: {len(df_a)} 行, 列: {list(df_a.columns)}")
    print(f"✅ c 表: {len(df_c)} 行, 列: {list(df_c.columns)}")
    return df_a, df_c


# ==================== 未匹配原因分析 ====================

def analyze_unmatched(df_a, df_c):
    """
    双向分析未匹配原因：
      方向一 (c→a)：c表MSSID在a表中找不到
      方向二 (a→c)：a表人员在c表中无活动记录
    自动检测前导零格式差异
    """
    print("\n" + "=" * 60)
    print("  🔍 开始分析未匹配原因")
    print("=" * 60)

    a_ids    = {x for x in clean_id(df_a[A_COL_ID])    if x not in ("nan", "")}
    c_mssids = {x for x in clean_id(df_c[C_COL_MSSID]) if x not in ("nan", "")}

    # 预计算去前导零后的集合（检测格式差异）
    a_strip = {x.lstrip("0") or "0" for x in a_ids}
    c_strip = {x.lstrip("0") or "0" for x in c_mssids}

    # ---- 方向一: c → a ----
    c_not_in_a = sorted(c_mssids - a_ids)
    rows_c = []
    for mssid in c_not_in_a:
        reason = "c表MSSID在a表人力编码中不存在"
        ms = mssid.lstrip("0") or "0"
        if ms in a_strip:
            reason = f"疑似编码格式不一致（前导零差异）：c表='{mssid}'"
        if mssid in a_strip:
            reason = "疑似编码格式不一致（前导零差异）：a表中存在去掉前导零后匹配的记录"
        mask = clean_id(df_c[C_COL_MSSID]) == mssid
        c_name = df_c.loc[mask, C_COL_NAME_ORI].iloc[0] if mask.sum() > 0 else ""
        rows_c.append({"MSSID": mssid, "c表姓名": c_name, "未匹配原因": reason})
    df_c_detail = pd.DataFrame(rows_c)

    print(f"\n  【方向一】c→a：c表中有 {len(c_not_in_a)} 个MSSID在a表中找不到")
    if len(c_not_in_a) > 0:
        for r, cnt in df_c_detail["未匹配原因"].value_counts().items():
            print(f"    ├─ {r}: {cnt} 条")

    # ---- 方向二: a → c ----
    a_not_in_c = sorted(a_ids - c_mssids)
    df_a_clean = df_a.copy()
    df_a_clean["_cid"] = clean_id(df_a[A_COL_ID])
    rows_a = []
    for aid in a_not_in_c:
        reason = "a表人员在c表活动数据中无任何记录"
        a_s = aid.lstrip("0") or "0"
        if a_s in c_strip:
            reason = f"疑似编码格式不一致（前导零差异）：a表='{aid}' 在c表中存在去掉前导零后匹配的记录"
        if aid in c_strip:
            reason = "疑似编码格式不一致（前导零差异）：c表中存在去掉前导零后匹配的记录"
        row = df_a_clean[df_a_clean["_cid"] == aid]
        rows_a.append({
            A_COL_ID: aid,
            A_COL_NAME: row[A_COL_NAME].values[0]  if len(row) > 0 else "",
            A_COL_DEPT: row[A_COL_DEPT].values[0]  if len(row) > 0 else "",
            A_COL_LEVEL: row[A_COL_LEVEL].values[0] if len(row) > 0 else "",
            "未匹配原因": reason,
        })
    df_a_detail = pd.DataFrame(rows_a)

    # 标记是否为目标人员
    df_a_detail["是否目标人员"] = df_a_detail[A_COL_LEVEL].isin(
        HIGHLIGHT_LEVELS
    ).map({True: "⚠ 是", False: "否"})

    print(f"\n  【方向二】a→c：a表中有 {len(a_not_in_c)} 个人员在c表中找不到")
    if len(a_not_in_c) > 0:
        for r, cnt in df_a_detail["未匹配原因"].value_counts().items():
            print(f"    ├─ {r}: {cnt} 条")
        tc = (df_a_detail["是否目标人员"] == "⚠ 是").sum()
        print(f"    ├─ 其中目标人员（{HIGHLIGHT_LEVELS}）: {tc} 条 ⚠ 重点排查！")

    # ---- 汇总 ----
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

    print(f"\n  【汇总】匹配 {matched}/{len(a_ids)}(a表) | {matched}/{len(c_mssids)}(c表)")
    print("=" * 60)

    return {
        "summary": summary,
        "c_detail": df_c_detail,
        "a_detail": df_a_detail,
    }


# ==================== 关联 & 过滤 ====================

def merge_and_fill(df_a, df_c):
    """用 pandas merge 实现 VLOOKUP"""
    print("\n🔗 正在关联两表（VLOOKUP）...")
    a_c = df_a.copy()
    a_c["_cid"] = clean_id(df_a[A_COL_ID])
    c_c = df_c.copy()
    c_c["_cmid"] = clean_id(df_c[C_COL_MSSID])
    sub = a_c[["_cid", A_COL_NAME, A_COL_DEPT, A_COL_LEVEL]].drop_duplicates("_cid")
    merged = pd.merge(c_c, sub, how="left", left_on="_cmid", right_on="_cid")
    merged.drop(columns=["_cid", "_cmid"], inplace=True)
    m = merged[A_COL_NAME].notna().sum()
    u = merged[A_COL_NAME].isna().sum()
    print(f"   匹配成功: {m} 条 | 未匹配: {u} 条")
    return merged


def filter_valid(df):
    """过滤掉 VLOOKUP 未匹配的行"""
    before = len(df)
    df = df.dropna(subset=[A_COL_NAME]).copy()
    print(f"\n🧹 过滤未匹配行: {before} → {len(df)}（移除 {before - len(df)} 条）")
    return df


def filter_by_activity(df):
    """筛选满足天数 < 阈值"""
    before = len(df)
    col = "满足天数"
    if col not in df.columns:
        hits = [c for c in df.columns if "天数" in str(c)]
        if hits:
            col = hits[0]
            print(f"   ⚠ 自动匹配到列: '{col}'")
        else:
            raise KeyError("在 c 表中找不到'满足天数'相关列，请检查列名配置")
    df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df[df[col] < ACTIVITY_THRESHOLD].copy()
    print(f"\n⏱ 筛选满足天数 < {ACTIVITY_THRESHOLD}: {before} → {len(df)}（移除 {before - len(df)} 条）")
    return df


def get_highlight_mask(df):
    """获取需要标黄的行掩码"""
    mask = df[A_COL_LEVEL].isin(HIGHLIGHT_LEVELS)
    print(f"\n🏷 需标黄行数（{HIGHLIGHT_LEVELS}）: {mask.sum()}")
    return mask


def reorder_columns(df):
    """把名称/部门/等级放到最前面"""
    new_cols = [A_COL_NAME, A_COL_DEPT, A_COL_LEVEL]
    other_cols = [c for c in df.columns if c not in new_cols]
    return df[new_cols + other_cols]


# ==================== Excel 输出 ====================

def write_to_excel(df, hl_mask, analysis, output_path, sn, usn):
    """写入两个 Sheet 并美化格式"""
    print(f"\n💾 写入: {output_path}")

    with pd.ExcelWriter(output_path, engine="openpyxl") as w:
        # Sheet1: 未达标人员清单
        df.to_excel(w, index=False, sheet_name=sn)

        # Sheet2: 汇总 + 两段明细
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

    print(f"✅ 完成！Sheet1 '{sn}': {len(df)} 条 | Sheet2 '{usn}': 未匹配分析")


def _fmt_data(ws, hl_mask):
    """美化 Sheet1：蓝色表头 + 黄色标高 + 冻结 + 筛选"""
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        cell.fill   = HEADER_FILL
        cell.font   = HEADER_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = THIN_BORDER       # ✅ 使用预定义的 Border 对象

    for r in range(2, ws.max_row + 1):
        hl = hl_mask.iloc[r - 2] if r - 2 < len(hl_mask) else False
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.font      = DATA_FONT
            cell.alignment = LEFT_ALIGN
            cell.border    = THIN_BORDER  # ✅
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

        # 小标题行
        if ca.value and isinstance(ca.value, str) and str(ca.value).startswith("【"):
            ca.font = SUBTITLE_FONT
            continue

        # 数据表头检测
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
                    cell.fill      = HEADER_FILL
                    cell.font      = HEADER_FONT
                    cell.alignment = CENTER_ALIGN
                    cell.border    = THIN_BORDER   # ✅
            # 数据行
            for rr in range(r + 1, ws.max_row + 1):
                na = ws.cell(rr, 1)
                if na.value and isinstance(na.value, str) and str(na.value).startswith("【"):
                    break
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(rr, c)
                    if cell.value is not None:
                        cell.font      = DATA_FONT
                        cell.alignment = WRAP_ALIGN
                        cell.border    = THIN_BORDER  # ✅

        # 汇总区表头
        if r <= 2 and ca.value == "统计项":
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if cell.value is not None:
                    cell.fill   = HEADER_FILL
                    cell.font   = HEADER_FONT
                    cell.border = THIN_BORDER        # ✅

        # 目标人员行标橙
        for c in range(1, ws.max_column + 1):
            if ws.cell(r, c).value == "⚠ 是":
                for cc in range(1, ws.max_column + 1):
                    ws.cell(r, cc).fill = ORANGE_FILL
                    ws.cell(r, cc).font = RED_FONT

    auto_col_width(ws, max_width=55)


# ==================== 主入口 ====================

def main():
    print("=" * 60)
    print("  研发活跃度天数未达标人员清单生成工具 v3")
    print("=" * 60)

    df_a, df_c = read_source_files(FILE_A_PATH, FILE_C_PATH)
    analysis   = analyze_unmatched(df_a, df_c)
    merged     = merge_and_fill(df_a, df_c)
    valid      = filter_valid(merged)
    filtered   = filter_by_activity(valid)
    hl         = get_highlight_mask(filtered)
    final      = reorder_columns(filtered).reset_index(drop=True)

    write_to_excel(
        final, hl, analysis, OUTPUT_PATH,
        OUTPUT_SHEET_NAME, UNMATCHED_SHEET_NAME,
    )

    print("\n" + "=" * 60)
    print("  🎉 全部处理完成！")
    print(f"  📂 输出文件: {Path(OUTPUT_PATH).resolve()}")
    print("=" * 60)


if __name__ == "__main__":
    main()
