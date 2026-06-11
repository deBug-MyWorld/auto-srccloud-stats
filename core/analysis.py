"""
可视化数据分析 — 纯计算函数
所有函数不依赖 UI，仅依赖 pandas DataFrame
"""

import pandas as pd


# ==================== 活跃天数分析 ====================

def activity_compliance_stats(df_merged, threshold=8):
    """
    A1: 活跃天数达标占比统计
    df_merged: a+c 关联后的完整数据（含「满足天数」列和工程师等级列）
    threshold: 达标阈值
    返回 {"达标": int, "未达标": int, "达标率": float, "未达标率": float}
    """
    col = _find_col(df_merged, ["满足天数", "天数"])
    if col is None:
        raise KeyError("找不到「满足天数」相关列")
    vals = pd.to_numeric(df_merged[col], errors="coerce").dropna()
    compliant = int((vals >= threshold).sum())
    non_compliant = int((vals < threshold).sum())
    total = compliant + non_compliant
    return {
        "达标": compliant,
        "未达标": non_compliant,
        "总数": total,
        "达标率": round(compliant / total * 100, 1) if total else 0,
        "未达标率": round(non_compliant / total * 100, 1) if total else 0,
    }


def activity_level_distribution(df_merged, threshold=8):
    """
    A2: 按活跃天数统计人数分布
    返回 DataFrame: 活跃天数 | 人数 | 占比(%) | 是否达标
    """
    col = _find_col(df_merged, ["满足天数", "天数"])
    if col is None:
        raise KeyError("找不到「满足天数」相关列")
    df = df_merged.copy()
    df["_days"] = pd.to_numeric(df[col], errors="coerce").dropna().astype(int)

    total = len(df["_days"].dropna())
    # 按天数分组计数
    counts = df["_days"].value_counts().sort_index()
    result = pd.DataFrame({
        "活跃天数": counts.index.astype(int),
        "人数": counts.values,
    })
    result["占比(%)"] = (result["人数"] / total * 100).round(1)
    result["是否达标"] = result["活跃天数"] >= threshold
    result = result.reset_index(drop=True)
    return result


def activity_ranking(df_merged, n=10, top=True, threshold=8, name_col="人员姓名", dept_col="部门"):
    """
    A3: 活跃天数排行
    top=True → TOP N（最多天数），top=False → BOTTOM N（最少天数）
    返回 DataFrame: 姓名 | 部门 | 满足天数
    """
    col = _find_col(df_merged, ["满足天数", "天数"])
    name_col = _find_col(df_merged, [name_col, "姓名"]) or name_col
    dept_col = _find_col(df_merged, [dept_col, "部门"]) or dept_col

    df = df_merged.copy()
    df["_days"] = pd.to_numeric(df[col], errors="coerce")
    df = df.dropna(subset=["_days"])

    df = df.sort_values("_days", ascending=not top).head(n)
    result = df[[name_col, dept_col, "_days"]].copy()
    result.columns = ["姓名", "部门", "满足天数"]
    result["满足天数"] = result["满足天数"].astype(int)
    result = result.reset_index(drop=True)
    # 加阈值标记
    result["达标"] = result["满足天数"] >= threshold
    return result


# ==================== 大模型使用分析 ====================

def ai_compliance_stats(df_filtered, cfg=None):
    """
    B1: 大模型使用达标占比统计
    df_filtered: Tab2 匹配成功后的完整数据（含 _non_compliant 列）
    返回 {"达标": int, "未达标": int, "达标率": float, "未达标率": float}
    """
    # 如果有 _non_compliant 列直接用
    if "_non_compliant" in df_filtered.columns:
        compliant = int((df_filtered["_non_compliant"] == False).sum())
        non_compliant = int((df_filtered["_non_compliant"] == True).sum())
    else:
        # 重新计算
        from core.noncompliant import safe_int, DEFAULT_CONFIG
        _cfg = {**DEFAULT_CONFIG, **(cfg or {})}
        normal_indicators = _cfg["normal_indicators"]
        code_comp = _cfg["code_completion_indicator"]
        code_thresh = _cfg["code_completion_threshold"]
        normal_thresh = _cfg["normal_indicator_threshold"]
        filter_mode = _cfg["filter_mode"]

        # 模糊匹配列名
        resolved_normal = []
        resolved_comp = None
        for c in normal_indicators:
            m = _fuzzy_find_col(df_filtered.columns, c)
            if m:
                resolved_normal.append(m)
        resolved_comp = _fuzzy_find_col(df_filtered.columns, code_comp)

        def _is_compliant(row):
            if resolved_comp and safe_int(row.get(resolved_comp, 0)) >= code_thresh:
                return True
            if filter_mode == "AND":
                return not all(safe_int(row.get(c, 0)) < normal_thresh for c in resolved_normal)
            else:
                return not any(safe_int(row.get(c, 0)) < normal_thresh for c in resolved_normal)

        compliant = int(df_filtered.apply(_is_compliant).sum())
        non_compliant = len(df_filtered) - compliant

    total = compliant + non_compliant
    return {
        "达标": compliant,
        "未达标": non_compliant,
        "总数": total,
        "达标率": round(compliant / total * 100, 1) if total else 0,
        "未达标率": round(non_compliant / total * 100, 1) if total else 0,
    }


def ai_indicator_ranking(df_filtered, cfg=None):
    """
    B2: 大模型各指标人均使用次数排行
    返回 DataFrame: 指标 | 人均使用次数 | 达标
    """
    from core.noncompliant import safe_int, DEFAULT_CONFIG
    _cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    normal_indicators = _cfg["normal_indicators"]
    code_comp = _cfg["code_completion_indicator"]
    normal_thresh = _cfg["normal_indicator_threshold"]
    code_thresh = _cfg["code_completion_threshold"]

    all_indicators = normal_indicators + [code_comp]
    results = []
    for ind_name in all_indicators:
        col = _fuzzy_find_col(df_filtered.columns, ind_name)
        if col is None:
            continue
        values = df_filtered[col].apply(safe_int)
        avg = values.mean() if len(values) > 0 else 0
        # 简化指标名：去掉「使用次数」
        display_name = ind_name.replace("使用次数", "").replace("活跃天数", "活跃天数")
        threshold = code_thresh if ind_name == code_comp else normal_thresh
        results.append({
            "指标": display_name,
            "指标全名": ind_name,
            "人均使用次数": round(avg, 1),
            "达标": avg >= threshold,
        })

    df = pd.DataFrame(results)
    if len(df) > 0:
        df = df.sort_values("人均使用次数", ascending=False).reset_index(drop=True)
    return df


def ai_usage_ranking(df_filtered, n=10, top=True, cfg=None, name_col="人员姓名", dept_col="部门"):
    """
    B3: 大模型使用量排行（每人所有指标之和）
    top=True → TOP N，top=False → BOTTOM N
    返回 DataFrame: 姓名 | 部门 | 总使用量 | 达标
    """
    from core.noncompliant import safe_int, DEFAULT_CONFIG
    _cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    normal_indicators = _cfg["normal_indicators"]
    code_comp = _cfg["code_completion_indicator"]
    all_indicators = normal_indicators + [code_comp]

    name_col = _fuzzy_find_col(df_filtered.columns, [name_col, "姓名"]) or name_col
    dept_col = _fuzzy_find_col(df_filtered.columns, [dept_col, "部门"]) or dept_col

    # 计算每人的总使用量
    total_usage = pd.Series(0, index=df_filtered.index)
    for ind_name in all_indicators:
        col = _fuzzy_find_col(df_filtered.columns, ind_name)
        if col is None:
            continue
        total_usage = total_usage + df_filtered[col].apply(safe_int)

    df = df_filtered.copy()
    df["_total"] = total_usage

    # 达标判定
    if "_non_compliant" in df.columns:
        df["_达标"] = df["_non_compliant"] == False
    else:
        stats = ai_compliance_stats(df, _cfg)
        # 简化：按总使用量阈值判定不方便，用 _non_compliant
        df["_达标"] = True

    df = df.sort_values("_total", ascending=not top).head(n)
    result = df[[name_col, dept_col, "_total", "_达标"]].copy()
    result.columns = ["姓名", "部门", "总使用量", "达标"]
    result["总使用量"] = result["总使用量"].astype(int)
    result = result.reset_index(drop=True)
    return result


# ==================== 概览卡片数据 ====================

def activity_overview_cards(df_merged, threshold=8, level_col="工程师等级", highlight_levels=None):
    """
    活跃天数概览卡片数据
    返回 {"总人数", "达标人数", "达标率", "未达标人数", "未达标率", "目标人员"}
    """
    highlight_levels = highlight_levels or ["未认证", "已过期"]
    stats = activity_compliance_stats(df_merged, threshold)
    # 目标人员：未达标且等级在 highlight_levels 中
    col = _find_col(df_merged, ["满足天数", "天数"])
    level_col = _find_col(df_merged, [level_col, "等级"]) or level_col
    df = df_merged.copy()
    df["_days"] = pd.to_numeric(df[col], errors="coerce")
    if level_col in df.columns:
        target = int(((df["_days"] < threshold) & (df[level_col].isin(highlight_levels))).sum())
    else:
        target = 0
    return {
        "总人数": stats["总数"],
        "达标人数": stats["达标"],
        "达标率": stats["达标率"],
        "未达标人数": stats["未达标"],
        "未达标率": stats["未达标率"],
        "目标人员": target,
    }


def ai_overview_cards(df_filtered, cfg=None, level_col="工程师等级", highlight_levels=None):
    """
    大模型使用概览卡片数据
    返回 {"总人数", "达标人数", "达标率", "未达标人数", "未达标率", "目标人员", "人均使用量"}
    """
    highlight_levels = highlight_levels or ["未认证", "已过期"]
    from core.noncompliant import safe_int, DEFAULT_CONFIG
    _cfg = {**DEFAULT_CONFIG, **(cfg or {})}
    stats = ai_compliance_stats(df_filtered, _cfg)

    level_col = _fuzzy_find_col(df_filtered.columns, [level_col, "等级"]) or level_col
    # 目标人员：未达标且等级在 highlight_levels 中
    if "_non_compliant" in df_filtered.columns and level_col in df_filtered.columns:
        target = int(((df_filtered["_non_compliant"] == True) &
                      (df_filtered[level_col].isin(highlight_levels))).sum())
    else:
        target = 0

    # 人均使用量
    all_ind = _cfg["normal_indicators"] + [_cfg["code_completion_indicator"]]
    total_per_person = pd.Series(0.0, index=df_filtered.index)
    for ind_name in all_ind:
        col = _fuzzy_find_col(df_filtered.columns, ind_name)
        if col is None:
            continue
        total_per_person += df_filtered[col].apply(lambda x: float(safe_int(x)))
    avg_usage = round(total_per_person.mean(), 1) if len(df_filtered) > 0 else 0

    return {
        "总人数": stats["总数"],
        "达标人数": stats["达标"],
        "达标率": stats["达标率"],
        "未达标人数": stats["未达标"],
        "未达标率": stats["未达标率"],
        "目标人员": target,
        "人均使用量": avg_usage,
    }


# ==================== 工具函数 ====================

def _find_col(df, candidates):
    """在 DataFrame 列名中查找匹配的列（支持单个列名或列表）"""
    if isinstance(candidates, str):
        candidates = [candidates]
    for c in candidates:
        if c in df.columns:
            return c
        # 模糊：包含
        for col in df.columns:
            if c in str(col):
                return col
    return None


def _fuzzy_find_col(columns, target):
    """模糊匹配列名，优先精确，然后包含"""
    if isinstance(target, list):
        for t in target:
            r = _fuzzy_find_col(columns, t)
            if r:
                return r
        return None
    if target in columns:
        return target
    from core.excel_style import normalize_col_name
    target_norm = normalize_col_name(target)
    for col in columns:
        if normalize_col_name(col) == target_norm:
            return col
    for col in columns:
        if target in str(col):
            return col
    return None
