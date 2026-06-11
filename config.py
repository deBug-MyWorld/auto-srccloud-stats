"""
配置读写模块 — 参数持久化
"""

import json
import os

def _get_config_path():
    """获取配置文件路径（兼容打包和源码运行）"""
    import sys
    if getattr(sys, 'frozen', False):
        return os.path.join(os.path.dirname(sys.executable), "config.json")
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "config.json")

CONFIG_FILE = _get_config_path()

DEFAULT_CONFIG = {
    "tab_inactive": {
        "a_col_id": "人力编码",
        "a_col_name": "人员姓名",
        "a_col_dept": "部门",
        "a_col_level": "工程师等级",
        "c_col_mssid": "MSSID",
        "c_col_name_ori": "姓名",
        "highlight_levels": "未认证,已过期",
        "activity_threshold": 8,
    },
    "tab_noncompliant": {
        "a_sheet_name": "Sheet1",
        "a_code_col": "人力编码",
        "a_name_col": "人员姓名",
        "a_dept_col": "部门",
        "a_level_col": "工程师等级",
        "b_sheet_name": "用户使用清单",
        "b_mssid_col": "MSSID",
        "b_name_col": "姓名",
        "filter_mode": "AND",
        "code_completion_threshold": 10,
        "normal_indicator_threshold": 3,
    },
}


def load_config():
    """读取配置文件，不存在则返回默认"""
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            # 合并：默认值兜底
            result = {}
            for section in DEFAULT_CONFIG:
                result[section] = {**DEFAULT_CONFIG[section], **saved.get(section, {})}
            return result
        except Exception:
            return DEFAULT_CONFIG
    return DEFAULT_CONFIG


def save_config(config):
    """保存配置文件"""
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
