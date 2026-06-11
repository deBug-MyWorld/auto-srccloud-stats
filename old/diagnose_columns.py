#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
快速诊断脚本：打印 a表 和 b表 的列名信息
用途：帮助填写 generate_noncompliant_list.py 中的配置项
"""

import pandas as pd
import openpyxl

# >>> 修改为你的实际文件路径 <<<
A_PATH = "./data/a.xlsx"
B_PATH = "./data/b.xlsx"

def diagnose(file_path, label):
    print(f"\n{'='*60}")
    print(f"  📄 {label}: {file_path}")
    print(f"{'='*60}")
    
    try:
        xl = pd.ExcelFile(file_path)
        print(f"\n  工作表: {xl.sheet_names}")
        
        for sheet in xl.sheet_names:
            df = pd.read_excel(file_path, sheet_name=sheet, nrows=0)
            print(f"\n  [{sheet}] 列名（共 {len(df.columns)} 列）:")
            for i, col in enumerate(df.columns, 1):
                print(f"    {i:2d}. \"{col}\"")
        
        # 如果是 a表，检测黄色填充行数
        if "a" in label.lower():
            wb = openpyxl.load_workbook(file_path)
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                yellow = 0
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    for cell in row:
                        if cell.fill and cell.fill.fgColor:
                            fc = cell.fill.fgColor
                            if fc.rgb and fc.rgb.upper() in ("FFFFFF00","FFFFEB9C","FFFFC000","FFFFFFC0"):
                                yellow += 1
                                break
                            if fc.theme is not None and fc.theme in (4,5):
                                yellow += 1
                                break
                print(f"\n  [{sheet}] 黄色填充行数（目标人员）: {yellow}")
            wb.close()
    
    except FileNotFoundError:
        print(f"\n  ❌ 文件不存在: {file_path}")
    except Exception as e:
        print(f"\n  ❌ 读取出错: {e}")

diagnose(A_PATH, "a表（研发工程师人员表）")
diagnose(B_PATH, "b表（大模型使用活跃概况表）")

print(f"\n{'='*60}")
print("  诊断完成！请根据上方列名信息填写主脚本配置。")
print(f"{'='*60}")
