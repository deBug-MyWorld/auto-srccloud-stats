---
AIGC:
  ContentProducer: '001191110102MAD55U9H0F10002'
  ContentPropagator: '001191110102MAD55U9H0F10002'
  Label: '1'
  ProduceID: '185cd6fa-99ec-4e1e-84ec-8688596f46b3'
  PropagateID: '185cd6fa-99ec-4e1e-84ec-8688596f46b3'
  ReservedCode1: 'af73a0c7-e20e-4555-b207-b8edc43fce8c'
  ReservedCode2: 'af73a0c7-e20e-4555-b207-b8edc43fce8c'
---

# 研发云平台数据通报工具 (auto-srccloud-stats)

将研发云平台的活跃天数未达标和大模型使用未达标两个分析流程，整合为一个带图形界面的桌面工具。支持文件上传、参数配置、报表导出和可视化数据分析。

## 功能概览

| Tab | 功能 | 输入 | 输出 |
|-----|------|------|------|
| 活跃天数未达标 | 关联 a表+c表，筛选活跃天数未达标人员 | a表(固定) + c表(上传) | 未达标清单 + 未匹配分析 |
| 大模型使用未达标 | 关联 a表+b表，筛选大模型使用未达标人员 | a表(固定) + b表(上传) | 未达标清单 |
| 数据分析 | 对 Tab1/Tab2 的处理结果进行可视化图表分析 | 读取 Tab1/Tab2 缓存 | 图表展示 + 导出图片 |

## 使用说明

### 方式一：直接运行 exe（推荐）

1. 将 `dist/auto-srccloud-stats/` 整个文件夹拷贝到目标电脑
2. 将人员表命名为 `a.xlsx`，放入文件夹内的 `data/` 目录
3. 双击 `auto-srccloud-stats.exe` 启动
4. 选择对应 Tab，上传数据表（c表或b表），选择数据日期，点击「开始处理」
5. 处理完成后，报表自动保存在 `output/` 目录

### 方式二：源码运行

```bash
# 1. 创建虚拟环境
python -m venv .venv
.venv\Scripts\activate

# 2. 安装依赖
pip install PyQt5 pandas openpyxl matplotlib

# 3. 将 a.xlsx 放入 data/ 目录

# 4. 运行
python main.py
```

## 文件说明

### 输入文件

| 文件 | 存放位置 | 说明 |
|------|----------|------|
| a表（人员表） | `data/a.xlsx` | 固定存放，程序启动自动检测 |
| c表（活动数据） | 用户上传 | 活跃天数 Tab 使用，每次上传 |
| b表（大模型使用概况） | 用户上传 | 大模型 Tab 使用，每次上传 |

### 输出文件

统一输出到 `output/` 目录，文件名携带数据日期（YYMMDD 格式）：

| 功能 | 输出文件名 |
|------|-----------|
| 活跃天数未达标 | `研发云活跃度天数未达标人员{YYMMDD}.xlsx` |
| 大模型使用未达标 | `AI大模型活使用次数不足人员清单{YYMMDD}.xlsx` |

如 2026 年 6 月 9 日的数据，输出文件名为 `研发云活跃度天数未达标人员260609.xlsx`。

## 数据分析 Tab 说明

在 Tab1 或 Tab2 处理完数据后，切换到「数据分析」Tab，选择数据来源，点击「刷新图表」即可查看可视化分析。

### 活跃天数分析

| 图表 | 说明 |
|------|------|
| 达标占比环形图 | 达标/未达标人数及占比 |
| 活跃天数统计柱状图 | 按天数分组统计人数分布，蓝色为达标，橙色为未达标 |
| 活跃天数排行 | TOP/BOTTOM 切换，水平条形图 |

### 大模型使用分析

| 图表 | 说明 |
|------|------|
| 达标占比环形图 | 达标/未达标人数及占比 |
| 各指标人均使用排行 | 各大模型指标的人均使用次数，与阈值对比 |
| 使用量排行 | TOP/BOTTOM 切换，水平条形图 |

## 参数说明

程序内置默认参数，一般无需修改。如需调整，展开界面中的「参数设置」面板。

### 活跃天数 Tab 参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| 活动天数阈值 | 8 | 满足天数 >= 此值视为达标 |
| 高亮等级 | 未认证,已过期 | 这些等级的未达标人员会被标黄 |

### 大模型使用 Tab 参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| 筛选模式 | AND | 全部常规指标都低于阈值才算未达标 |
| 常规指标阈值 | 3 | 单个常规指标 >= 此值视为该指标达标 |
| 代码补全指标阈值 | 10 | 代码补全 >= 此值直接判定达标 |

参数修改后会自动保存，下次打开程序自动回填。

## 项目结构

```
auto-srccloud-stats/
├── main.py                   # 程序入口
├── config.py                 # 配置读写（参数持久化）
├── build.spec                # PyInstaller 打包配置
├── core/
│   ├── __init__.py
│   ├── inactive.py           # 活跃天数未达标核心逻辑
│   ├── noncompliant.py       # 大模型使用未达标核心逻辑
│   ├── excel_style.py        # Excel 样式、列名模糊匹配、表头检测
│   ├── analysis.py           # 数据分析计算函数
│   └── charts.py             # matplotlib 图表绘制函数
├── ui/
│   ├── __init__.py
│   ├── main_window.py        # 主窗口 + Tab 管理 + 数据缓存
│   ├── tab_inactive.py       # 活跃天数 Tab 界面
│   ├── tab_noncompliant.py   # 大模型使用 Tab 界面
│   ├── tab_analysis.py       # 数据分析 Tab 界面
│   └── widgets.py            # 公用 UI 组件
├── data/
│   └── a.xlsx                # 人员表（固定）
└── output/                   # 报表输出目录（自动创建）
```

## 容错机制

- **表头自动检测**：c表/b表表头可能不在第一行，程序自动扫描前 5 行找到真正表头
- **列名模糊匹配**：列名有空格（如 "MSS ID"）或细微差异时自动识别
- **空行清理**：a表 Excel 格式化到百万行时自动跳过空行
- **异常捕获**：所有操作均 try/catch，不会闪退

## 打包 exe

```bash
pip install pyinstaller
pyinstaller --noconfirm build.spec
```

打包产物在 `dist/auto-srccloud-stats/` 目录，将整个文件夹分发给用户即可。

> 注意：打包后需确认 `data/a.xlsx` 在 `dist/auto-srccloud-stats/_internal/data/` 中，`output/` 目录已创建。

## 依赖

```
PyQt5>=5.15
pandas>=1.5
openpyxl>=3.0
matplotlib>=3.5
pyinstaller>=5.0
```

## 版本

- v1.0 — 初始版本，包含活跃天数未达标、大模型使用未达标、可视化数据分析三个功能模块

> AI生成