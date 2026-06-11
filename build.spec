# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

proj = os.path.abspath('.')

# matplotlib 相关的 hidden imports
matplotlib_imports = collect_submodules('matplotlib')
matplotlib_datas = collect_data_files('matplotlib', include_py_files=False)

a = Analysis(
    ['main.py'],
    pathex=[proj],
    binaries=[],
    datas=[
        # Python 源码包 — 确保运行时能 import
        ('core', 'core'),
        ('ui', 'ui'),
        ('config.py', '.'),
        # data 目录（含 a.xlsx）
        ('data', 'data'),
        # matplotlib 数据文件（字体、样式等）
    ] + matplotlib_datas,
    hiddenimports=[
        'core', 'core.excel_style', 'core.inactive', 'core.noncompliant',
        'core.analysis', 'core.charts',
        'ui', 'ui.widgets', 'ui.main_window', 'ui.tab_inactive', 'ui.tab_noncompliant',
        'ui.tab_analysis',
        'config',
        # matplotlib 后端
        'matplotlib.backends.backend_qt5agg',
        'matplotlib.backends.backend_qt5',
    ] + matplotlib_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'scipy', 'IPython', 'notebook', 'jupyter',
        'tkinter', 'xmlrpc', 'pydoc',
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='auto-srccloud-stats',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,  # 不显示命令行窗口
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name='auto-srccloud-stats',
)
