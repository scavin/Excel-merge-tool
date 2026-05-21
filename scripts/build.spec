# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller spec 文件 - 轻量版打包 + 自定义图标
"""
import sys
import os
from PyInstaller.utils.hooks import collect_all
current_dir = os.getcwd()
# 需要打包的模块（轻量版，只保留必要的）
modules = [
    'openpyxl',
    'xlrd',
    'xlwt',
    'odf',
]
datas = []
hiddenimports = []
for mod_name in modules:
    try:
        mod_datas, mod_imports, _ = collect_all(mod_name)
        datas.extend(mod_datas)
        hiddenimports.extend(mod_imports)
        print(f"✅ {mod_name}: 已收集")
    except Exception as e:
        print(f"⚠️ {mod_name}: 收集失败 - {e}")
# 额外隐藏导入
extra_hidden = [
    'csv',
    'xml.etree.ElementTree',
    'xml.etree',
    'xml',
    're',
    'openpyxl.cell',
    'openpyxl.worksheet',
    'openpyxl.reader.excel',
    'openpyxl.writer.excel',
    'openpyxl.styles',
    'openpyxl.utils',
    'openpyxl.packaging',
    'openpyxl.descriptors',
    'openpyxl.compat',
    'openpyxl.formula',
    'openpyxl.workbook',
    'xlrd.sheet',
    'xlrd.book',
    'xlwt.Workbook',
]
hiddenimports.extend(extra_hidden)
# 添加 excel_merger 包
excel_merger_dir = os.path.join(current_dir, 'excel_merger')
datas.append((excel_merger_dir, 'excel_merger'))
# 修复图标路径：使用绝对路径逻辑，确保从 scripts 目录也能找到根目录的图标
spec_dir = os.path.dirname(SPEC)
project_root = os.path.dirname(spec_dir)
ico_path = os.path.join(project_root, 'app_icon.ico')
if os.path.exists(ico_path):
    datas.append((ico_path, '.'))
    print(f"✅ 图标文件已加入打包数据: {ico_path}")
else:
    print(f"⚠️ 图标文件不存在: {ico_path}")
# 主入口路径
main_entry = os.path.join(current_dir, 'excel_merger/gui.py')
a = Analysis(
    [main_entry],
    pathex=[current_dir],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'numpy', 'lxml', 'matplotlib', 'scipy', 'scikit_learn', 'tensorflow', 'torch'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Excel 合并工具',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # 修复图标路径：指向项目根目录
    icon=ico_path,
)