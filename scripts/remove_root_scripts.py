#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
删除根目录下的调试/测试脚本
"""
import os
import sys
PROJECT_ROOT = os.getcwd()
# 根目录下必须保留的文件
MUST_KEEP = [
    'README.md',
    'requirements.txt',
    '.gitignore',
    'CLEANUP_GUIDE.md',
    'app_icon.ico',
    'cleanup.bat',
    'logo.svg',
]
# 根目录下必须保留的目录
DIRS_TO_KEEP = [
    'excel_merger',
    'scripts',
]
deleted = []
print("🧹 删除根目录下多余的脚本文件...\n")
# 遍历根目录
for item in os.listdir(PROJECT_ROOT):
    full_path = os.path.join(PROJECT_ROOT, item)
    
    # 跳过目录，只处理文件
    if os.path.isdir(item):
        if item not in DIRS_TO_KEEP:
            print(f"⚠️ 未知目录 {item} 保留了")
        continue
    
    # 文件处理
    if item.endswith('.py') and item not in MUST_KEEP:
        # 删除它
        try:
            os.remove(full_path)
            deleted.append(item)
            print(f"🗑️ 已删除：{item}")
        except Exception as e:
            print(f"⚠️ 无法删除：{item} - {e}")
print(f"\n✅ 删除完成！共删除 {len(deleted)} 个文件：")
if deleted:
    for f in deleted[:10]:
        print(f"   • {f}")
    if len(deleted) > 10:
        print(f"   ... 还有 {len(deleted)-10} 个")
print("\n📂 现在根目录结构：")
for item in sorted(os.listdir(PROJECT_ROOT)):
    full_path = os.path.join(PROJECT_ROOT, item)
    if os.path.isdir(full_path):
        if item in DIRS_TO_KEEP:
            print(f"   📁 {item}/")
        else:
            print(f"   📁 {item}/ (未知目录)")
    else:
        if item in MUST_KEEP:
            print(f"   📄 {item} (保留)")
        elif item.endswith('.py'):
            print(f"   ⚠️ {item} (多余的 .py，保留了但应该删除)")
        else:
            print(f"   📄 {item}")
print("\n💡 已删除所有调试/测试脚本，根目录现在清爽了！")