#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
删除 AiPy 平台生成的任务记录文件
"""
import os
PROJECT_ROOT = os.getcwd()
files_to_remove = ['task.json', 'task.log']
deleted = []
print("🧹 删除任务记录文件...\n")
for filename in files_to_remove:
    file_path = os.path.join(PROJECT_ROOT, filename)
    if os.path.exists(file_path):
        try:
            os.remove(file_path)
            deleted.append(filename)
            print(f"🗑️ 已删除：{filename}")
        except Exception as e:
            print(f"⚠️ 无法删除 {filename}: {e}")
    else:
        print(f"✅ {filename} 不存在")
if deleted:
    print(f"\n✅ 成功删除 {len(deleted)} 个文件！")
else:
    print("\n✅ 没有需要删除的文件")
print("\n📂 最终根目录结构：")
for item in sorted(os.listdir(PROJECT_ROOT)):
    if item.startswith('.'):
        print(f"   ⚙️ {item}")
    elif os.path.isdir(item):
        print(f"   📁 {item}/")
    else:
        print(f"   📄 {item}")