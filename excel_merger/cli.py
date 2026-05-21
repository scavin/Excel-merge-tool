#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
命令行界面
"""
import argparse
import sys
import os
# 修复问题 1：使用绝对导入，避免从项目根目录运行时失败
_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _root not in sys.path:
    sys.path.insert(0, _root)
from excel_merger.core.merge_engine import MergeConfig, MergeEngine, RangeConfig
def parse_range(range_str: str) -> RangeConfig:
    """解析范围字符串 (如 Sheet1!A1:D100)"""
    if not range_str:
        return RangeConfig()
    
    sheet_name = None
    cell_range = range_str
    
    # 检查是否有工作表名
    if '!' in range_str:
        parts = range_str.split('!', 1)
        sheet_name = parts[0]
        cell_range = parts[1]
    
    # 解析单元格范围
    try:
        import re
        match = re.match(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', cell_range.upper())
        if match:
            return RangeConfig(
                sheet_name=sheet_name,
                start_row=int(match.group(2)) - 1,
                end_row=int(match.group(4)),
                start_col=int(_col_to_num(match.group(1))) - 1,
                end_col=int(_col_to_num(match.group(3)))
            )
    except:
        pass
    
    return RangeConfig(sheet_name=sheet_name)
def _col_to_num(col: str) -> int:
    """将列字母转换为数字"""
    num = 0
    for char in col:
        num = num * 26 + (ord(char) - ord('A') + 1)
    return num
def main():
    parser = argparse.ArgumentParser(description='Excel 合并工具 - 命令行版')
    parser.add_argument('files', nargs='+', help='输入文件列表')
    parser.add_argument('-o', '--output', default='merged.xlsx', help='输出文件路径')
    parser.add_argument('-f', '--format', choices=['xlsx', 'xls', 'ods', 'csv', 'xml'], 
                       default='xlsx', help='输出格式')
    parser.add_argument('-m', '--mode', choices=['files', 'worksheets'], 
                       default='files', help='合并模式')
    parser.add_argument('-r', '--range', help='范围 (如 Sheet1!A1:D100)')
    parser.add_argument('--fast', action='store_true', help='启用超快模式')
    
    args = parser.parse_args()
    
    # 创建配置
    range_config = parse_range(args.range)
    
    config = MergeConfig(
        output_path=args.output,
        output_format=args.format,
        merge_mode=args.mode,
        range_config=range_config,
        fast_mode=args.fast,
        include_styles=True
    )
    
    # 执行合并
    engine = MergeEngine(config)
    success = engine.execute(args.files)
    
    if success:
        print(f"✅ 合并成功！输出文件：{args.output}")
        sys.exit(0)
    else:
        print("❌ 合并失败")
        sys.exit(1)
if __name__ == '__main__':
    main()