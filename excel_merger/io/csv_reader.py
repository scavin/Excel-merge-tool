"""
CSV 文件读取器
"""
import csv
from typing import List
from excel_merger.io.base_reader import Workbook, Worksheet, BaseReader
class CSVReader(BaseReader):
    """读取 CSV 文件"""
    
    def read(self, path: str) -> Workbook:
        rows = []
        with open(path, 'r', newline='', encoding='utf-8') as f:
            reader = csv.reader(f)
            for row in reader:
                rows.append(row)
        
        # CSV 默认只有一个工作表
        sheet = Worksheet(name='Sheet1', data=rows)
        return Workbook(path=path, sheets=[sheet])
    
    def get_sheet_names(self, path: str) -> List[str]:
        """获取所有工作表名称 - CSV 只有一个工作表"""
        return ['Sheet1']