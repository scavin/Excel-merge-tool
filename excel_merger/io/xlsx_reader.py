"""
XLSX 文件读取器 - 使用 openpyxl
"""
from typing import List
from .base_reader import BaseReader, Workbook, Worksheet
class XLSXReader(BaseReader):
    """XLSX 格式读取器"""
    
    def read(self, path: str) -> Workbook:
        """读取 XLSX 文件"""
        from openpyxl import load_workbook
        
        wb = load_workbook(filename=path, data_only=True)
        worksheets = []
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            data = []
            for row in ws.iter_rows(values_only=True):
                data.append(list(row))
            worksheets.append(Worksheet(name=sheet_name, data=data))
        
        return Workbook(path=path, sheets=worksheets)
    
    def get_sheet_names(self, path: str) -> List[str]:
        """获取 XLSX 文件的所有工作表名"""
        from openpyxl import load_workbook
        wb = load_workbook(filename=path, data_only=True)
        return wb.sheetnames