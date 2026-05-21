"""
XLS 文件读取器 - 使用 xlrd
"""
from typing import List
from .base_reader import BaseReader, Workbook, Worksheet
class XLSReader(BaseReader):
    """XLS 格式读取器 (Excel 97-2003)"""
    
    def read(self, path: str) -> Workbook:
        """读取 XLS 文件"""
        import xlrd
        
        wb = xlrd.open_workbook(filename=path)
        worksheets = []
        
        for sheet_idx in range(wb.nsheets):
            ws = wb.sheet_by_index(sheet_idx)
            data = []
            for row_idx in range(ws.nrows):
                row = ws.row_values(row_idx)
                data.append(row)
            worksheets.append(Worksheet(name=ws.name, data=data))
        
        return Workbook(path=path, sheets=worksheets)
    
    def get_sheet_names(self, path: str) -> List[str]:
        """获取 XLS 文件的所有工作表名"""
        import xlrd
        wb = xlrd.open_workbook(filename=path)
        return wb.sheet_names()