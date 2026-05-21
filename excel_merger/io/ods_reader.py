"""
ODS 文件读取器 - 使用 odfpy
"""
from typing import List
from .base_reader import BaseReader, Workbook, Worksheet
class ODSReader(BaseReader):
    """ODS 格式读取器 (OpenDocument Spreadsheet)"""
    
    def read(self, path: str) -> Workbook:
        """读取 ODS 文件"""
        from odf.opendocument import load
        from odf.table import Table
        from odf.text import P
        
        doc = load(path)
        worksheets = []
        
        for table in doc.getElementsByType(Table):
            sheet_name = table.getAttribute('name') or 'Sheet'
            data = []
            
            for row in table.childNodes:
                if hasattr(row, 'tagName') and row.tagName.endswith('table-row'):
                    row_data = []
                    for cell in row.childNodes:
                        if hasattr(cell, 'tagName') and cell.tagName.endswith('table-cell'):
                            cell_value = ''
                            for p in cell.childNodes:
                                if hasattr(p, 'tagName') and p.tagName.endswith('p'):
                                    for text in p.childNodes:
                                        if hasattr(text, 'nodeValue'):
                                            cell_value += str(text.nodeValue)
                            row_data.append(cell_value)
                    if row_data:
                        data.append(row_data)
            
            worksheets.append(Worksheet(name=sheet_name, data=data))
        
        return Workbook(path=path, sheets=worksheets)
    
    def get_sheet_names(self, path: str) -> List[str]:
        """获取 ODS 文件的所有工作表名"""
        wb = self.read(path)
        return [ws.name for ws in wb.sheets]