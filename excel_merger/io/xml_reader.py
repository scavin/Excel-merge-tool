"""
XML 文件读取器
"""
import xml.etree.ElementTree as ET
from typing import List
from excel_merger.io.base_reader import Workbook, Worksheet, BaseReader
class XMLReader(BaseReader):
    """读取 XML 表格文件"""
    
    def read(self, path: str) -> Workbook:
        tree = ET.parse(path)
        root = tree.getroot()
        
        sheets: List[Worksheet] = []
        
        # 解析每个工作表
        for worksheet_elem in root.findall('Worksheet'):
            sheet_name = worksheet_elem.attrib.get('Name', 'Sheet')
            table_elem = worksheet_elem.find('Table')
            
            rows = []
            for row_elem in table_elem.findall('Row'):
                row = []
                for cell_elem in row_elem.findall('Cell'):
                    # 修复问题 1：优先读取 <Data> 标签，兼容老格式
                    value = None
                    data_elem = cell_elem.find('Data')
                    if data_elem is not None and data_elem.text is not None:
                        value = data_elem.text
                    elif cell_elem.text is not None:
                        value = cell_elem.text
                    row.append(value)
                rows.append(row)
            
            sheets.append(Worksheet(name=sheet_name, data=rows))
        
        return Workbook(path=path, sheets=sheets)
    
    def get_sheet_names(self, path: str) -> List[str]:
        tree = ET.parse(path)
        root = tree.getroot()
        names = []
        for worksheet_elem in root.findall('Worksheet'):
            names.append(worksheet_elem.attrib.get('Name', 'Sheet'))
        return names