"""
合并引擎 - 核心合并逻辑
"""
from typing import List, Optional, Dict, Any
from dataclasses import dataclass
import sys
import os
# 添加父目录到路径以便导入
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
# 使用绝对导入，避免与标准库 io 模块冲突
from excel_merger.io.base_reader import Workbook, Worksheet
from excel_merger.io.xlsx_reader import XLSXReader
from excel_merger.io.xls_reader import XLSReader
from excel_merger.io.csv_reader import CSVReader
from excel_merger.io.ods_reader import ODSReader
from excel_merger.io.xml_reader import XMLReader
@dataclass
class RangeConfig:
    """范围配置"""
    sheet_name: Optional[str] = None  # 工作表名，None 表示所有工作表
    start_row: Optional[int] = None   # 起始行 (0-based)
    end_row: Optional[int] = None     # 结束行 (exclusive)
    start_col: Optional[int] = None   # 起始列 (0-based)
    end_col: Optional[int] = None     # 结束列 (exclusive)
@dataclass
class MergeConfig:
    """合并配置"""
    output_path: str                  # 输出文件路径
    output_format: str                # 输出格式：xlsx/xls/ods/csv/xml
    merge_mode: str                   # 合并模式：files/worksheets/cells
    range_config: Optional[RangeConfig] = None  # 范围配置
    fast_mode: bool = False           # 是否启用超快模式
    include_styles: bool = True       # 是否保留样式
class MergeEngine:
    """合并引擎"""
    
    def __init__(self, config: MergeConfig):
        self.config = config
    
    def get_reader(self, path: str):
        """根据文件扩展名获取读取器"""
        ext = path.lower().split('.')[-1]
        readers = {
            'xlsx': XLSXReader(),
            'xls': XLSReader(),
            'csv': CSVReader(),
            'ods': ODSReader(),
            'xml': XMLReader()
        }
        if ext not in readers:
            raise ValueError(f"不支持的文件格式：{ext}")
        return readers[ext]
    
    def apply_range(self, worksheet: Worksheet, range_config: RangeConfig) -> Worksheet:
        """应用范围过滤 - 修复问题 2：正确应用 sheet_name 过滤"""
        # 如果指定了工作表名，只处理匹配的工作表
        if range_config.sheet_name is not None:
            if worksheet.name != range_config.sheet_name:
                # 返回空工作表，表示跳过
                return Worksheet(name=worksheet.name, data=[])
        
        data = worksheet.data
        
        # 行范围过滤
        if range_config.start_row is not None or range_config.end_row is not None:
            start = range_config.start_row or 0
            end = range_config.end_row or len(data)
            data = data[start:end]
        
        # 列范围过滤
        if range_config.start_col is not None or range_config.end_col is not None:
            start = range_config.start_col or 0
            end = range_config.end_col or (len(data[0]) if data else 0)
            data = [row[start:end] for row in data]
        
        return Worksheet(name=worksheet.name, data=data)
    
    def merge_files(self, input_files: List[str]) -> Workbook:
        """
        合并多个文件为一个工作簿
        每个文件的所有工作表都会被保留
        """
        all_sheets = []
        
        for file_path in input_files:
            reader = self.get_reader(file_path)
            workbook = reader.read(file_path)
            
            for sheet in workbook.sheets:
                # 如果设置了范围，应用范围过滤
                if self.config.range_config:
                    sheet = self.apply_range(sheet, self.config.range_config)
                
                # 跳过空工作表（可能是 sheet_name 不匹配）
                if not sheet.data:
                    continue
                
                # 重命名工作表以避免冲突（如果需要）
                base_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet.name}"
                sheet.name = base_name
                all_sheets.append(sheet)
        
        return Workbook(path=self.config.output_path, sheets=all_sheets)
    
    def merge_worksheets(self, input_files: List[str]) -> Workbook:
        """
        合并所有文件的所有工作表为单个工作表
        所有数据会纵向堆叠
        """
        merged_data = []
        
        for file_path in input_files:
            reader = self.get_reader(file_path)
            workbook = reader.read(file_path)
            
            for sheet in workbook.sheets:
                # 如果设置了范围，应用范围过滤
                if self.config.range_config:
                    sheet = self.apply_range(sheet, self.config.range_config)
                
                # 跳过空工作表
                if not sheet.data:
                    continue
                
                # 跳过空行
                for row in sheet.data:
                    if any(cell is not None and str(cell).strip() != '' for cell in row):
                        merged_data.append(row)
        
        # 创建单个工作表
        if merged_data:
            result_sheet = Worksheet(name='Merged', data=merged_data)
            return Workbook(path=self.config.output_path, sheets=[result_sheet])
        else:
            return Workbook(path=self.config.output_path, sheets=[])
    
    def execute(self, input_files: List[str]) -> bool:
        """执行合并操作"""
        try:
            # 根据合并模式选择策略
            if self.config.merge_mode == 'worksheets' or self.config.merge_mode == 'cells':
                result_wb = self.merge_worksheets(input_files)
            else:  # files 模式
                result_wb = self.merge_files(input_files)
            
            # 修复问题 4：检测空工作簿
            if not result_wb.sheets:
                print("❌ 错误：合并后没有任何数据，请检查输入文件和范围配置")
                return False
            
            # 导出结果
            return self.export(result_wb)
        
        except Exception as e:
            print(f"合并失败：{str(e)}")
            import traceback
            traceback.print_exc()
            return False
    
    def export(self, workbook: Workbook) -> bool:
        """导出为指定格式"""
        fmt = self.config.output_format.lower()
        
        try:
            # 双重保险，再次检测空工作簿
            if not workbook.sheets:
                raise ValueError("没有任何工作表可以导出，请检查输入文件和范围配置")
            
            if fmt == 'xlsx':
                return self._export_xlsx(workbook)
            elif fmt == 'xls':
                return self._export_xls(workbook)
            elif fmt == 'csv':
                return self._export_csv(workbook)
            elif fmt == 'ods':
                return self._export_ods(workbook)
            elif fmt == 'xml':
                return self._export_xml(workbook)
            else:
                raise ValueError(f"不支持的输出格式：{fmt}")
        except Exception as e:
            print(f"导出失败：{str(e)}")
            return False
    
    def _export_xlsx(self, workbook: Workbook) -> bool:
        """导出为 XLSX 格式"""
        from openpyxl import Workbook as OpenPyXLWorkbook
        
        wb = OpenPyXLWorkbook()
        wb.remove(wb.active)  # 删除默认工作表
        
        for i, sheet in enumerate(workbook.sheets):
            ws = wb.create_sheet(title=sheet.name[:31])  # Excel 限制工作表名最长 31 字符
            
            for row_idx, row in enumerate(sheet.data, 1):
                for col_idx, value in enumerate(row, 1):
                    ws.cell(row=row_idx, column=col_idx, value=value)
        
        wb.save(workbook.path)
        return True
    
    def _export_xls(self, workbook: Workbook) -> bool:
        """导出为 XLS 格式"""
        import xlwt
        
        wb = xlwt.Workbook()
        
        for sheet in workbook.sheets:
            ws = wb.add_sheet(sheet.name[:31][:31])  # 限制长度
            
            for row_idx, row in enumerate(sheet.data):
                for col_idx, value in enumerate(row):
                    if value is not None:
                        ws.write(row_idx, col_idx, str(value))
        
        wb.save(workbook.path)
        return True
    
    def _export_csv(self, workbook: Workbook) -> bool:
        """导出为 CSV 格式（只导出第一个工作表）"""
        import csv
        
        if not workbook.sheets:
            return False
        
        sheet = workbook.sheets[0]
        
        with open(workbook.path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerows(sheet.data)
        
        return True
    
    def _export_ods(self, workbook: Workbook) -> bool:
        """导出为 ODS 格式"""
        from odf.opendocument import OpenDocumentSpreadsheet
        from odf.table import Table, TableRow, TableCell
        from odf.text import P
        
        doc = OpenDocumentSpreadsheet()
        
        for sheet in workbook.sheets:
            table = Table(name=sheet.name)
            
            for row in sheet.data:
                tr = TableRow()
                for value in row:
                    tc = TableCell()
                    p = P(text=str(value) if value is not None else '')
                    tc.addElement(p)
                    tr.addElement(tc)
                table.addElement(tr)
            
            doc.spreadsheet.addElement(table)
        
        doc.save(workbook.path)
        return True
    
    def _export_xml(self, workbook: Workbook) -> bool:
        """导出为 XML 格式 - 正确写入 Data 标签"""
        import xml.etree.ElementTree as ET
        
        root = ET.Element('Workbook')
        
        for sheet in workbook.sheets:
            worksheet_elem = ET.SubElement(root, 'Worksheet', {'Name': sheet.name})
            table_elem = ET.SubElement(worksheet_elem, 'Table')
            
            for row in sheet.data:
                row_elem = ET.SubElement(table_elem, 'Row')
                for value in row:
                    cell_elem = ET.SubElement(row_elem, 'Cell')
                    if value is not None:
                        data_elem = ET.SubElement(cell_elem, 'Data')
                        data_elem.text = str(value)
        
        tree = ET.ElementTree(root)
        tree.write(workbook.path, encoding='utf-8', xml_declaration=True)
        return True