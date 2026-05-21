"""
基础读取器接口定义
"""
from abc import ABC, abstractmethod
from typing import List, Any, Dict, Optional
from dataclasses import dataclass
@dataclass
class Worksheet:
    """工作表数据结构"""
    name: str
    data: List[List[Any]]
    styles: Optional[Dict] = None
@dataclass
class Workbook:
    """工作簿数据结构"""
    path: str
    sheets: List[Worksheet]
class BaseReader(ABC):
    """文件读取器基类"""
    
    @abstractmethod
    def read(self, path: str) -> Workbook:
        """读取文件为 Workbook 对象"""
        pass
    
    @abstractmethod
    def get_sheet_names(self, path: str) -> List[str]:
        """获取所有工作表名称"""
        pass
    
    @staticmethod
    def detect_format(path: str) -> str:
        """根据文件扩展名检测格式"""
        ext = path.lower().split('.')[-1]
        format_map = {
            'xlsx': 'xlsx',
            'xls': 'xls',
            'ods': 'ods',
            'csv': 'csv',
            'xml': 'xml'
        }
        return format_map.get(ext, 'unknown')