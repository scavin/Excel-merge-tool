"""
IO 模块 - 各种格式文件的读取器
"""
from .base_reader import BaseReader, Workbook, Worksheet
from .xlsx_reader import XLSXReader
from .xls_reader import XLSReader
from .csv_reader import CSVReader
from .ods_reader import ODSReader
from .xml_reader import XMLReader
def get_reader(format: str) -> BaseReader:
    """根据格式获取对应的读取器"""
    readers = {
        'xlsx': XLSXReader,
        'xls': XLSReader,
        'csv': CSVReader,
        'ods': ODSReader,
        'xml': XMLReader
    }
    reader_class = readers.get(format.lower())
    if not reader_class:
        raise ValueError(f"不支持的文件格式：{format}")
    return reader_class()