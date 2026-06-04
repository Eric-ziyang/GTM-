"""GTM数据清洗库

用于Excel数据清洗和匹配的自动化Python脚本库。
"""

from .cleaner import DataCleaner
from .matcher import DataMatcher
from .summarizer import DataSummarizer
from .utils import (
    load_excel,
    save_excel,
    get_column_index,
    validate_file_exists
)

__version__ = '1.0.0'
__author__ = 'Eric-ziyang'

__all__ = [
    'DataCleaner',
    'DataMatcher',
    'DataSummarizer',
    'load_excel',
    'save_excel',
    'get_column_index',
    'validate_file_exists'
]
