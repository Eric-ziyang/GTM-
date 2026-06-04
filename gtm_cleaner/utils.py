"""工具函数模块"""

import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def validate_file_exists(filepath):
    """验证文件是否存在
    
    Args:
        filepath (str): 文件路径
        
    Returns:
        bool: 文件是否存在
        
    Raises:
        FileNotFoundError: 文件不存在时抛出
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"文件不存在: {filepath}")
    return True


def load_excel(filepath, sheet_name=0, header=0):
    """加载Excel文件
    
    Args:
        filepath (str): 文件路径
        sheet_name (str or int): 工作表名称或索引，默认为第一张表
        header (int): 作为列名的行号，默认为0
        
    Returns:
        pd.DataFrame: 数据框
    """
    validate_file_exists(filepath)
    try:
        df = pd.read_excel(filepath, sheet_name=sheet_name, header=header)
        return df
    except Exception as e:
        raise Exception(f"读取Excel文件失败: {e}")


def save_excel(df, filepath, sheet_name='Sheet1', index=False):
    """保存数据框到Excel文件
    
    Args:
        df (pd.DataFrame): 数据框
        filepath (str): 输出文件路径
        sheet_name (str): 工作表名称
        index (bool): 是否保存索引
    """
    try:
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=index)
    except Exception as e:
        raise Exception(f"保存Excel文件失败: {e}")


def get_column_index(df, column_name):
    """获取列的索引
    
    Args:
        df (pd.DataFrame): 数据框
        column_name (str): 列名
        
    Returns:
        int: 列索引（从0开始）
        
    Raises:
        ValueError: 列不存在时抛出
    """
    if column_name not in df.columns:
        raise ValueError(f"列不存在: {column_name}。可用列: {list(df.columns)}")
    return df.columns.get_loc(column_name)


def strip_whitespace_cell(value):
    """去除单元格的空格
    
    Args:
        value: 单元格值
        
    Returns:
        处理后的值
    """
    if isinstance(value, str):
        return value.strip()
    return value


def standardize_text(value):
    """标准化文本格式
    
    Args:
        value: 单元格值
        
    Returns:
        标准化后的值
    """
    if isinstance(value, str):
        return value.strip()
    return value


def get_sheet_names(filepath):
    """获取Excel文件中的所有工作表名称
    
    Args:
        filepath (str): 文件路径
        
    Returns:
        list: 工作表名称列表
    """
    validate_file_exists(filepath)
    try:
        wb = load_workbook(filepath)
        return wb.sheetnames
    except Exception as e:
        raise Exception(f"获取工作表名称失败: {e}")


def get_excel_dimensions(filepath, sheet_name=0):
    """获取Excel工作表的行数和列数
    
    Args:
        filepath (str): 文件路径
        sheet_name (str or int): 工作表名称或索引
        
    Returns:
        tuple: (行数, 列数)
    """
    df = load_excel(filepath, sheet_name=sheet_name)
    return df.shape
