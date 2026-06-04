"""数据清洗模块"""

import pandas as pd
from .utils import load_excel, save_excel, strip_whitespace_cell


class DataCleaner:
    """Excel数据清洗类
    
    用于清洗Excel数据，包括去空格、统一格式、删除重复等操作。
    """
    
    def __init__(self, filepath, sheet_name=0):
        """初始化数据清洗器
        
        Args:
            filepath (str): Excel文件路径
            sheet_name (str or int): 工作表名称或索引，默认为0
        """
        self.filepath = filepath
        self.sheet_name = sheet_name
        self.df = load_excel(filepath, sheet_name=sheet_name)
        self.original_rows = len(self.df)
        print(f"✓ 已加载数据: {self.original_rows} 行, {len(self.df.columns)} 列")
    
    def remove_whitespace(self):
        """去除所有文本列的前后空格和多余空格
        
        Returns:
            self: 返回自身以支持链式调用
        """
        print("\n执行: 去除空格...")
        for col in self.df.columns:
            if self.df[col].dtype == 'object':  # 文本列
                before = self.df[col].apply(lambda x: isinstance(x, str) and (x != x.strip())).sum()
                self.df[col] = self.df[col].apply(strip_whitespace_cell)
                print(f"  - {col}: 清洁了 {before} 个单元格")
        return self
    
    def standardize_format(self):
        """标准化数据格式
        
        - 统一文本格式（去空格）
        - 统一数字格式
        - 处理缺失值
        
        Returns:
            self: 返回自身以支持链式调用
        """
        print("\n执行: 统一格式...")
        
        for col in self.df.columns:
            # 处理文本列
            if self.df[col].dtype == 'object':
                self.df[col] = self.df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)
                print(f"  - {col}: 标准化文本格式")
            
            # 处理数字列
            elif pd.api.types.is_numeric_dtype(self.df[col]):
                # 移除NaN
                self.df[col] = pd.to_numeric(self.df[col], errors='coerce')
                print(f"  - {col}: 标准化数字格式")
        
        return self
    
    def remove_duplicates(self, subset=None, keep='first'):
        """删除重复行
        
        Args:
            subset (list): 用于判断重复的列，None表示使用所有列
            keep (str): 保留哪个重复项 ('first'=保留第一个, 'last'=保留最后一个, False=全删)
            
        Returns:
            self: 返回自身以支持链式调用
        """
        print("\n执行: 删除重复行...")
        
        before = len(self.df)
        
        if subset is None:
            self.df = self.df.drop_duplicates(keep=keep)
        else:
            # 验证列是否存在
            missing_cols = set(subset) - set(self.df.columns)
            if missing_cols:
                print(f"  ⚠ 警告: 以下列不存在: {missing_cols}")
                subset = [col for col in subset if col in self.df.columns]
            
            if subset:
                self.df = self.df.drop_duplicates(subset=subset, keep=keep)
        
        after = len(self.df)
        removed = before - after
        print(f"  - 删除了 {removed} 行重复数据（剩余 {after} 行）")
        
        return self
    
    def fill_missing_values(self, method='forward', columns=None):
        """填充缺失值
        
        Args:
            method (str): 填充方法 ('forward'=向前填充, 'backward'=向后填充, 'mean'=均值)
            columns (list): 要处理的列，None表示所有列
            
        Returns:
            self: 返回自身以支持链式调用
        """
        print("\n执行: 填充缺失值...")
        
        if columns is None:
            columns = self.df.columns
        
        for col in columns:
            if col not in self.df.columns:
                print(f"  ⚠ 列不存在: {col}")
                continue
            
            missing_count = self.df[col].isna().sum()
            if missing_count == 0:
                continue
            
            if method == 'forward':
                self.df[col] = self.df[col].fillna(method='ffill')
            elif method == 'backward':
                self.df[col] = self.df[col].fillna(method='bfill')
            elif method == 'mean':
                if pd.api.types.is_numeric_dtype(self.df[col]):
                    mean_val = self.df[col].mean()
                    self.df[col] = self.df[col].fillna(mean_val)
            
            filled = missing_count - self.df[col].isna().sum()
            print(f"  - {col}: 填充了 {filled} 个缺失值")
        
        return self
    
    def clean_all(self):
        """执行所有清洗操作（推荐）
        
        执行顺序：
        1. 去除空格
        2. 统一格式
        3. 删除重复行
        
        Returns:
            self: 返回自身以支持链式调用
        """
        print("="*50)
        print("开始执行完整数据清洗流程...")
        print("="*50)
        
        self.remove_whitespace()
        self.standardize_format()
        self.remove_duplicates()
        
        print("\n" + "="*50)
        print(f"清洗完成! 原始: {self.original_rows} 行 -> 最终: {len(self.df)} 行")
        print("="*50)
        
        return self
    
    def get_data(self):
        """获取清洗后的数据
        
        Returns:
            pd.DataFrame: 清洗后的数据框
        """
        return self.df
    
    def get_statistics(self):
        """获取数据统计信息
        
        Returns:
            dict: 统计信息
        """
        stats = {
            'total_rows': len(self.df),
            'total_columns': len(self.df.columns),
            'columns': list(self.df.columns),
            'missing_values': self.df.isna().sum().to_dict(),
            'dtypes': self.df.dtypes.to_dict()
        }
        return stats
    
    def save_to_excel(self, output_path, sheet_name='Sheet1', index=False):
        """保存清洗后的数据到Excel
        
        Args:
            output_path (str): 输出文件路径
            sheet_name (str): 工作表名称
            index (bool): 是否保存索引
        """
        save_excel(self.df, output_path, sheet_name=sheet_name, index=index)
        print(f"\n✓ 已保存清洗后的数据到: {output_path}")
    
    def show_preview(self, rows=5):
        """显示数据预览
        
        Args:
            rows (int): 显示行数
        """
        print("\n数据预览:")
        print(self.df.head(rows).to_string())
