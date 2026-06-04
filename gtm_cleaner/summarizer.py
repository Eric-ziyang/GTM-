"""数据汇总模块"""

import pandas as pd
from .utils import load_excel, save_excel


class DataSummarizer:
    """数据汇总类
    
    用于按指定字段汇总数据，如按型号汇总销售量和库存量。
    """
    
    def __init__(self, filepath, sheet_name=0):
        """初始化数据汇总器
        
        Args:
            filepath (str): Excel文件路径
            sheet_name (str or int): 工作表名称或索引
        """
        self.filepath = filepath
        self.sheet_name = sheet_name
        self.df = load_excel(filepath, sheet_name=sheet_name)
        self.summary_df = None
        print(f"✓ 已加载数据: {len(self.df)} 行, {len(self.df.columns)} 列")
    
    def summarize_by_model(self, group_by, sum_columns=None, agg_func='sum'):
        """按型号或其他字段汇总数据
        
        Args:
            group_by (str or list): 分组字段名(s)
            sum_columns (list): 要求和的列名列表，None表示所有数字列
            agg_func (str or dict): 聚合函数 ('sum', 'mean', 'count', 'max', 'min')
                                   或字典 {'col1': 'sum', 'col2': 'mean'}
            
        Returns:
            pd.DataFrame: 汇总后的数据框
        """
        print("\n执行: 数据汇总...")
        
        # 验证分组字段
        if isinstance(group_by, str):
            group_by_list = [group_by]
        else:
            group_by_list = group_by
        
        missing_cols = set(group_by_list) - set(self.df.columns)
        if missing_cols:
            raise ValueError(f"分组列不存在: {missing_cols}")
        
        # 确定要汇总的列
        if sum_columns is None:
            # 使用所有数字列（除了分组列）
            sum_columns = self.df.select_dtypes(include=['number']).columns.tolist()
        else:
            # 验证列是否存在
            missing_cols = set(sum_columns) - set(self.df.columns)
            if missing_cols:
                raise ValueError(f"要汇总的列不存在: {missing_cols}")
        
        print(f"  - 分组字段: {group_by}")
        print(f"  - 汇总列: {sum_columns}")
        print(f"  - 聚合函数: {agg_func}")
        
        # 执行汇总
        if isinstance(agg_func, dict):
            self.summary_df = self.df.groupby(group_by_list, as_index=False).agg(agg_func)
        else:
            self.summary_df = self.df.groupby(group_by_list, as_index=False)[sum_columns].agg(agg_func)
        
        print(f"  - 汇总结果: {len(self.summary_df)} 行")
        return self.summary_df
    
    def count_by_group(self, group_by):
        """按字段计数
        
        Args:
            group_by (str or list): 分组字段
            
        Returns:
            pd.DataFrame: 计数结果
        """
        print("\n执行: 按组计数...")
        
        if isinstance(group_by, str):
            group_by_list = [group_by]
        else:
            group_by_list = group_by
        
        result = self.df.groupby(group_by_list, as_index=False).size().rename(columns={'size': '计数'})
        self.summary_df = result
        
        print(f"  - 分组数量: {len(result)}")
        return result
    
    def pivot_summary(self, index, columns, values, agg_func='sum'):
        """生成透视表汇总
        
        Args:
            index (str): 行字段
            columns (str): 列字段
            values (str): 值字段
            agg_func (str): 聚合函数
            
        Returns:
            pd.DataFrame: 透视表
        """
        print("\n执行: 生成透视表...")
        
        missing = []
        for col in [index, columns, values]:
            if col not in self.df.columns:
                missing.append(col)
        
        if missing:
            raise ValueError(f"列不存在: {missing}")
        
        result = self.df.pivot_table(
            index=index,
            columns=columns,
            values=values,
            aggfunc=agg_func,
            fill_value=0
        ).reset_index()
        
        self.summary_df = result
        print(f"  - 透视表大小: {result.shape}")
        return result
    
    def get_summary(self):
        """获取汇总数据
        
        Returns:
            pd.DataFrame: 汇总数据框
        """
        if self.summary_df is None:
            print("⚠ 警告: 尚未执行汇总操作")
            return None
        return self.summary_df
    
    def get_summary_statistics(self):
        """获取汇总统计信息
        
        Returns:
            dict: 统计信息
        """
        if self.summary_df is None:
            return None
        
        stats = {
            'total_rows': len(self.summary_df),
            'columns': list(self.summary_df.columns),
            'dtypes': self.summary_df.dtypes.to_dict(),
            'data_types': str(self.summary_df.dtypes)
        }
        return stats
    
    def save_summary(self, output_path, sheet_name='汇总', index=False):
        """保存汇总数据到Excel
        
        Args:
            output_path (str): 输出文件路径
            sheet_name (str): 工作表名称
            index (bool): 是否保存索引
        """
        if self.summary_df is None:
            print("⚠ 错误: 尚未执行汇总操作")
            return
        
        save_excel(self.summary_df, output_path, sheet_name=sheet_name, index=index)
        print(f"\n✓ 已保存汇总数据到: {output_path}")
    
    def show_preview(self, rows=10):
        """显示汇总数据预览
        
        Args:
            rows (int): 显示行数
        """
        if self.summary_df is None:
            print("⚠ 警告: 尚未执行汇总操作")
            return
        
        print("\n汇总数据预览:")
        print(self.summary_df.head(rows).to_string())
