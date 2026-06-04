"""数据匹配模块"""

import pandas as pd
from .utils import load_excel, save_excel


class DataMatcher:
    """数据匹配类
    
    用于执行精确匹配操作，将两个数据源的相关数据进行关联。
    """
    
    def __init__(self, filepath, sheet_name=0):
        """初始化数据匹配器
        
        Args:
            filepath (str): 主Excel文件路径
            sheet_name (str or int): 工作表名称或索引
        """
        self.filepath = filepath
        self.sheet_name = sheet_name
        self.left_df = load_excel(filepath, sheet_name=sheet_name)
        self.matched_df = None
        print(f"✓ 已加载左表数据: {len(self.left_df)} 行")
    
    def exact_match(self, left_file, right_file, match_key, 
                    left_sheet=0, right_sheet=0, how='inner'):
        """精确匹配两个数据源
        
        Args:
            left_file (str): 左表Excel文件路径
            right_file (str): 右表Excel文件路径
            match_key (str or list): 匹配键（列名）
            left_sheet (str or int): 左表工作表名称或索引
            right_sheet (str or int): 右表工作表名称或索引
            how (str): 匹配方式 ('inner'=内连接, 'left'=左连接, 'right'=右连接, 'outer'=外连接)
            
        Returns:
            pd.DataFrame: 匹配结果
        """
        print("\n执行: 精确匹配...")
        
        # 加载数据
        left_df = load_excel(left_file, sheet_name=left_sheet)
        right_df = load_excel(right_file, sheet_name=right_sheet)
        
        print(f"  - 左表: {len(left_df)} 行, {len(left_df.columns)} 列")
        print(f"  - 右表: {len(right_df)} 行, {len(right_df.columns)} 列")
        
        # 验证匹配键
        if isinstance(match_key, str):
            match_keys = [match_key]
        else:
            match_keys = match_key
        
        for key in match_keys:
            if key not in left_df.columns:
                raise ValueError(f"左表缺少匹配键: {key}")
            if key not in right_df.columns:
                raise ValueError(f"右表缺少匹配键: {key}")
        
        print(f"  - 匹配键: {match_keys}")
        print(f"  - 匹配方式: {how}")
        
        # 执行匹配
        if isinstance(match_key, str):
            self.matched_df = pd.merge(
                left_df, right_df,
                on=match_key,
                how=how,
                suffixes=('_left', '_right')
            )
        else:
            self.matched_df = pd.merge(
                left_df, right_df,
                on=match_keys,
                how=how,
                suffixes=('_left', '_right')
            )
        
        print(f"  - 匹配结果: {len(self.matched_df)} 行")
        return self.matched_df
    
    def match_on_columns(self, left_file, right_file, 
                        left_key, right_key,
                        left_sheet=0, right_sheet=0, how='inner'):
        """在不同列名上进行匹配
        
        Args:
            left_file (str): 左表文件路径
            right_file (str): 右表文件路径
            left_key (str or list): 左表匹配键
            right_key (str or list): 右表匹配键
            left_sheet (str or int): 左表工作表
            right_sheet (str or int): 右表工作表
            how (str): 匹配方式
            
        Returns:
            pd.DataFrame: 匹配结果
        """
        print("\n执行: 按不同列匹配...")
        
        left_df = load_excel(left_file, sheet_name=left_sheet)
        right_df = load_excel(right_file, sheet_name=right_sheet)
        
        # 验证列
        if isinstance(left_key, str):
            left_keys = [left_key]
        else:
            left_keys = left_key
        
        if isinstance(right_key, str):
            right_keys = [right_key]
        else:
            right_keys = right_key
        
        for key in left_keys:
            if key not in left_df.columns:
                raise ValueError(f"左表缺少列: {key}")
        
        for key in right_keys:
            if key not in right_df.columns:
                raise ValueError(f"右表缺少列: {key}")
        
        if len(left_keys) != len(right_keys):
            raise ValueError("左表和右表的匹配键数量不一致")
        
        print(f"  - 左表键: {left_keys}")
        print(f"  - 右表键: {right_keys}")
        
        # 创建临时列用于匹配
        left_df_temp = left_df.copy()
        right_df_temp = right_df.copy()
        
        # 使用临时的统一列名进行匹配
        temp_key_names = [f'_temp_key_{i}' for i in range(len(left_keys))]
        
        for i, (lkey, rkey) in enumerate(zip(left_keys, right_keys)):
            left_df_temp[temp_key_names[i]] = left_df_temp[lkey]
            right_df_temp[temp_key_names[i]] = right_df_temp[rkey]
        
        # 执行匹配
        self.matched_df = pd.merge(
            left_df_temp, right_df_temp,
            on=temp_key_names,
            how=how,
            suffixes=('_left', '_right')
        )
        
        # 删除临时列
        self.matched_df = self.matched_df.drop(columns=temp_key_names)
        
        print(f"  - 匹配结果: {len(self.matched_df)} 行")
        return self.matched_df
    
    def validate_match(self):
        """验证匹配结果
        
        Returns:
            dict: 验证报告
        """
        if self.matched_df is None:
            print("⚠ 错误: 尚未执行匹配操作")
            return None
        
        report = {
            'total_rows': len(self.matched_df),
            'total_columns': len(self.matched_df.columns),
            'columns': list(self.matched_df.columns),
            'missing_values': self.matched_df.isna().sum().to_dict(),
            'data_quality': {
                'complete_rows': len(self.matched_df.dropna()),
                'rows_with_missing': len(self.matched_df[self.matched_df.isna().any(axis=1)])
            }
        }
        
        print("\n匹配结果验证:")
        print(f"  - 总行数: {report['total_rows']}")
        print(f"  - 总列数: {report['total_columns']}")
        print(f"  - 完整行: {report['data_quality']['complete_rows']}")
        print(f"  - 有缺失值的行: {report['data_quality']['rows_with_missing']}")
        
        return report
    
    def get_matched_data(self):
        """获取匹配结果
        
        Returns:
            pd.DataFrame: 匹配结果数据框
        """
        if self.matched_df is None:
            print("⚠ 警告: 尚未执行匹配操作")
            return None
        return self.matched_df
    
    def save_result(self, output_path, sheet_name='匹配结果', index=False):
        """保存匹配结果到Excel
        
        Args:
            output_path (str): 输出文件路径
            sheet_name (str): 工作表名称
            index (bool): 是否保存索引
        """
        if self.matched_df is None:
            print("⚠ 错误: 尚未执行匹配操作")
            return
        
        save_excel(self.matched_df, output_path, sheet_name=sheet_name, index=index)
        print(f"\n✓ 已保存匹配结果到: {output_path}")
    
    def show_preview(self, rows=5):
        """显示匹配结果预览
        
        Args:
            rows (int): 显示行数
        """
        if self.matched_df is None:
            print("⚠ 警告: 尚未执行匹配操作")
            return
        
        print("\n匹配结果预览:")
        print(self.matched_df.head(rows).to_string())
