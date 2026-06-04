"""基础使用示例

演示如何使用GTM数据清洗库进行数据清洗。
"""

import sys
import os

# 添加上级目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gtm_cleaner import DataCleaner, DataSummarizer, DataMatcher


def example_1_basic_cleaning():
    """示例1: 基础数据清洗"""
    print("\n" + "="*60)
    print("示例1: 基础数据清洗")
    print("="*60)
    
    # 创建示例数据
    import pandas as pd
    data = {
        '型号': ['  Model-A  ', 'Model-B', '  Model-A  ', 'Model-C', 'Model-B'],
        '销售量': [100, 200, 100, 150, 200],
        '库存量': [50, 30, '  50  ', 80, '  30  '],
        '描述': [' Good ', 'Bad', ' Good ', 'Excellent ', ' Bad ']
    }
    df = pd.DataFrame(data)
    df.to_excel('sample_raw_data.xlsx', index=False)
    print("✓ 创建示例文件: sample_raw_data.xlsx")
    
    # 执行清洗
    cleaner = DataCleaner('sample_raw_data.xlsx')
    cleaner.clean_all()
    cleaner.show_preview()
    cleaner.save_to_excel('sample_cleaned_data.xlsx')


def example_2_summarization():
    """示例2: 数据汇总"""
    print("\n" + "="*60)
    print("示例2: 数据汇总")
    print("="*60)
    
    # 使用清洗后的数据
    summarizer = DataSummarizer('sample_cleaned_data.xlsx')
    
    # 按型号汇总销售量和库存量
    summary = summarizer.summarize_by_model(
        group_by='型号',
        sum_columns=['销售量', '库存量']
    )
    
    summarizer.show_preview()
    summarizer.save_summary('sample_summary.xlsx')


def example_3_counting():
    """示例3: 按组计数"""
    print("\n" + "="*60)
    print("示例3: 按组计数")
    print("="*60)
    
    summarizer = DataSummarizer('sample_cleaned_data.xlsx')
    count_result = summarizer.count_by_group('型号')
    print("\n计数结果:")
    print(count_result)


if __name__ == '__main__':
    print("\n" + "#"*60)
    print("# GTM数据清洗库 - 基础使用示例")
    print("#"*60)
    
    # 运行示例
    example_1_basic_cleaning()
    example_2_summarization()
    example_3_counting()
    
    print("\n" + "#"*60)
    print("# 所有示例执行完毕")
    print("# 生成的文件:")
    print("#  - sample_raw_data.xlsx (原始数据)")
    print("#  - sample_cleaned_data.xlsx (清洗后数据)")
    print("#  - sample_summary.xlsx (汇总数据)")
    print("#"*60)
