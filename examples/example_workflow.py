"""完整工作流示例

演示完整的数据清洗->汇总->匹配工作流。
"""

import sys
import os
import pandas as pd

# 添加上级目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gtm_cleaner import DataCleaner, DataSummarizer, DataMatcher


def create_sample_data():
    """创建示例数据集"""
    print("\n创建示例数据...")
    
    # 销售数据
    sales_data = {
        '型号': ['  SKU-001  ', 'SKU-002', '  SKU-001  ', 'SKU-003', 'SKU-002', '  SKU-001  '],
        '销售量': [100, 200, 100, 150, 200, 100],
        '销售日期': ['2024-01-01', '2024-01-01', '2024-01-02', '2024-01-02', '2024-01-03', '2024-01-03'],
        '销售员': [' Alice ', 'Bob', ' Alice ', 'Charlie', ' Bob ', ' Alice ']
    }
    sales_df = pd.DataFrame(sales_data)
    sales_df.to_excel('sales_raw.xlsx', index=False)
    print("  ✓ 创建销售数据: sales_raw.xlsx")
    
    # 库存数据
    inventory_data = {
        '型号': ['SKU-001', '  SKU-002  ', 'SKU-003', 'SKU-004'],
        '库存量': [500, 300, 200, 150],
        '仓库': ['北京', '  上海  ', '深圳', ' 广州 ']
    }
    inventory_df = pd.DataFrame(inventory_data)
    inventory_df.to_excel('inventory_raw.xlsx', index=False)
    print("  ✓ 创建库存数据: inventory_raw.xlsx")


def step_1_clean_data():
    """步骤1: 数据清洗"""
    print("\n" + "="*60)
    print("步骤1: 清洗销售数据")
    print("="*60)
    
    cleaner = DataCleaner('sales_raw.xlsx')
    cleaner.clean_all()
    cleaner.save_to_excel('sales_cleaned.xlsx')
    
    print("\n" + "="*60)
    print("步骤1: 清洗库存数据")
    print("="*60)
    
    cleaner = DataCleaner('inventory_raw.xlsx')
    cleaner.clean_all()
    cleaner.save_to_excel('inventory_cleaned.xlsx')


def step_2_summarize_data():
    """步骤2: 数据汇总"""
    print("\n" + "="*60)
    print("步骤2: 汇总销售数据")
    print("="*60)
    
    summarizer = DataSummarizer('sales_cleaned.xlsx')
    summary = summarizer.summarize_by_model(
        group_by='型号',
        sum_columns=['销售量']
    )
    summarizer.show_preview()
    summarizer.save_summary('sales_summary.xlsx')


def step_3_match_data():
    """步骤3: 数据匹配"""
    print("\n" + "="*60)
    print("步骤3: 匹配销售数据和库存数据")
    print("="*60)
    
    matcher = DataMatcher('sales_cleaned.xlsx')
    matched = matcher.exact_match(
        left_file='sales_cleaned.xlsx',
        right_file='inventory_cleaned.xlsx',
        match_key='型号',
        how='inner'
    )
    
    matcher.validate_match()
    matcher.show_preview()
    matcher.save_result('sales_inventory_matched.xlsx')


def main():
    """主函数"""
    print("\n" + "#"*60)
    print("# GTM数据清洗库 - 完整工作流示例")
    print("#"*60)
    
    # 创建示例数据
    create_sample_data()
    
    # 执行工作流
    step_1_clean_data()
    step_2_summarize_data()
    step_3_match_data()
    
    # 显示结果摘要
    print("\n" + "#"*60)
    print("# 工作流执行完毕")
    print("#"*60)
    print("\n生成的结果文件:")
    print("  - sales_cleaned.xlsx: 清洗后的销售数据")
    print("  - inventory_cleaned.xlsx: 清洗后的库存数据")
    print("  - sales_summary.xlsx: 销售数据汇总")
    print("  - sales_inventory_matched.xlsx: 销售和库存匹配结果")
    print("\n" + "#"*60)


if __name__ == '__main__':
    main()
