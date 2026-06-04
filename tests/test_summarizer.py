"""数据汇总模块测试"""

import unittest
import pandas as pd
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gtm_cleaner import DataSummarizer


class TestDataSummarizer(unittest.TestCase):
    """数据汇总测试类"""
    
    @classmethod
    def setUpClass(cls):
        """创建测试数据"""
        test_data = {
            '型号': ['Model-A', 'Model-B', 'Model-A', 'Model-C'],
            '销售量': [100, 200, 100, 150],
            '库存': [50, 30, 50, 80]
        }
        test_df = pd.DataFrame(test_data)
        cls.test_file = 'test_summary_data.xlsx'
        test_df.to_excel(cls.test_file, index=False)
    
    @classmethod
    def tearDownClass(cls):
        """清理测试文件"""
        if os.path.exists(cls.test_file):
            os.remove(cls.test_file)
    
    def test_initialization(self):
        """测试初始化"""
        summarizer = DataSummarizer(self.test_file)
        self.assertEqual(len(summarizer.df), 4)
    
    def test_summarize_by_model(self):
        """测试按型号汇总"""
        summarizer = DataSummarizer(self.test_file)
        summary = summarizer.summarize_by_model(
            group_by='型号',
            sum_columns=['销售量', '库存']
        )
        self.assertEqual(len(summary), 3)  # Model-A, Model-B, Model-C
    
    def test_count_by_group(self):
        """测试按组计数"""
        summarizer = DataSummarizer(self.test_file)
        count = summarizer.count_by_group('型号')
        self.assertEqual(len(count), 3)


if __name__ == '__main__':
    unittest.main()
