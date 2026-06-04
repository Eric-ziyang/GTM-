"""数据清洗模块测试"""

import unittest
import pandas as pd
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gtm_cleaner import DataCleaner


class TestDataCleaner(unittest.TestCase):
    """数据清洗测试类"""
    
    @classmethod
    def setUpClass(cls):
        """创建测试数据"""
        test_data = {
            '型号': ['  Model-A  ', 'Model-B', '  Model-A  ', 'Model-C'],
            '销售量': [100, 200, 100, 150],
            '库存': [50, 30, 50, 80]
        }
        test_df = pd.DataFrame(test_data)
        cls.test_file = 'test_data.xlsx'
        test_df.to_excel(cls.test_file, index=False)
    
    @classmethod
    def tearDownClass(cls):
        """清理测试文件"""
        if os.path.exists(cls.test_file):
            os.remove(cls.test_file)
    
    def test_initialization(self):
        """测试初始化"""
        cleaner = DataCleaner(self.test_file)
        self.assertEqual(len(cleaner.df), 4)
        self.assertEqual(len(cleaner.df.columns), 3)
    
    def test_remove_whitespace(self):
        """测试去空格"""
        cleaner = DataCleaner(self.test_file)
        cleaner.remove_whitespace()
        self.assertEqual(cleaner.df['型号'].iloc[0], 'Model-A')
    
    def test_remove_duplicates(self):
        """测试删除重复"""
        cleaner = DataCleaner(self.test_file)
        cleaner.remove_duplicates()
        self.assertLess(len(cleaner.df), 4)
    
    def test_chain_operations(self):
        """测试链式操作"""
        cleaner = DataCleaner(self.test_file)
        result = cleaner.remove_whitespace().remove_duplicates()
        self.assertIsInstance(result, DataCleaner)


if __name__ == '__main__':
    unittest.main()
