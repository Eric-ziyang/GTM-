"""数据匹配模块测试"""

import unittest
import pandas as pd
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gtm_cleaner import DataMatcher


class TestDataMatcher(unittest.TestCase):
    """数据匹配测试类"""
    
    @classmethod
    def setUpClass(cls):
        """创建测试数据"""
        # 左表数据
        left_data = {
            '型号': ['Model-A', 'Model-B', 'Model-C'],
            '销售量': [100, 200, 150]
        }
        left_df = pd.DataFrame(left_data)
        cls.left_file = 'test_left.xlsx'
        left_df.to_excel(cls.left_file, index=False)
        
        # 右表数据
        right_data = {
            '型号': ['Model-A', 'Model-B', 'Model-D'],
            '库存': [50, 30, 80]
        }
        right_df = pd.DataFrame(right_data)
        cls.right_file = 'test_right.xlsx'
        right_df.to_excel(cls.right_file, index=False)
    
    @classmethod
    def tearDownClass(cls):
        """清理测试文件"""
        for f in [cls.left_file, cls.right_file]:
            if os.path.exists(f):
                os.remove(f)
    
    def test_exact_match_inner(self):
        """测试内连接匹配"""
        matcher = DataMatcher(self.left_file)
        result = matcher.exact_match(
            left_file=self.left_file,
            right_file=self.right_file,
            match_key='型号',
            how='inner'
        )
        self.assertEqual(len(result), 2)  # Model-A, Model-B
    
    def test_exact_match_left(self):
        """测试左连接匹配"""
        matcher = DataMatcher(self.left_file)
        result = matcher.exact_match(
            left_file=self.left_file,
            right_file=self.right_file,
            match_key='型号',
            how='left'
        )
        self.assertEqual(len(result), 3)  # 左表的所有行


if __name__ == '__main__':
    unittest.main()
