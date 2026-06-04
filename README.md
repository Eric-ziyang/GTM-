# GTM 数据清洗库

用于Excel数据清洗和匹配的自动化Python脚本库。

## 功能特性

- ✅ **数据清洗**
  - 去除空格（行首行尾和多余空格）
  - 统一格式（文本、数字、日期等）
  - 删除重复行
  - 标准化数据类型

- ✅ **数据汇总**
  - 按型号汇总销售量
  - 按型号汇总库存量
  - 生成汇总报告

- ✅ **数据匹配**
  - 精确匹配
  - 跨表格数据关联
  - 匹配结果验证

## 支持格式

- `.xlsx` - Excel工作簿

## 安装

```bash
# 克隆仓库
git clone https://github.com/Eric-ziyang/GTM数据清洗库.git
cd GTM数据清洗库

# 创建虚拟环境（推荐）
python -m venv venv
source venv/bin/activate  # Windows: venv\\Scripts\\activate

# 安装依赖
pip install -r requirements.txt
```

## 快速开始

### 基础使用

```python
from gtm_cleaner import DataCleaner, DataMatcher, DataSummarizer

# 1. 数据清洗
cleaner = DataCleaner('input.xlsx')
cleaner.clean_all()  # 执行所有清洗操作
cleaner.save_to_excel('cleaned.xlsx')

# 2. 数据汇总
summarizer = DataSummarizer('cleaned.xlsx')
summary = summarizer.summarize_by_model(
    group_by='型号',
    sum_columns=['销售量', '库存量']
)
summarizer.save_summary('summary.xlsx')

# 3. 数据匹配
matcher = DataMatcher('cleaned.xlsx')
matched = matcher.exact_match(
    left_file='inventory.xlsx',
    right_file='sales.xlsx',
    match_key='型号'
)
matcher.save_result('matched.xlsx')
```

## 项目结构

```
GTM数据清洗库/
├── README.md                      # 项目说明
├── requirements.txt               # 依赖列表
├── gtm_cleaner/
│   ├── __init__.py
│   ├── cleaner.py                # 数据清洗模块
│   ├── matcher.py                # 数据匹配模块
│   ├── summarizer.py             # 数据汇总模块
│   └── utils.py                  # 工具函数
├── examples/
│   ├── example_basic.py           # 基础示例
│   └── example_workflow.py        # 完整工作流示例
└── tests/
    ├── test_cleaner.py
    ├── test_matcher.py
    └── test_summarizer.py
```

## 核心模块

### DataCleaner - 数据清洗

清洁Excel数据，支持以下操作：
- `remove_whitespace()` - 去除前后空格和多余空格
- `standardize_format()` - 统一数据格式
- `remove_duplicates()` - 删除重复行
- `fill_missing_values()` - 填充缺失值
- `clean_all()` - 执行所有清洗操作

### DataSummarizer - 数据汇总

按指定字段汇总数据：
- `summarize_by_model()` - 按型号汇总
- `count_by_group()` - 按组计数
- `pivot_summary()` - 生成透视表

### DataMatcher - 数据匹配

执行精确匹配操作：
- `exact_match()` - 精确匹配两个数据源
- `match_on_columns()` - 在不同列名上进行匹配
- `validate_match()` - 验证匹配结果

## 使用示例

### 示例1：清洗数据

```python
from gtm_cleaner import DataCleaner

cleaner = DataCleaner('raw_data.xlsx')
cleaner.remove_whitespace()      # 去空格
cleaner.standardize_format()     # 统一格式
cleaner.remove_duplicates()      # 删除重复
cleaner.save_to_excel('cleaned_data.xlsx')
```

### 示例2：汇总销售数据

```python
from gtm_cleaner import DataSummarizer

summarizer = DataSummarizer('cleaned_data.xlsx')
summary = summarizer.summarize_by_model(
    group_by='型号',
    sum_columns=['销售量', '库存量']
)
summarizer.save_summary('sales_summary.xlsx')
```

### 示例3：匹配两个表格

```python
from gtm_cleaner import DataMatcher

matcher = DataMatcher('cleaned_data.xlsx')
matched = matcher.exact_match(
    left_file='inventory.xlsx',
    right_file='sales.xlsx',
    match_key='型号',
    how='inner'
)
matcher.validate_match()
matcher.save_result('matched_result.xlsx')
```

## 运行测试

```bash
# 运行所有测试
python -m pytest tests/

# 运行特定测试
python -m pytest tests/test_cleaner.py -v
```

## 运行示例

```bash
# 运行基础示例
python examples/example_basic.py

# 运行完整工作流示例
python examples/example_workflow.py
```

## 许可证

MIT

## 联系方式

如有问题，请提交Issue或Pull Request
