# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

这是一个Excel BOM(物料清单)交叉比较工具,用于对Excel文件中特定列进行交叉比较,查找各列中的缺失项。

## 核心功能

1. **列交叉比较**: 对Excel文件中的多个列进行交叉比较
2. **缺失项识别**: 查找并报告每个列中相对于其他列的缺失项
3. **数据预处理**:
   - 统一单元格格式
   - 对于以"0"开头的内容,将其转换为文本格式(防止Excel自动去除前导零)

## 项目结构

按照以下标准结构组织代码:

```
项目根目录/
├── CLAUDE.md           # 项目说明文档
├── README.md           # 用户文档
├── main.py             # 主程序入口
├── requirements.txt    # Python依赖包
├── config/             # 配置文件目录
├── Test_Files/         # 测试用Excel文件
├── Demo_Files/         # 示例和演示文件
└── docs/               # 详细文档
```

## 技术要求

- **Python版本**: Python 3.7+
- **核心库**:
  - `openpyxl` 或 `pandas` 用于Excel文件处理
  - 优先使用Python标准库
  - 避免复杂的第三方依赖

## 数据处理规则

### 单元格格式化
- 所有单元格内容统一为字符串类型进行比较
- **特殊处理**: 以"0"开头的内容(如"001", "0123")必须保持为文本格式
- 忽略前后空白字符
- 空单元格和None值需要统一处理

### 比较逻辑
- 执行列与列之间的双向比较
- 生成缺失项报告,清楚标识哪个列缺少哪些项
- 支持多列同时比较

## 代码规范

- 所有代码必须包含中文注释
- 函数和类需要中文docstring说明
- 变量名使用有意义的英文,注释用中文解释
- 遵循PEP 8代码风格
- 优先考虑代码可读性而非性能优化

## 常用命令

### 运行主程序
```bash
python main.py
```

### 安装依赖
```bash
pip install -r requirements.txt
```

### 运行测试
```bash
python -m pytest Test_Files/
```

## 开发注意事项

1. **错误处理**: 必须处理文件不存在、格式错误、空文件等异常情况
2. **用户友好**: 提供清晰的进度提示和错误信息
3. **文件备份**: 在处理Excel文件前提醒用户备份
4. **内存管理**: 对于大型Excel文件,考虑分块处理
5. **输出格式**: 比较结果应该清晰易读,可以输出为Excel或CSV格式
