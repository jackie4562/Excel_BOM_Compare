#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Excel BOM 交叉比较工具
用于对Excel文件中的多个列进行交叉比较,查找各列中的缺失项
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import os
from datetime import datetime


class ExcelBOMComparer:
    """Excel BOM 比较器类"""

    def __init__(self, excel_path):
        """
        初始化比较器

        Args:
            excel_path: Excel文件路径
        """
        self.excel_path = excel_path  # Excel文件路径
        self.workbook = None  # 工作簿对象
        self.sheet = None  # 工作表对象

    def load_excel(self):
        """加载Excel文件"""
        try:
            print(f"正在加载Excel文件: {self.excel_path}")
            self.workbook = openpyxl.load_workbook(self.excel_path)  # 加载工作簿
            self.sheet = self.workbook.active  # 获取活动工作表
            print(f"成功加载工作表: {self.sheet.title}")
            return True
        except FileNotFoundError:
            print(f"错误: 找不到文件 {self.excel_path}")
            return False
        except Exception as e:
            print(f"错误: 加载文件失败 - {str(e)}")
            return False

    def get_column_data(self, column_letter, start_row=2):
        """
        获取指定列的数据

        Args:
            column_letter: 列字母(如'A', 'B', 'C')
            start_row: 开始读取的行号(默认从第2行开始,跳过表头)

        Returns:
            set: 包含该列所有非空数据的集合
        """
        data_set = set()  # 使用集合自动去重
        column_name = self.sheet[f'{column_letter}1'].value  # 获取列标题

        print(f"正在读取列 {column_letter} ({column_name})...")

        max_row = self.sheet.max_row  # 获取最大行号

        for row in range(start_row, max_row + 1):
            cell = self.sheet[f'{column_letter}{row}']  # 获取单元格
            value = cell.value  # 获取单元格值

            # 处理单元格值
            if value is not None and value != '':
                # 转换为字符串并去除前后空格
                str_value = str(value).strip()

                # 如果值不为空,添加到集合中
                if str_value:
                    data_set.add(str_value)

        print(f"  列 {column_letter} 共有 {len(data_set)} 个唯一值")
        return data_set

    def compare_columns(self, columns, start_row=2):
        """
        比较多个列,找出各列的缺失项

        Args:
            columns: 要比较的列字母列表,如 ['A', 'B', 'C']
            start_row: 开始读取的行号

        Returns:
            dict: 比较结果字典
        """
        print("\n" + "="*50)
        print("开始比较列数据...")
        print("="*50 + "\n")

        # 读取所有列的数据
        column_data = {}  # 存储各列数据的字典
        for col in columns:
            column_data[col] = self.get_column_data(col, start_row)

        # 计算各列的缺失项
        results = {}  # 存储比较结果

        for col in columns:
            # 获取其他所有列的并集
            other_columns_union = set()  # 其他列的并集
            for other_col in columns:
                if other_col != col:
                    other_columns_union = other_columns_union.union(column_data[other_col])

            # 找出当前列中缺失的项(存在于其他列但不在当前列)
            missing_items = other_columns_union - column_data[col]

            # 存储结果
            results[col] = {
                'column_name': self.sheet[f'{col}1'].value,  # 列名
                'total_items': len(column_data[col]),  # 该列总项数
                'missing_items': sorted(missing_items),  # 缺失项列表(排序)
                'missing_count': len(missing_items)  # 缺失项数量
            }

        return results

    def print_results(self, results):
        """
        打印比较结果到控制台

        Args:
            results: 比较结果字典
        """
        print("\n" + "="*50)
        print("比较结果汇总")
        print("="*50 + "\n")

        for col, data in results.items():
            print(f"列 {col} ({data['column_name']}):")
            print(f"  总项数: {data['total_items']}")
            print(f"  缺失项数: {data['missing_count']}")

            if data['missing_count'] > 0:
                print(f"  缺失的项目:")
                for item in data['missing_items']:
                    print(f"    - {item}")
            else:
                print(f"  [OK] 没有缺失项!")
            print()

    def save_results_to_excel(self, results, output_path=None):
        """
        将比较结果保存到新的Excel文件

        Args:
            results: 比较结果字典
            output_path: 输出文件路径(可选)
        """
        if output_path is None:
            # 生成默认输出文件名
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = os.path.splitext(os.path.basename(self.excel_path))[0]
            output_path = f"Demo_Files/{base_name}_比较结果_{timestamp}.xlsx"

        # 确保输出目录存在
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        print(f"\n正在保存结果到: {output_path}")

        # 创建新的工作簿
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "比较结果"

        # 设置表头样式
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")

        # 写入表头
        headers = ["列标识", "列名", "总项数", "缺失项数", "缺失的项目"]
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')

        # 写入数据
        row_idx = 2
        for col, data in sorted(results.items()):
            ws.cell(row=row_idx, column=1, value=col)
            ws.cell(row=row_idx, column=2, value=data['column_name'])
            ws.cell(row=row_idx, column=3, value=data['total_items'])
            ws.cell(row=row_idx, column=4, value=data['missing_count'])

            # 将缺失项列表转换为字符串
            missing_items_str = "\n".join(data['missing_items']) if data['missing_items'] else "无"
            cell = ws.cell(row=row_idx, column=5, value=missing_items_str)
            cell.alignment = Alignment(wrap_text=True, vertical='top')

            # 如果有缺失项,标记为红色
            if data['missing_count'] > 0:
                for col_idx in range(1, 6):
                    ws.cell(row=row_idx, column=col_idx).font = Font(color="FF0000")

            row_idx += 1

        # 调整列宽
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 50

        # 保存文件
        wb.save(output_path)
        print(f"[OK] 结果已保存!")

        return output_path


def main():
    """主函数"""
    print("="*50)
    print("Excel BOM 交叉比较工具")
    print("="*50 + "\n")

    # 1. 获取要比较的Excel文件路径
    excel_path = input("请输入Excel文件路径(或直接回车使用测试文件): ").strip()

    if not excel_path:
        # 使用默认测试文件
        excel_path = "Test_Files/sample_bom.xlsx"
        print(f"使用测试文件: {excel_path}")

    # 2. 检查文件是否存在
    if not os.path.exists(excel_path):
        print(f"\n错误: 文件不存在: {excel_path}")
        print("提示: 请先创建测试文件或指定正确的文件路径")
        return

    # 3. 创建比较器对象
    comparer = ExcelBOMComparer(excel_path)

    # 4. 加载Excel文件
    if not comparer.load_excel():
        return

    # 5. 获取要比较的列
    print("\n请输入要比较的列(用逗号分隔,如: A,B,C)")
    columns_input = input("列标识: ").strip().upper()

    if not columns_input:
        # 使用默认列
        columns = ['A', 'B', 'C']
        print(f"使用默认列: {', '.join(columns)}")
    else:
        columns = [col.strip() for col in columns_input.split(',')]

    # 6. 执行比较
    results = comparer.compare_columns(columns)

    # 7. 显示结果
    comparer.print_results(results)

    # 8. 保存结果到Excel
    output_path = comparer.save_results_to_excel(results)

    print("\n" + "="*50)
    print("处理完成!")
    print("="*50)


if __name__ == "__main__":
    main()
