#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
创建示例Excel测试文件的辅助脚本
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import os


def create_sample_excel():
    """创建示例BOM Excel文件"""

    # 创建新的工作簿
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOM比较示例"

    # 设置表头样式
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)

    # 定义表头
    headers = ["供应商A", "供应商B", "供应商C"]

    # 写入表头
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # 定义示例数据
    # 供应商A的物料清单
    supplier_a = ["M001", "M002", "M003", "M005", "M007", "M008", "M010"]

    # 供应商B的物料清单(缺少M002和M010,但有M004和M006)
    supplier_b = ["M001", "M003", "M004", "M005", "M006", "M007", "M008"]

    # 供应商C的物料清单(缺少M005和M007,但有M004和M009)
    supplier_c = ["M001", "M002", "M003", "M004", "M006", "M008", "M009", "M010"]

    # 写入数据
    max_rows = max(len(supplier_a), len(supplier_b), len(supplier_c))

    for row_idx in range(max_rows):
        # 供应商A列
        if row_idx < len(supplier_a):
            ws.cell(row=row_idx + 2, column=1, value=supplier_a[row_idx])

        # 供应商B列
        if row_idx < len(supplier_b):
            ws.cell(row=row_idx + 2, column=2, value=supplier_b[row_idx])

        # 供应商C列
        if row_idx < len(supplier_c):
            ws.cell(row=row_idx + 2, column=3, value=supplier_c[row_idx])

    # 调整列宽
    for col in ['A', 'B', 'C']:
        ws.column_dimensions[col].width = 15

    # 确保Test_Files目录存在
    os.makedirs("Test_Files", exist_ok=True)

    # 保存文件
    output_path = "Test_Files/sample_bom.xlsx"
    wb.save(output_path)

    print(f"[OK] 示例Excel文件已创建: {output_path}")
    print("\n文件内容说明:")
    print(f"  供应商A: {len(supplier_a)} 个物料")
    print(f"  供应商B: {len(supplier_b)} 个物料")
    print(f"  供应商C: {len(supplier_c)} 个物料")
    print("\n预期比较结果:")
    print("  供应商A 缺少: M004, M006, M009")
    print("  供应商B 缺少: M002, M009, M010")
    print("  供应商C 缺少: M005, M007")


def create_sample_with_leading_zeros():
    """创建包含前导零的示例文件"""

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "前导零测试"

    # 设置表头
    headers = ["编号列A", "编号列B", "编号列C"]
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=header)

    # 包含前导零的数据
    data_a = ["001", "002", "003", "0456", "00789"]
    data_b = ["001", "003", "0456", "00111", "00789"]
    data_c = ["002", "003", "0456", "00111", "00789"]

    # 写入数据时确保保持文本格式
    for row_idx in range(max(len(data_a), len(data_b), len(data_c))):
        if row_idx < len(data_a):
            cell = ws.cell(row=row_idx + 2, column=1, value=data_a[row_idx])
            cell.number_format = '@'  # 设置为文本格式

        if row_idx < len(data_b):
            cell = ws.cell(row=row_idx + 2, column=2, value=data_b[row_idx])
            cell.number_format = '@'

        if row_idx < len(data_c):
            cell = ws.cell(row=row_idx + 2, column=3, value=data_c[row_idx])
            cell.number_format = '@'

    # 调整列宽
    for col in ['A', 'B', 'C']:
        ws.column_dimensions[col].width = 15

    # 保存文件
    output_path = "Test_Files/sample_leading_zeros.xlsx"
    wb.save(output_path)

    print(f"\n[OK] 前导零测试文件已创建: {output_path}")


if __name__ == "__main__":
    print("="*50)
    print("创建示例Excel测试文件")
    print("="*50 + "\n")

    # 创建标准示例文件
    create_sample_excel()

    # 创建前导零测试文件
    create_sample_with_leading_zeros()

    print("\n" + "="*50)
    print("所有测试文件创建完成!")
    print("="*50)
    print("\n现在可以运行: python main.py")
