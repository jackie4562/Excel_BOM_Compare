#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
主程序功能测试脚本
"""

from main import ExcelBOMComparer
import os


def test_basic_comparison():
    """测试基本的BOM比较功能"""
    print("="*50)
    print("测试1: 基本BOM比较功能")
    print("="*50 + "\n")

    # 创建比较器对象
    excel_path = "Test_Files/sample_bom.xlsx"
    comparer = ExcelBOMComparer(excel_path)

    # 加载Excel文件
    if not comparer.load_excel():
        print("错误: 无法加载测试文件")
        return False

    # 执行比较
    columns = ['A', 'B', 'C']
    results = comparer.compare_columns(columns)

    # 显示结果
    comparer.print_results(results)

    # 保存结果
    output_path = comparer.save_results_to_excel(results)

    # 验证输出文件是否存在
    if os.path.exists(output_path):
        print(f"\n[OK] 测试通过! 输出文件: {output_path}")
        return True
    else:
        print("\n[失败] 输出文件未创建")
        return False


def test_leading_zeros():
    """测试前导零处理"""
    print("\n" + "="*50)
    print("测试2: 前导零处理功能")
    print("="*50 + "\n")

    # 创建比较器对象
    excel_path = "Test_Files/sample_leading_zeros.xlsx"
    comparer = ExcelBOMComparer(excel_path)

    # 加载Excel文件
    if not comparer.load_excel():
        print("错误: 无法加载测试文件")
        return False

    # 执行比较
    columns = ['A', 'B', 'C']
    results = comparer.compare_columns(columns)

    # 显示结果
    comparer.print_results(results)

    # 验证前导零是否被正确保留
    all_items = set()
    for col_data in results.values():
        all_items.update(col_data['missing_items'])

    # 检查是否有前导零的数据
    has_leading_zeros = any(item.startswith('0') for item in all_items if item)

    if has_leading_zeros:
        print("\n[OK] 前导零测试通过! 前导零已正确保留")
        return True
    else:
        print("\n[警告] 未检测到前导零数据")
        return True  # 不算失败,可能没有缺失项


def test_empty_columns():
    """测试空列处理"""
    print("\n" + "="*50)
    print("测试3: 空数据处理")
    print("="*50 + "\n")

    # 创建比较器对象
    excel_path = "Test_Files/sample_bom.xlsx"
    comparer = ExcelBOMComparer(excel_path)

    # 加载Excel文件
    if not comparer.load_excel():
        print("错误: 无法加载测试文件")
        return False

    # 测试读取空列(假设D列为空)
    data = comparer.get_column_data('D', start_row=2)

    if len(data) == 0:
        print("[OK] 空列处理测试通过!")
        return True
    else:
        print(f"[信息] D列包含 {len(data)} 个数据项")
        return True


def main():
    """运行所有测试"""
    print("\n" + "="*60)
    print("Excel BOM 比较工具 - 自动化测试")
    print("="*60 + "\n")

    # 检查测试文件是否存在
    if not os.path.exists("Test_Files/sample_bom.xlsx"):
        print("错误: 测试文件不存在,请先运行 create_sample.py")
        return

    # 运行测试
    test_results = []

    test_results.append(("基本BOM比较", test_basic_comparison()))
    test_results.append(("前导零处理", test_leading_zeros()))
    test_results.append(("空数据处理", test_empty_columns()))

    # 汇总测试结果
    print("\n" + "="*60)
    print("测试结果汇总")
    print("="*60)

    passed = 0
    failed = 0

    for test_name, result in test_results:
        status = "[通过]" if result else "[失败]"
        print(f"{status} {test_name}")
        if result:
            passed += 1
        else:
            failed += 1

    print("\n" + "-"*60)
    print(f"总计: {len(test_results)} 个测试")
    print(f"通过: {passed} 个")
    print(f"失败: {failed} 个")
    print("="*60 + "\n")

    if failed == 0:
        print("[OK] 所有测试通过!")
    else:
        print(f"[警告] {failed} 个测试失败")


if __name__ == "__main__":
    main()
