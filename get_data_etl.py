# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import os

from openpyxl import load_workbook
from datetime import datetime


def find_and_save_excel_1(raw_file_path, etl_file_path):
    """
    查找以"会员运营看板"开头的Excel文件，提取指定sheet并另存为指定格式
    :param raw_file_path: 源文件所在目录
    :param etl_file_path: 新文件保存目录
    """
    # 1. 查找目标Excel文件
    target_file = None
    for filename in os.listdir(raw_file_path):
        # 筛选：以指定字符开头 + 是xlsx文件
        if filename.startswith("会员运营看板") and filename.endswith(".xlsx"):
            target_file = os.path.join(raw_file_path, filename)
            break  # 找到第一个匹配的文件就停止（如需处理多个可调整逻辑）

    if not target_file:
        print("❌ 未找到以'会员运营看板'开头的Excel文件！")
        return

    # 2. 生成新文件名（带当前日期）
    current_date = datetime.now().strftime("%Y-%m-%d")  # 格式：年-月-日
    new_filename = f"会员运营指标_MTD {current_date}.xlsx"
    new_file_path = os.path.join(etl_file_path, new_filename)

    # 3. 读取文件并提取指定的两个sheet（保留格式）
    try:
        # 读取Excel文件（data_only=False 保留公式，True则只保留计算结果）
        wb = load_workbook(target_file, data_only=False)

        # 关键优化1：定义需要保留的两个目标sheet
        target_sheet_names = ["会员运营指标_MTD", "会员运营指标_WTD"]
        # 检查目标sheet的存在情况
        existing_target_sheets = [sheet for sheet in target_sheet_names if sheet in wb.sheetnames]
        missing_target_sheets = [sheet for sheet in target_sheet_names if sheet not in wb.sheetnames]

        # 提示缺失的sheet（但不终止，保留存在的sheet）
        if missing_target_sheets:
            print(f"⚠️  源文件中未找到以下sheet：{', '.join(missing_target_sheets)}")
        # 若两个sheet都不存在，终止操作
        if not existing_target_sheets:
            print("❌ 源文件中未找到任何目标sheet，终止保存！")
            wb.close()
            return

        # 关键优化2：删除所有非目标sheet（只保留指定的两个）
        # 先转成列表避免遍历过程中sheetnames变化导致的异常
        for sheet_name in list(wb.sheetnames):
            if sheet_name not in target_sheet_names:
                wb.remove(wb[sheet_name])

        # 保存仅包含目标sheet的新文件
        wb.save(new_file_path)
        wb.close()  # 关闭工作簿释放资源
        print(f"✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
        print(f"   保留的sheet：{', '.join(existing_target_sheets)}")
    except Exception as e:
        print(f"❌ 处理文件时出错：{str(e)}")


def find_and_save_excel_2(raw_file_path, etl_file_path):
    """
    查找以"会员运营看板"开头的Excel文件，提取指定sheet并另存为指定格式
    :param raw_file_path: 源文件所在目录
    :param etl_file_path: 新文件保存目录
    """
    # 1. 查找目标Excel文件
    target_file = None
    for filename in os.listdir(raw_file_path):
        # 筛选：以指定字符开头 + 是xlsx文件
        if filename.startswith("会员运营看板") and filename.endswith(".xlsx"):
            target_file = os.path.join(raw_file_path, filename)
            break  # 找到第一个匹配的文件就停止（如需处理多个可调整逻辑）

    if not target_file:
        print("❌ 未找到以'会员运营看板'开头的Excel文件！")
        return

    # 2. 生成新文件名（带当前日期）
    current_date = datetime.now().strftime("%Y-%m-%d")  # 格式：年-月-日
    new_filename = f"耀黑钻分析_MTD {current_date}.xlsx"
    new_file_path = os.path.join(etl_file_path, new_filename)

    # 3. 读取文件并提取指定的两个sheet（保留格式）
    try:
        # 读取Excel文件（data_only=False 保留公式，True则只保留计算结果）
        wb = load_workbook(target_file, data_only=False)

        # 关键优化1：定义需要保留的两个目标sheet
        target_sheet_names = ["耀黑钻分析_MTD", "耀黑钻分析_WTD"]
        # 检查目标sheet的存在情况
        existing_target_sheets = [sheet for sheet in target_sheet_names if sheet in wb.sheetnames]
        missing_target_sheets = [sheet for sheet in target_sheet_names if sheet not in wb.sheetnames]

        # 提示缺失的sheet（但不终止，保留存在的sheet）
        if missing_target_sheets:
            print(f"⚠️  源文件中未找到以下sheet：{', '.join(missing_target_sheets)}")
        # 若两个sheet都不存在，终止操作
        if not existing_target_sheets:
            print("❌ 源文件中未找到任何目标sheet，终止保存！")
            wb.close()
            return

        # 关键优化2：删除所有非目标sheet（只保留指定的两个）
        # 先转成列表避免遍历过程中sheetnames变化导致的异常
        for sheet_name in list(wb.sheetnames):
            if sheet_name not in target_sheet_names:
                wb.remove(wb[sheet_name])

        # 保存仅包含目标sheet的新文件
        wb.save(new_file_path)
        wb.close()  # 关闭工作簿释放资源
        print(f"✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
        print(f"   保留的sheet：{', '.join(existing_target_sheets)}")
    except Exception as e:
        print(f"❌ 处理文件时出错：{str(e)}")

def find_and_save_excel_3(raw_file_path, etl_file_path):
    """
    查找以"会员运营看板"开头的Excel文件，提取指定sheet并另存为指定格式
    :param raw_file_path: 源文件所在目录
    :param etl_file_path: 新文件保存目录
    """
    # 1. 查找目标Excel文件
    target_file = None
    for filename in os.listdir(raw_file_path):
        # 筛选：以指定字符开头 + 是xlsx文件
        if filename.startswith("生日券分析") and filename.endswith(".xlsx"):
            target_file = os.path.join(raw_file_path, filename)
            break  # 找到第一个匹配的文件就停止（如需处理多个可调整逻辑）

    if not target_file:
        print("❌ 未找到以'会员运营看板'开头的Excel文件！")
        return

    # 2. 生成新文件名（带当前日期）
    current_date = datetime.now().strftime("%Y-%m-%d")  # 格式：年-月-日
    new_filename = f"生日券分析_MTD {current_date}.xlsx"
    new_file_path = os.path.join(etl_file_path, new_filename)

    # 3. 读取文件并提取指定的两个sheet（保留格式）
    try:
        # 读取Excel文件（data_only=False 保留公式，True则只保留计算结果）
        wb = load_workbook(target_file, data_only=False)

        # 关键优化1：定义需要保留的两个目标sheet
        target_sheet_names = ["生日券分析_MTD", "生日券分析_WTD"]
        # 检查目标sheet的存在情况
        existing_target_sheets = [sheet for sheet in target_sheet_names if sheet in wb.sheetnames]
        missing_target_sheets = [sheet for sheet in target_sheet_names if sheet not in wb.sheetnames]

        # 提示缺失的sheet（但不终止，保留存在的sheet）
        if missing_target_sheets:
            print(f"⚠️  源文件中未找到以下sheet：{', '.join(missing_target_sheets)}")
        # 若两个sheet都不存在，终止操作
        if not existing_target_sheets:
            print("❌ 源文件中未找到任何目标sheet，终止保存！")
            wb.close()
            return

        # 关键优化2：删除所有非目标sheet（只保留指定的两个）
        # 先转成列表避免遍历过程中sheetnames变化导致的异常
        for sheet_name in list(wb.sheetnames):
            if sheet_name not in target_sheet_names:
                wb.remove(wb[sheet_name])

        # 保存仅包含目标sheet的新文件
        wb.save(new_file_path)
        wb.close()  # 关闭工作簿释放资源
        print(f"✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
        print(f"   保留的sheet：{', '.join(existing_target_sheets)}")
    except Exception as e:
        print(f"❌ 处理文件时出错：{str(e)}")


def find_and_save_excel_4(raw_file_path, etl_file_path):
    """
    查找以"会员运营看板"开头的Excel文件，提取指定sheet并另存为指定格式
    :param raw_file_path: 源文件所在目录
    :param etl_file_path: 新文件保存目录
    """
    # 1. 查找目标Excel文件
    target_file = None
    for filename in os.listdir(raw_file_path):
        # 筛选：以指定字符开头 + 是xlsx文件
        if filename.startswith("企业微信分析") and filename.endswith(".xlsx"):
            target_file = os.path.join(raw_file_path, filename)
            break  # 找到第一个匹配的文件就停止（如需处理多个可调整逻辑）

    if not target_file:
        print("❌ 未找到以'会员运营看板'开头的Excel文件！")
        return

    # 2. 生成新文件名（带当前日期）
    current_date = datetime.now().strftime("%Y-%m-%d")  # 格式：年-月-日
    new_filename = f"企业微信分析_MTD {current_date}.xlsx"
    new_file_path = os.path.join(etl_file_path, new_filename)

    # 3. 读取文件并提取指定的两个sheet（保留格式）
    try:
        # 读取Excel文件（data_only=False 保留公式，True则只保留计算结果）
        wb = load_workbook(target_file, data_only=False)

        # 关键优化1：定义需要保留的两个目标sheet
        target_sheet_names = ["企业微信分析_MTD", "企业微信分析_WTD"]
        # 检查目标sheet的存在情况
        existing_target_sheets = [sheet for sheet in target_sheet_names if sheet in wb.sheetnames]
        missing_target_sheets = [sheet for sheet in target_sheet_names if sheet not in wb.sheetnames]

        # 提示缺失的sheet（但不终止，保留存在的sheet）
        if missing_target_sheets:
            print(f"⚠️  源文件中未找到以下sheet：{', '.join(missing_target_sheets)}")
        # 若两个sheet都不存在，终止操作
        if not existing_target_sheets:
            print("❌ 源文件中未找到任何目标sheet，终止保存！")
            wb.close()
            return

        # 关键优化2：删除所有非目标sheet（只保留指定的两个）
        # 先转成列表避免遍历过程中sheetnames变化导致的异常
        for sheet_name in list(wb.sheetnames):
            if sheet_name not in target_sheet_names:
                wb.remove(wb[sheet_name])

        # 保存仅包含目标sheet的新文件
        wb.save(new_file_path)
        wb.close()  # 关闭工作簿释放资源
        print(f"✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
        print(f"   保留的sheet：{', '.join(existing_target_sheets)}")
    except Exception as e:
        print(f"❌ 处理文件时出错：{str(e)}")

def find_and_save_excel_5(raw_file_path, analyze_file_path):
    target_file = None
    for filename in os.listdir(raw_file_path):
        # 关键修改1：拼接源文件路径时用raw_file_path，而非etl_file_path
        if filename.startswith("会员运营看板") and filename.endswith(".xlsx"):
            target_file = os.path.join(raw_file_path, filename)
            break  # 找到第一个匹配文件即停止

    # 移除无效的.xls兼容逻辑（openpyxl不支持.xls格式，避免误导）
    if not target_file:
        print("❌ 未找到以'会员运营看板'开头的.xlsx格式Excel文件！")
        return

    # 2. 确保保存目录存在（避免保存时因目录不存在报错）
    os.makedirs(analyze_file_path, exist_ok=True)

    # 3. 定义新文件路径（保存为data.xlsx）
    new_file_path = os.path.join(analyze_file_path, "data.xlsx")

    # 4. 读取并保存文件（保留所有格式），恢复异常处理
    try:
        # data_only=False 保留公式，True仅保留计算结果
        wb = load_workbook(target_file, data_only=False)
        # 原格式另存为data.xlsx
        wb.save(new_file_path)
        wb.close()
        print(f"✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
    except Exception as e:
        print(f"❌ 处理文件时出错：{str(e)}")


def data_etl_total():
    try:
        raw_file_path = "./raw_data"  # 源文件目录
        etl_file_path = "./etl_data"  # 新文件保存目录
        analyze_file_path = "./analyze_data"
        # 确保保存目录存在（新增：避免目录不存在导致保存失败）
        os.makedirs(etl_file_path, exist_ok=True)
        find_and_save_excel_1(raw_file_path, etl_file_path)
        find_and_save_excel_2(raw_file_path, etl_file_path)
        find_and_save_excel_3(raw_file_path, etl_file_path)
        find_and_save_excel_4(raw_file_path, etl_file_path)
        find_and_save_excel_5(raw_file_path, analyze_file_path)
        return 1
    except :
        return 2




if __name__ == "__main__":
    # 执行主逻辑（如需指定其他目录，修改参数即可）
    raw_file_path = "./raw_data"  # 源文件目录
    etl_file_path = "./etl_data"  # 新文件保存目录
    analyze_file_path = "./analyze_data"
    # 确保保存目录存在（新增：避免目录不存在导致保存失败）
    os.makedirs(etl_file_path, exist_ok=True)
    find_and_save_excel_1(raw_file_path, etl_file_path)
    find_and_save_excel_2(raw_file_path, etl_file_path)
    find_and_save_excel_3(raw_file_path, etl_file_path)
    find_and_save_excel_4(raw_file_path, etl_file_path)
    find_and_save_excel_5(raw_file_path, analyze_file_path)