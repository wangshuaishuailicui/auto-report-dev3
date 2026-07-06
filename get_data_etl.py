# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import os

from openpyxl import load_workbook
from datetime import datetime

# 新文件名优先；保留旧前缀兼容历史文件
MEMBER_OPS_FILE_PREFIXES = ("会员运营指标", "会员运营看板")
SUCCESS = 1
FAILURE = 2


def _ensure_dir(path):
    os.makedirs(path, exist_ok=True)


def _list_xlsx_files(raw_file_path):
    if not os.path.isdir(raw_file_path):
        print(f"❌ 源文件目录不存在：{raw_file_path}")
        return []
    return [
        filename for filename in os.listdir(raw_file_path)
        if filename.endswith(".xlsx") and not filename.startswith("~$")
    ]


def _find_excel_by_prefix(raw_file_path, prefixes, label):
    for filename in _list_xlsx_files(raw_file_path):
        if any(filename.startswith(prefix) for prefix in prefixes):
            return os.path.join(raw_file_path, filename)

    prefix_desc = "' 或 '".join(prefixes)
    print(f"❌ 未找到以'{prefix_desc}'开头的.xlsx文件！（{label}）")
    return None


def _find_member_ops_file(raw_file_path):
    return _find_excel_by_prefix(raw_file_path, MEMBER_OPS_FILE_PREFIXES, "会员运营指标")


def _extract_sheets_and_save(source_file, output_file, target_sheet_names, task_name):
    wb = None
    try:
        wb = load_workbook(source_file, data_only=False)

        existing_target_sheets = [
            sheet for sheet in target_sheet_names if sheet in wb.sheetnames
        ]
        missing_target_sheets = [
            sheet for sheet in target_sheet_names if sheet not in wb.sheetnames
        ]

        if missing_target_sheets:
            print(f"⚠️  {task_name}源文件中未找到以下sheet：{', '.join(missing_target_sheets)}")
        if not existing_target_sheets:
            print(f"❌ {task_name}源文件中未找到任何目标sheet，终止保存！")
            return FAILURE

        for sheet_name in list(wb.sheetnames):
            if sheet_name not in target_sheet_names:
                wb.remove(wb[sheet_name])

        _ensure_dir(os.path.dirname(output_file))
        wb.save(output_file)
        print("✅ 文件处理成功！")
        print(f"   源文件：{source_file}")
        print(f"   新文件：{output_file}")
        print(f"   保留的sheet：{', '.join(existing_target_sheets)}")
        return SUCCESS
    except Exception as e:
        print(f"❌ {task_name}处理文件时出错：{e}")
        return FAILURE
    finally:
        if wb is not None:
            wb.close()


def find_and_save_excel_1(raw_file_path, etl_file_path):
    """
    查找以"会员运营指标"开头的Excel文件，提取指定sheet并另存为指定格式
    """
    target_file = _find_member_ops_file(raw_file_path)
    if not target_file:
        return FAILURE

    current_date = datetime.now().strftime("%Y-%m-%d")
    new_file_path = os.path.join(etl_file_path, f"会员运营指标_MTD {current_date}.xlsx")
    return _extract_sheets_and_save(
        target_file,
        new_file_path,
        ["会员运营指标_MTD", "会员运营指标_WTD"],
        "会员运营指标",
    )


def find_and_save_excel_2(raw_file_path, etl_file_path):
    """
    从会员运营指标源文件中提取耀黑钻分析sheet
    """
    target_file = _find_member_ops_file(raw_file_path)
    if not target_file:
        return FAILURE

    current_date = datetime.now().strftime("%Y-%m-%d")
    new_file_path = os.path.join(etl_file_path, f"耀黑钻分析_MTD {current_date}.xlsx")
    return _extract_sheets_and_save(
        target_file,
        new_file_path,
        ["耀黑钻分析_MTD", "耀黑钻分析_WTD"],
        "耀黑钻分析",
    )


def find_and_save_excel_3(raw_file_path, etl_file_path):
    """
    查找以"生日券分析"开头的Excel文件，提取指定sheet并另存为指定格式
    """
    target_file = _find_excel_by_prefix(raw_file_path, ("生日券分析",), "生日券分析")
    if not target_file:
        return FAILURE

    current_date = datetime.now().strftime("%Y-%m-%d")
    new_file_path = os.path.join(etl_file_path, f"生日券分析_MTD {current_date}.xlsx")
    return _extract_sheets_and_save(
        target_file,
        new_file_path,
        ["生日券分析_MTD", "生日券分析_WTD"],
        "生日券分析",
    )


def find_and_save_excel_4(raw_file_path, etl_file_path):
    """
    查找以"企业微信分析"开头的Excel文件，提取指定sheet并另存为指定格式
    """
    target_file = _find_excel_by_prefix(raw_file_path, ("企业微信分析",), "企业微信分析")
    if not target_file:
        return FAILURE

    current_date = datetime.now().strftime("%Y-%m-%d")
    new_file_path = os.path.join(etl_file_path, f"企业微信分析_MTD {current_date}.xlsx")
    return _extract_sheets_and_save(
        target_file,
        new_file_path,
        ["企业微信分析_MTD", "企业微信分析_WTD"],
        "企业微信分析",
    )


def find_and_save_excel_5(raw_file_path, analyze_file_path):
    target_file = _find_member_ops_file(raw_file_path)
    if not target_file:
        return FAILURE

    _ensure_dir(analyze_file_path)
    new_file_path = os.path.join(analyze_file_path, "data.xlsx")

    wb = None
    try:
        wb = load_workbook(target_file, data_only=False)
        wb.save(new_file_path)
        print("✅ 文件处理成功！")
        print(f"   源文件：{target_file}")
        print(f"   新文件：{new_file_path}")
        return SUCCESS
    except Exception as e:
        print(f"❌ 生成 analyze_data/data.xlsx 时出错：{e}")
        return FAILURE
    finally:
        if wb is not None:
            wb.close()


def data_etl_total():
    raw_file_path = "./raw_data"
    etl_file_path = "./etl_data"
    analyze_file_path = "./analyze_data"

    _ensure_dir(raw_file_path)
    _ensure_dir(etl_file_path)
    _ensure_dir(analyze_file_path)

    required_steps = [
        ("会员运营指标", find_and_save_excel_1(raw_file_path, etl_file_path)),
        ("耀黑钻分析", find_and_save_excel_2(raw_file_path, etl_file_path)),
        ("分析主文件", find_and_save_excel_5(raw_file_path, analyze_file_path)),
    ]
    optional_steps = [
        ("生日券分析", find_and_save_excel_3(raw_file_path, etl_file_path)),
        ("企业微信分析", find_and_save_excel_4(raw_file_path, etl_file_path)),
    ]

    failed_required = [name for name, result in required_steps if result != SUCCESS]
    if failed_required:
        print(f"❌ 数据处理失败，以下必需步骤未完成：{', '.join(failed_required)}")
        return FAILURE

    for name, result in optional_steps:
        if result != SUCCESS:
            print(f"⚠️ 可选步骤未生成：{name}（不影响邮件正文，对应附件可能缺失）")

    print("✅ 必需数据处理步骤已完成")
    return SUCCESS


if __name__ == "__main__":
    data_etl_total()
