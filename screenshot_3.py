# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import xlwings as xw
import time
import os
import list_etl
import sheet_row_utils
import screenshot_utils


def get_all_analysis_data(excel_path, sheet_name):
    """
    核心数据处理函数：完成表头验证、单元格标红、数据格式化，返回所有分析结果
    :param excel_path: Excel文件路径
    :param sheet_name: 工作表名称
    :return: 字典（含B列对比列表、格式化后专属命名数值、Excel对象）
    """
    app = None
    wb = None
    try:
        app = screenshot_utils.create_excel_app(visible=True)
        wb = screenshot_utils.open_workbook(app, excel_path)
        sht = screenshot_utils.prepare_sheet(wb, sheet_name)

        layout = sheet_row_utils.find_member_ops_section_rows_xlwings(sht)
        offline_row = layout["offline_row"]
        online_row = layout["online_row"]
        omni_row = layout["omni_row"]
        offline_compare_rows = layout["offline_compare_rows"]
        online_compare_rows = layout["online_compare_rows"]
        print(
            "耀黑钻分析布局识别成功："
            f"线下=D{offline_row}, 线上=D{online_row}, 全渠道=D{omni_row}"
        )

        validate_rules = {
            'F2': "消费人数同比",
            'R2': "件单价同比",
            'H2': "销售额同比"
        }
        for cell_addr, expected_val in validate_rules.items():
            actual_val = sht.range(cell_addr).value
            if actual_val != expected_val:
                raise ValueError(f"表头验证失败：{cell_addr} 实际值='{actual_val}'，预期值='{expected_val}'")

        # ---------------------- 2. 辅助函数（核心优化：增强数值判断） ----------------------
        def to_float_safe(val):
            """
            安全转换为浮点数（增强版）：
            - 处理空值/空字符串/全空格字符串
            - 处理百分比字符串（如"12.3%" → 0.123）
            - 非数值/无法转换的返回None
            """
            # 第一步：处理空值/空字符串/全空格
            if val is None or (isinstance(val, str) and val.strip() == ""):
                return None

            # 第二步：处理百分比字符串
            val_str = str(val).strip()
            if val_str.endswith('%'):
                try:
                    return float(val_str.strip('%')) / 100
                except (ValueError, TypeError):
                    return None

            # 第三步：普通数值转换
            try:
                return float(val_str)
            except (ValueError, TypeError):
                return None

        def format_numeric(val, is_ratio=False):
            """
            数值格式化：
            - 普通数值（E13/G13/E19/G19）：四舍五入保留整数
            - 比率（F13/H13/J13/F19/H19）：转百分比+四舍五入保留整数
            - 无有效数值时返回"无有效数值"
            """
            val_float = to_float_safe(val)
            if val_float is None:
                return "无有效数值"
            if is_ratio:
                return f"{round(val_float * 100)}%"  # 比率转百分比（如0.126→13%）
            else:
                return int(round(val_float))  # 普通数值取整（如1234.6→1235）

        h_offline_base = to_float_safe(sht.range(f'H{offline_row}').value)
        if h_offline_base is None:
            raise ValueError(f"对比基准值H{offline_row}无法转换为数字（空值/非数值格式）")

        gmv_ttl_offline_original_list = []
        gmv_ttl_offline_red_list = []

        for row in offline_compare_rows:
            h_cell_addr = f'H{row}'
            h_cell_val = to_float_safe(sht.range(h_cell_addr).value)

            if h_cell_val is None:
                print(f"ℹ️  跳过单元格{h_cell_addr}：无有效数值（值为：{sht.range(h_cell_addr).value}）")
                continue

            b_col_val = sht.range(f'B{row}').value
            h_cell = sht.range(h_cell_addr)

            if h_cell_val <= h_offline_base:
                h_cell.font.color = (255, 0, 0)
                gmv_ttl_offline_red_list.append(b_col_val)
            else:
                gmv_ttl_offline_original_list.append(b_col_val)

        h_online_base = to_float_safe(sht.range(f'H{online_row}').value)
        if h_online_base is None:
            raise ValueError(f"对比基准值H{online_row}无法转换为数字（空值/非数值格式）")

        gmv_ttl_online_original_list = []
        gmv_ttl_online_red_list = []

        for row in online_compare_rows:
            h_cell_addr = f'H{row}'
            h_cell_val = to_float_safe(sht.range(h_cell_addr).value)

            if h_cell_val is None:
                print(f"ℹ️  跳过单元格{h_cell_addr}：无有效数值（值为：{sht.range(h_cell_addr).value}）")
                continue

            b_col_val = sht.range(f'B{row}').value
            h_cell = sht.range(h_cell_addr)

            if h_cell_val <= h_online_base:
                h_cell.font.color = (255, 0, 0)
                gmv_ttl_online_red_list.append(b_col_val)
            else:
                gmv_ttl_online_original_list.append(b_col_val)

        formatted_named_values = {
            "num_user_offline_e13": format_numeric(sht.range(f'E{offline_row}').value),
            "num_user_offline_ratio_f13": format_numeric(sht.range(f'F{offline_row}').value, is_ratio=True),
            "num_gmv_offline_g13": format_numeric(sht.range(f'G{offline_row}').value),
            "num_gmv_offline_ratio_h13": format_numeric(sht.range(f'H{offline_row}').value, is_ratio=True),
            "num_avg_spend_offline_ratio_j13": format_numeric(sht.range(f'J{offline_row}').value, is_ratio=True),
            "num_user_online_e19": format_numeric(sht.range(f'E{online_row}').value),
            "num_user_online_ratio_f19": format_numeric(sht.range(f'F{online_row}').value, is_ratio=True),
            "num_gmv_online_g19": format_numeric(sht.range(f'G{online_row}').value),
            "num_gmv_online_ratio_h19": format_numeric(sht.range(f'H{online_row}').value, is_ratio=True),
            "num_avg_spend_online_ratio_j19": format_numeric(sht.range(f'J{online_row}').value, is_ratio=True)
        }

        return {
            "gmv_ttl_offline_original_list": gmv_ttl_offline_original_list,
            "gmv_ttl_offline_red_list": gmv_ttl_offline_red_list,
            "gmv_ttl_online_original_list": gmv_ttl_online_original_list,
            "gmv_ttl_online_red_list": gmv_ttl_online_red_list,
            "formatted_named_values": formatted_named_values,
            "omni_row": omni_row,
            "sht": sht,
            "app": app,
            "wb": wb
        }

    except Exception as e:
        screenshot_utils.close_excel(app, wb)
        raise e


def capture_excel_area(sht, app, output_img, capture_range="A1:R19"):
    """截图函数：对 Excel 指定区域截图（兼容 Mac/Windows）。"""
    print("\n📸 开始截取图片...")
    img = screenshot_utils.capture_range(sht, capture_range)
    screenshot_utils.save_screenshot(img, output_img)
    print(f"\n📸 截图已保存至：{os.path.abspath(output_img)}")


def screenshot_value_3(excel_file_path, sheet_name, screenshot_putout):
    # 初始化analysis_result，避免finally块报错
    analysis_result = {}

    # ---------------------- 主逻辑执行 ----------------------
    try:
        # 1. 获取所有分析数据（表头验证+标红+格式化）
        analysis_result = get_all_analysis_data(excel_file_path, sheet_name)
        print("✅ 表头验证通过，数据处理完成！")

        # 2. 执行截图操作
        capture_excel_area(
            sht=analysis_result["sht"],
            app=analysis_result["app"],
            output_img=screenshot_putout,
            capture_range=f"A1:R{analysis_result['omni_row']}"
        )

        # 3. 统一打印所有结果（仅在main函数中输出）
        print("\n" + "=" * 80)
        # 打印线下B列对比列表
        print("📌 线下对比结果（H3-H12 vs H13）- B列值：")
        print(
            f"   保持原色的B列值列表：gmv_ttl_offline_original_list = {analysis_result['gmv_ttl_offline_original_list']}")
        print(f"   标红的B列值列表：gmv_ttl_offline_red_list = {analysis_result['gmv_ttl_offline_red_list']}")

        # 打印线上B列对比列表
        print("\n📌 线上对比结果（H14-H17 vs H18）- B列值：")
        print(
            f"   保持原色的B列值列表：gmv_ttl_online_original_list = {analysis_result['gmv_ttl_online_original_list']}")
        print(f"   标红的B列值列表：gmv_ttl_online_red_list = {analysis_result['gmv_ttl_online_red_list']}")

        # 打印格式化后专属命名的数值
        print("\n📌 格式化后专属命名数值：")
        for var_name, value in analysis_result["formatted_named_values"].items():
            print(f"   {var_name} = {value}")
        print("=" * 80)

        # 处理列表为文本格式
        gmv_ttl_offline_red_list = list_etl.etl_list_to_text(analysis_result["gmv_ttl_offline_red_list"])
        gmv_ttl_online_red_list = list_etl.etl_list_to_text(analysis_result["gmv_ttl_online_red_list"])

        # 提取格式化后的数值（转为字符串避免类型问题）
        num_user_offline_e13 = str(analysis_result["formatted_named_values"]['num_user_offline_e13'])
        num_user_offline_ratio_f13 = str(analysis_result["formatted_named_values"]['num_user_offline_ratio_f13'])
        num_gmv_offline_g13 = str(analysis_result["formatted_named_values"]['num_gmv_offline_g13'])
        num_gmv_offline_ratio_h13 = str(analysis_result["formatted_named_values"]['num_gmv_offline_ratio_h13'])
        num_avg_spend_offline_ratio_j13 = str(
            analysis_result["formatted_named_values"]['num_avg_spend_offline_ratio_j13'])
        num_user_online_e19 = str(analysis_result["formatted_named_values"]['num_user_online_e19'])
        num_user_online_ratio_f19 = str(analysis_result["formatted_named_values"]['num_user_online_ratio_f19'])
        num_gmv_online_g19 = str(analysis_result["formatted_named_values"]['num_gmv_online_g19'])
        num_gmv_online_ratio_h19 = str(analysis_result["formatted_named_values"]['num_gmv_online_ratio_h19'])
        num_avg_spend_online_ratio_j19 = str(
            analysis_result["formatted_named_values"]['num_avg_spend_online_ratio_j19'])

        return (
            gmv_ttl_offline_red_list, gmv_ttl_online_red_list,
            num_user_offline_e13, num_user_offline_ratio_f13,
            num_gmv_offline_g13, num_gmv_offline_ratio_h13,
            num_avg_spend_offline_ratio_j13, num_user_online_e19,
            num_user_online_ratio_f19, num_gmv_online_g19,
            num_gmv_online_ratio_h19, num_avg_spend_online_ratio_j19
        )

    except Exception as e:
        print(f"\n❌ 执行出错：{str(e)}")
        raise
    finally:
        screenshot_utils.close_excel(
            analysis_result.get("app"),
            analysis_result.get("wb"),
        )


if __name__ == "__main__":
    excel_file_path = "data.xlsx"  # Excel文件路径
    sheet_name = "耀黑钻分析_MTD"  # 工作表名称
    screenshot_putout = "TTL耀黑钻卡.png"  # 截图保存路径
    screenshot_value_3(excel_file_path, sheet_name, screenshot_putout)