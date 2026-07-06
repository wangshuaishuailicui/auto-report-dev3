# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import xlwings as xw
from PIL import ImageGrab
import time
import os
import list_etl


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
        # 初始化Excel应用（可见模式，便于调试）
        app = xw.App(visible=True)
        wb = app.books.open(os.path.abspath(excel_path))
        sht = wb.sheets[sheet_name]

        # ---------------------- 1. 表头验证 ----------------------
        validate_rules = {
            'F2': "消费人数同比",
            'D13': "线下",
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

        # ---------------------- 3. 第一组对比：H3-H12 vs H13（B列值）（核心修改：范围扩展到H12） ----------------------
        # 基准值：H13（先验证基准值有效性）
        h13_base = to_float_safe(sht.range('H13').value)
        if h13_base is None:
            raise ValueError("对比基准值H13无法转换为数字（空值/非数值格式）")

        # 初始化B列值列表（严格对应命名要求）
        gmv_ttl_offline_original_list = []  # H3-H12 > H13 → 保持原色的B列值
        gmv_ttl_offline_red_list = []  # H3-H12 ≤ H13 → 标红的B列值

        # 修改1：range(3,13) → 遍历H3到H12行（range左闭右开，3-13对应3-12行）
        for row in range(3, 13):
            h_cell_addr = f'H{row}'
            h_cell_val = to_float_safe(sht.range(h_cell_addr).value)

            # 修改2：增强跳过逻辑 → 无有效数值直接跳过，打印提示（便于调试）
            if h_cell_val is None:
                print(f"ℹ️  跳过单元格{h_cell_addr}：无有效数值（值为：{sht.range(h_cell_addr).value}）")
                continue

                # 获取对应行的B列值（核心：仅收集B列值）
            b_col_val = sht.range(f'B{row}').value
            h_cell = sht.range(h_cell_addr)

            if h_cell_val <= h13_base:
                h_cell.font.color = (255, 0, 0)  # 标红
                gmv_ttl_offline_red_list.append(b_col_val)
            else:
                gmv_ttl_offline_original_list.append(b_col_val)

        # ---------------------- 4. 第二组对比：H14-H17 vs H18（B列值）（增强跳过逻辑） ----------------------
        # 基准值：H18（验证有效性）
        h18_base = to_float_safe(sht.range('H18').value)
        if h18_base is None:
            raise ValueError("对比基准值H18无法转换为数字（空值/非数值格式）")

        # 初始化B列值列表（严格对应命名要求）
        gmv_ttl_online_original_list = []  # H14-H17 > H18 → 保持原色的B列值
        gmv_ttl_online_red_list = []  # H14-H17 ≤ H18 → 标红的B列值

        for row in range(14, 18):  # 遍历H14到H17行
            h_cell_addr = f'H{row}'
            h_cell_val = to_float_safe(sht.range(h_cell_addr).value)

            # 增强跳过逻辑 → 无有效数值直接跳过
            if h_cell_val is None:
                print(f"ℹ️  跳过单元格{h_cell_addr}：无有效数值（值为：{sht.range(h_cell_addr).value}）")
                continue

                # 获取对应行的B列值（核心：仅收集B列值）
            b_col_val = sht.range(f'B{row}').value
            h_cell = sht.range(h_cell_addr)

            if h_cell_val <= h18_base:
                h_cell.font.color = (255, 0, 0)  # 标红
                gmv_ttl_online_red_list.append(b_col_val)
            else:
                gmv_ttl_online_original_list.append(b_col_val)

        # ---------------------- 5. 格式化指定单元格值（专属命名） ----------------------
        formatted_named_values = {
            # 线下相关（E13/F13/G13/H13/J13）
            "num_user_offline_e13": format_numeric(sht.range('E13').value),
            "num_user_offline_ratio_f13": format_numeric(sht.range('F13').value, is_ratio=True),
            "num_gmv_offline_g13": format_numeric(sht.range('G13').value),
            "num_gmv_offline_ratio_h13": format_numeric(sht.range('H13').value, is_ratio=True),
            "num_avg_spend_offline_ratio_j13": format_numeric(sht.range('J13').value, is_ratio=True),
            # 线上相关（E18/F18/G18/H18/J18）
            "num_user_online_e19": format_numeric(sht.range('E18').value),
            "num_user_online_ratio_f19": format_numeric(sht.range('F18').value, is_ratio=True),
            "num_gmv_online_g19": format_numeric(sht.range('G18').value),
            "num_gmv_online_ratio_h19": format_numeric(sht.range('H18').value, is_ratio=True),
            "num_avg_spend_online_ratio_j19": format_numeric(sht.range('J18').value, is_ratio=True)
        }

        # ---------------------- 6. 整理返回结果 ----------------------
        return {
            # B列对比列表（严格按要求命名）
            "gmv_ttl_offline_original_list": gmv_ttl_offline_original_list,
            "gmv_ttl_offline_red_list": gmv_ttl_offline_red_list,
            "gmv_ttl_online_original_list": gmv_ttl_online_original_list,
            "gmv_ttl_online_red_list": gmv_ttl_online_red_list,
            # 格式化后专属命名的数值
            "formatted_named_values": formatted_named_values,
            # Excel对象（供截图使用）
            "sht": sht,
            "app": app,
            "wb": wb
        }

    except Exception as e:
        # 异常时强制关闭Excel进程，避免残留
        if wb:
            wb.close()
        if app:
            app.quit()
        raise e  # 抛出异常到main函数统一处理


def capture_excel_area(sht, app, output_img, capture_range="A1:R19"):
    """
    截图函数：对Excel指定区域截图（提升清晰度）
    :param sht: 工作表对象
    :param app: Excel应用对象
    :param output_img: 截图保存路径
    :param capture_range: 截图区域（默认A1:R19）
    """
    try:
        # 临时放大缩放比例（200%）提升截图清晰度
        original_zoom = sht.api.Parent.Windows(1).Zoom
        sht.api.Parent.Windows(1).Zoom = 200
    except AttributeError:
        original_zoom = 100  # 不支持缩放时用默认值

    # 复制区域为图片（打印机格式，保持原样式）
    sht.range(capture_range).copy_picture(appearance='printer', format='picture')
    time.sleep(0.5)  # 等待剪贴板加载完成

    # 恢复原始缩放比例
    try:
        sht.api.Parent.Windows(1).Zoom = original_zoom
    except:
        pass

    # 从剪贴板获取图片并保存
    img = ImageGrab.grabclipboard()
    if img is None:
        raise RuntimeError("截图失败：剪贴板无图片数据")
    img.save(output_img)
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
            output_img=screenshot_putout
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
        # 异常时返回空值，避免调用方报错
        return tuple(["无有效数值"] * 12)
    finally:
        # 最终确保Excel进程关闭（无论成功/失败）
        if analysis_result.get("wb"):
            analysis_result["wb"].close()
        if analysis_result.get("app"):
            analysis_result["app"].quit()


if __name__ == "__main__":
    excel_file_path = "data.xlsx"  # Excel文件路径
    sheet_name = "耀黑钻分析_MTD"  # 工作表名称
    screenshot_putout = "TTL耀黑钻卡.png"  # 截图保存路径
    screenshot_value_3(excel_file_path, sheet_name, screenshot_putout)