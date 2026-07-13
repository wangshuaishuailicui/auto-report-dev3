# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
# -*- coding: utf-8 -*-
import pandas as pd
import xlwings as xw
import time
import os
import list_etl
import sheet_row_utils
import screenshot_utils


def excel_range_to_image_with_validation(excel_path, sheet_name, output_img):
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
            "会员运营指标布局识别成功："
            f"线下=D{offline_row}, 线上=D{online_row}, 全渠道=D{omni_row}"
        )

        # -------------------------- 格式化工具函数 --------------------------
        def safe_round_int(val):
            """将值四舍五入为整数，处理空值/非数字"""
            if val is None:
                return 0
            try:
                return round(float(val))
            except (ValueError, TypeError):
                return 0

        def safe_format_percent(val):
            """将小数格式的百分比还原为Excel显示的百分比字符串（如0.25→25%）"""
            if val is None:
                return "0%"
            try:
                num = float(val)
                return f"{round(num * 100)}%"
            except (ValueError, TypeError):
                return "0%"

        def is_valid_number(val):
            """判断值是否为有效数字（用于识别百分比/数值）"""
            if val is None:
                return False
            try:
                float(val)
                return True
            except (ValueError, TypeError):
                return False

        def value_to_float(val):
            """将单元格值转为浮点数，失败返回None"""
            try:
                return float(val)
            except (ValueError, TypeError):
                return None

        # -------------------------- H列对比核心逻辑 --------------------------
        def compare_h_column(sht, compare_rows, base_row, group_name):
            """
            对比H列指定行与基准行的值：
            - 大于基准值：保持颜色
            - 小于等于基准值：标红
            - 非数字值：跳过
            - 返回：正常B列值列表、标红B列值列表
            """
            # 获取基准值（H列基准行）
            base_val = value_to_float(sht.range(f'H{base_row}').value)
            if base_val is None:
                raise ValueError(f"{group_name} 基准值（H{base_row}）无效，非数字类型")

            unchanged_b_vals = []  # 保持颜色的B列值
            changed_b_vals = []   # 标红的B列值

            for row in compare_rows:
                h_cell_addr = f'H{row}'
                b_cell_addr = f'B{row}'

                # 获取H列值并判断是否为有效数字
                current_val = value_to_float(sht.range(h_cell_addr).value)
                if current_val is None:
                    print(f"⚠️ {h_cell_addr} 非有效数字，跳过对比")
                    continue

                # 获取对应B列值
                b_col_val = sht.range(b_cell_addr).value

                # 对比逻辑：大于基准值正常，否则标红
                if current_val > base_val:
                    unchanged_b_vals.append(b_col_val)
                else:
                    sht.range(h_cell_addr).font.color = (255, 0, 0)  # 字体标红
                    changed_b_vals.append(b_col_val)

            print(f"\n🔴 {group_name} 标红B列值：{changed_b_vals}")
            print(f"⚪ {group_name} 正常B列值：{unchanged_b_vals}")
            return unchanged_b_vals, changed_b_vals

        # ---------- 执行H列对比 ----------
        print(f"=== 第一组对比：H{offline_compare_rows.start}-H{offline_compare_rows.stop - 1} vs H{offline_row} ===")
        h1_unchanged, h1_changed = compare_h_column(
            sht, offline_compare_rows, offline_row,
            f"H{offline_compare_rows.start}-H{offline_compare_rows.stop - 1} vs H{offline_row}"
        )

        print(f"\n=== 第二组对比：H{online_compare_rows.start}-H{online_compare_rows.stop - 1} vs H{online_row} ===")
        h2_unchanged, h2_changed = compare_h_column(
            sht, online_compare_rows, online_row,
            f"H{online_compare_rows.start}-H{online_compare_rows.stop - 1} vs H{online_row}"
        )

        # 按要求命名标红列表
        region_list_gmv_total_offline = h1_changed
        region_list_gmv_total_online = h2_changed

        # ETL处理标红列表（保留原有逻辑）
        region_list_gmv_total_offline = list_etl.etl_list_to_text(region_list_gmv_total_offline)
        region_list_gmv_total_online = list_etl.etl_list_to_text(region_list_gmv_total_online)

        # -------------------------- 读取指定单元格值并格式化 --------------------------
        # 整数类型（四舍五入）：E13、G13、E19、G19
        gmv_num_total_offline_e13 = safe_round_int(sht.range(f'E{offline_row}').value)
        gmv_num_member_offline_g13 = safe_round_int(sht.range(f'G{offline_row}').value)
        gmv_num_total_online_e19 = safe_round_int(sht.range(f'E{online_row}').value)
        gmv_num_member_online_g19 = safe_round_int(sht.range(f'G{online_row}').value)

        gmv_num_total_ratio_offline_f13 = safe_format_percent(sht.range(f'F{offline_row}').value)
        gmv_num_member_ratio_offline_h13 = safe_format_percent(sht.range(f'H{offline_row}').value)
        gmv_num_total_ratio_online_f19 = safe_format_percent(sht.range(f'F{online_row}').value)
        gmv_num_member_ratio_online_h19 = safe_format_percent(sht.range(f'H{online_row}').value)

        # -------------------------- 打印格式化后的值 --------------------------
        print("\n📋 最终输出（与Excel显示格式一致）：")
        print(f"gmv_num_total_offline_e13        : {gmv_num_total_offline_e13}")
        print(f"gmv_num_total_ratio_offline_f13  : {gmv_num_total_ratio_offline_f13}")
        print(f"gmv_num_member_offline_g13         : {gmv_num_member_offline_g13}")
        print(f"gmv_num_member_ratio_offline_h13   : {gmv_num_member_ratio_offline_h13}")
        print(f"gmv_num_total_online_e19         : {gmv_num_total_online_e19}")
        print(f"gmv_num_total_ratio_online_f19   : {gmv_num_total_ratio_online_f19}")
        print(f"gmv_num_member_online_g19          : {gmv_num_member_online_g19}")
        print(f"gmv_num_member_ratio_online_h19    : {gmv_num_member_ratio_online_h19}")

        print(f"\nregion_list_gmv_total_offline: {region_list_gmv_total_offline}")
        print(f"region_list_gmv_total_online : {region_list_gmv_total_online}")

        print("\n📸 开始截取图片...")
        img = screenshot_utils.capture_range(sht, f"A1:N{omni_row}")
        screenshot_utils.save_screenshot(img, output_img)
        print(f"\n✅ 截图已保存: {output_img}")

        # 返回所有需要的结果
        return (
            gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13,
            gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13,
            gmv_num_total_online_e19, gmv_num_total_ratio_online_f19,
            gmv_num_member_online_g19, gmv_num_member_ratio_online_h19,
            region_list_gmv_total_offline, region_list_gmv_total_online
        )

    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        screenshot_utils.close_excel(app, wb)

def screenshot_value_1(excel_file_path, sheet_name, screenshot_putout):
    """封装调用函数，保持原有接口"""
    gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13,gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13,gmv_num_total_online_e19, gmv_num_total_ratio_online_f19,gmv_num_member_online_g19, gmv_num_member_ratio_online_h19,region_list_gmv_total_offline, region_list_gmv_total_online = excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)

    return gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13,gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13,gmv_num_total_online_e19, gmv_num_total_ratio_online_f19,gmv_num_member_online_g19, gmv_num_member_ratio_online_h19,region_list_gmv_total_offline, region_list_gmv_total_online


if __name__ == "__main__":
    # 测试用绝对路径（请替换为你的Excel文件路径）
    excel_path = os.path.abspath("data.xlsx")
    # 调用函数（sheet名请根据实际修改）
    screenshot_value_1(excel_path, "会员运营指标_MTD", "总计数据截图.png")