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
        print(
            "耀黑钻分析布局识别成功："
            f"线下=D{offline_row}, 线上=D{online_row}, 全渠道=D{omni_row}"
        )

        def safe_round_int(val):
            if val is None:
                return 0
            try:
                return round(float(val))
            except (ValueError, TypeError):
                return 0

        def safe_format_percent(val):
            if val is None:
                return "0%"
            try:
                num = float(val)
                return f"{round(num * 100)}%"
            except (ValueError, TypeError):
                return "0%"

        user_num_gold_offline_bi13 = safe_round_int(sht.range(f'BI{offline_row}').value)
        gmv_num_gold_offline_bk13 = safe_round_int(sht.range(f'BK{offline_row}').value)
        gmv_avg_spend_gold_offline_bm13 = safe_round_int(sht.range(f'BM{offline_row}').value)
        user_num_gold_online_bi19 = safe_round_int(sht.range(f'BI{online_row}').value)
        gmv_num_gold_online_bk19 = safe_round_int(sht.range(f'BK{online_row}').value)
        gmv_avg_spend_gold_online_bm19 = safe_round_int(sht.range(f'BM{online_row}').value)

        user_num_gold_ratio_offline_bj13 = safe_format_percent(sht.range(f'BJ{offline_row}').value)
        gmv_num_gold_ratio_offline_bl13 = safe_format_percent(sht.range(f'BL{offline_row}').value)
        gmv_avg_spend_gold_ratio_offline_bn13 = safe_format_percent(sht.range(f'BN{offline_row}').value)
        user_num_gold_ratio_online_bj19 = safe_format_percent(sht.range(f'BJ{online_row}').value)
        gmv_num_gold_ratio_online_bl19 = safe_format_percent(sht.range(f'BL{online_row}').value)
        gmv_avg_spend_gold_ratio_online_bn19 = safe_format_percent(sht.range(f'BN{online_row}').value)

        # -------------------------- 打印格式化后的值 --------------------------
        print("\n📋 最终输出（完全跟Excel显示一致）：")
        print(f"user_num_gold_offline_bi13        : {user_num_gold_offline_bi13}")
        print(f"user_num_gold_ratio_offline_bj13  : {user_num_gold_ratio_offline_bj13}")
        print(f"gmv_num_gold_offline_bk13         : {gmv_num_gold_offline_bk13}")
        print(f"gmv_num_gold_ratio_offline_bl13   : {gmv_num_gold_ratio_offline_bl13}")
        print(f"gmv_avg_spend_gold_offline_bm13   : {gmv_avg_spend_gold_offline_bm13}")
        print(f"gmv_avg_spend_gold_ratio_offline_bn13 : {gmv_avg_spend_gold_ratio_offline_bn13}")
        print(f"user_num_gold_online_bi19         : {user_num_gold_online_bi19}")
        print(f"user_num_gold_ratio_online_bj19   : {user_num_gold_ratio_online_bj19}")
        print(f"gmv_num_gold_online_bk19          : {gmv_num_gold_online_bk19}")
        print(f"gmv_num_gold_ratio_online_bl19    : {gmv_num_gold_ratio_online_bl19}")
        print(f"gmv_avg_spend_gold_online_bm19    : {gmv_avg_spend_gold_online_bm19}")
        print(f"gmv_avg_spend_gold_ratio_online_bn19 : {gmv_avg_spend_gold_ratio_online_bn19}")

        print("\n📸 开始截取图片...")
        img1 = screenshot_utils.capture_range(sht, f"A1:D{omni_row}")
        img2 = screenshot_utils.capture_range(sht, f"BI1:BV{omni_row}")
        combined_img = screenshot_utils.combine_images_horizontally(img1, img2)
        screenshot_utils.save_screenshot(combined_img, output_img)
        print(f"\n✅ 截图已保存: {output_img}")

        # 返回所有需要的结果
        return (user_num_gold_offline_bi13, user_num_gold_ratio_offline_bj13,
                gmv_num_gold_offline_bk13, gmv_num_gold_ratio_offline_bl13,
                gmv_avg_spend_gold_offline_bm13, gmv_avg_spend_gold_ratio_offline_bn13,
                user_num_gold_online_bi19, user_num_gold_ratio_online_bj19,
                gmv_num_gold_online_bk19, gmv_num_gold_ratio_online_bl19,
                gmv_avg_spend_gold_online_bm19, gmv_avg_spend_gold_ratio_online_bn19)

    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        screenshot_utils.close_excel(app, wb)


def screenshot_value_7(excel_file_path, sheet_name, screenshot_putout):
    """封装调用函数，保持原有接口"""
    user_num_gold_offline_bi13, user_num_gold_ratio_offline_bj13,gmv_num_gold_offline_bk13, gmv_num_gold_ratio_offline_bl13,gmv_avg_spend_gold_offline_bm13, gmv_avg_spend_gold_ratio_offline_bn13,user_num_gold_online_bi19, user_num_gold_ratio_online_bj19,gmv_num_gold_online_bk19, gmv_num_gold_ratio_online_bl19,gmv_avg_spend_gold_online_bm19, gmv_avg_spend_gold_ratio_online_bn19 = excel_range_to_image_with_validation(
        excel_file_path, sheet_name, screenshot_putout)

    return user_num_gold_offline_bi13, user_num_gold_ratio_offline_bj13,gmv_num_gold_offline_bk13, gmv_num_gold_ratio_offline_bl13,gmv_avg_spend_gold_offline_bm13, gmv_avg_spend_gold_ratio_offline_bn13,user_num_gold_online_bi19, user_num_gold_ratio_online_bj19,gmv_num_gold_online_bk19, gmv_num_gold_ratio_online_bl19,gmv_avg_spend_gold_online_bm19, gmv_avg_spend_gold_ratio_online_bn19


if __name__ == "__main__":
    # 测试用绝对路径
    excel_path = os.path.abspath("data.xlsx")
    # 调用函数（可根据实际sheet名修改）
    screenshot_value_7(excel_path, "耀黑钻分析_MTD", "金卡数据截图.png")