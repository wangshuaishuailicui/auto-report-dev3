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
            "耀黑钻分析布局识别成功："
            f"线下=D{offline_row}, 线上=D{online_row}, 全渠道=D{omni_row}"
        )

        # -------------------------- 格式化函数（保持不变）--------------------------
        def safe_round_int(val):
            if val is None:
                return 0
            try:
                return round(float(val))
            except:
                return 0

        def safe_format_percent(val):
            if val is None:
                return "0%"
            try:
                num = float(val)
                return f"{round(num * 100)}%"
            except:
                return "0%"

        # -------------------------- 百分比判断 & 对比（保持不变）--------------------------
        def is_percentage_value(val):
            if val is None:
                return False
            try:
                float(val)
                return True
            except:
                return False

        def percentage_to_float(val):
            try:
                return float(val)
            except:
                return None

        def compare_v_column(sht, compare_rows, base_row, group_name):
            base_val = percentage_to_float(sht.range(f'V{base_row}').value)
            if base_val is None:
                raise ValueError("基准值无效")

            unchanged_b_vals = []
            changed_b_vals = []

            for row in compare_rows:
                cell_addr = f'V{row}'
                current_val = percentage_to_float(sht.range(cell_addr).value)
                b_col_val = sht.range(f'B{row}').value

                if current_val is None:
                    continue
                if current_val > base_val:
                    unchanged_b_vals.append(b_col_val)
                else:
                    sht.range(cell_addr).font.color = (255, 0, 0)
                    changed_b_vals.append(b_col_val)

            print(f"\n🔴 {group_name} 标红：{changed_b_vals}")
            print(f"⚪ {group_name} 正常：{unchanged_b_vals}")
            return unchanged_b_vals, changed_b_vals

        # ---------- 执行对比（保持不变）----------
        print(f"=== 第一组对比：V{offline_compare_rows.start}-V{offline_compare_rows.stop - 1} vs V{offline_row} ===")
        v1_unchanged, v1_changed = compare_v_column(
            sht, offline_compare_rows, offline_row,
            f"V{offline_compare_rows.start}-V{offline_compare_rows.stop - 1} vs V{offline_row}"
        )

        print(f"\n=== 第二组对比：V{online_compare_rows.start}-V{online_compare_rows.stop - 1} vs V{online_row} ===")
        v2_unchanged, v2_changed = compare_v_column(
            sht, online_compare_rows, online_row,
            f"V{online_compare_rows.start}-V{online_compare_rows.stop - 1} vs V{online_row}"
        )

        region_list_gmv_shine_offline = v1_changed
        region_list_gmv_shine_online = v2_changed

        region_list_gmv_shine_offline = list_etl.etl_list_to_text(region_list_gmv_shine_offline)
        region_list_gmv_shine_online = list_etl.etl_list_to_text(region_list_gmv_shine_online)

        # -------------------------- 取值并格式化（保持不变）--------------------------
        user_num_shine_offline_s13 = safe_round_int(sht.range(f'S{offline_row}').value)
        gmv_num_shine_offline_u13 = safe_round_int(sht.range(f'U{offline_row}').value)
        user_num_shine_online_s19 = safe_round_int(sht.range(f'S{online_row}').value)
        gmv_num_shine_online_u19 = safe_round_int(sht.range(f'U{online_row}').value)

        user_num_shine_ratio_offline_t13 = safe_format_percent(sht.range(f'T{offline_row}').value)
        gmv_num_shine_ratio_offline_v13 = safe_format_percent(sht.range(f'V{offline_row}').value)
        gmv_avg_speed_shine_ratio_offline_x13 = safe_format_percent(sht.range(f'X{offline_row}').value)
        user_num_shine_ratio_online_t19 = safe_format_percent(sht.range(f'T{online_row}').value)
        gmv_num_shine_ratio_online_v19 = safe_format_percent(sht.range(f'V{online_row}').value)

        # -------------------------- 打印（保持不变）--------------------------
        print("\n📋 最终输出（完全跟Excel显示一致）：")
        print(f"user_num_shine_offline_s13        : {user_num_shine_offline_s13}")
        print(f"user_num_shine_ratio_offline_t13  : {user_num_shine_ratio_offline_t13}")
        print(f"gmv_num_shine_offline_u13         : {gmv_num_shine_offline_u13}")
        print(f"gmv_num_shine_ratio_offline_v13   : {gmv_num_shine_ratio_offline_v13}")
        print(f"gmv_avg_speed_shine_ratio_offline_x13 : {gmv_avg_speed_shine_ratio_offline_x13}")
        print(f"user_num_shine_online_s19         : {user_num_shine_online_s19}")
        print(f"user_num_shine_ratio_online_t19   : {user_num_shine_ratio_online_t19}")
        print(f"gmv_num_shine_online_u19          : {gmv_num_shine_online_u19}")
        print(f"gmv_num_shine_ratio_online_v19    : {gmv_num_shine_ratio_online_v19}")

        print(f"\nregion_list_gmv_shine_offline: {region_list_gmv_shine_offline}")
        print(f"region_list_gmv_shine_online : {region_list_gmv_shine_online}")

        print("\n📸 开始截取图片...")
        img1 = screenshot_utils.capture_range(sht, f"A1:D{omni_row}")
        img2 = screenshot_utils.capture_range(sht, f"S1:AF{omni_row}")
        combined_img = screenshot_utils.combine_images_horizontally(img1, img2)
        screenshot_utils.save_screenshot(combined_img, output_img)
        print(f"\n✅ 截图已保存: {output_img}")

        return user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online


    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        screenshot_utils.close_excel(app, wb)


def screenshot_value_4(excel_file_path, sheet_name, screenshot_putout):
   user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online= excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)
   return user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online

if __name__ == "__main__":
    # 建议测试时使用绝对路径
    excel_path = os.path.abspath("data.xlsx")
    screenshot_value_4(excel_path, "耀黑钻分析_MTD", "闪耀数据截图.png")