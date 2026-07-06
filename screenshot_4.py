import xlwings as xw
from PIL import ImageGrab, Image
import time
import os
import list_etl
import sheet_row_utils


def excel_range_to_image_with_validation(excel_path, sheet_name, output_img):
    app = None
    wb = None
    try:
        # ---------- Mac系统下Excel启动配置（修复激活错误）----------
        app = xw.App(visible=True, add_book=False)
        app.display_alerts = False
        app.screen_updating = True
        # 移除错误的Activate()调用，改用xlwings原生激活方式
        wb = app.books.open(os.path.abspath(excel_path))
        sht = wb.sheets[sheet_name]
        # Mac兼容的工作表激活（小写activate）
        sht.activate()
        # 延长激活延迟，确保窗口渲染完成（从1秒→3秒）
        time.sleep(3)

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

        # -------------------------- 截图逻辑（修复激活错误+保留优化）--------------------------
        def capture_range(sht, range_addr):
            """优化后的截图函数，解决黑屏+修复Mac激活错误"""
            # 1. Mac兼容的工作表激活（移除错误的Activate()）
            sht.activate()
            time.sleep(2)  # 延长选中前延迟

            # 2. 选中目标区域
            target_range = sht.range(range_addr)
            target_range.select()
            time.sleep(3)  # 进一步延长选中延迟，确保区域渲染

            # 3. 调整窗口缩放（适配Mac）
            try:
                window = sht.api.Parent.Windows[0]
                current_zoom = window.Zoom
                window.Zoom = 100
                time.sleep(1)
            except Exception as e:
                print(f"缩放调整提示：{e}（不影响截图）")
                current_zoom = 100

            # 4. 优化copy_picture参数（适配Mac系统）
            try:
                # Mac系统下使用xlwings兼容的参数
                target_range.copy_picture(
                    appearance='screen',
                    format='picture',  # 替换bitmap为picture，提升Mac兼容性
                    link=False
                )
            except:
                # 兼容回退方案
                target_range.copy_picture(appearance='screen', format='bitmap')
            time.sleep(5)  # 进一步延长复制延迟，确保图片写入剪贴板

            # 5. 恢复缩放
            try:
                sht.api.Parent.Windows[0].Zoom = current_zoom
            except:
                pass

            # 6. 抓取图片并校验（核心修复黑屏）
            img = ImageGrab.grabclipboard()
            if img is None:
                raise RuntimeError(f"截取 {range_addr} 区域失败，剪贴板无图片")

            # 7. 强制转换为RGB格式，修复黑屏/透明问题
            if img.mode != 'RGB':
                if img.mode == 'RGBA':
                    # 处理透明背景为白色
                    bg = Image.new('RGB', img.size, (255, 255, 255))
                    bg.paste(img, mask=img.split()[3])
                    img = bg
                else:
                    # 其他模式直接转换为RGB
                    img = img.convert('RGB')

            # 8. 校验图片是否全黑（应急处理）
            import numpy as np
            img_np = np.array(img)
            if np.all(img_np == 0):
                raise RuntimeError(f"截取 {range_addr} 区域为全黑图片，请确保Excel窗口未被遮挡")

            return img

        # ---------- 执行截图与拼接（优化）----------
        print("\n📸 开始截取图片...")
        # 移除错误的Activate()，仅保留原生激活
        img1 = capture_range(sht, f"A1:D{omni_row}")
        img2 = capture_range(sht, f"S1:AF{omni_row}")

        # 优化拼接逻辑，确保背景为白色
        new_width = img1.width + img2.width
        new_height = max(img1.height, img2.height)
        combined_img = Image.new('RGB', (new_width, new_height), color=(255, 255, 255))
        combined_img.paste(img1, (0, 0))
        combined_img.paste(img2, (img1.width, 0))

        # 保存时增加参数，确保画质和格式
        combined_img.save(
            output_img,
            format='PNG',
            quality=95,
            dpi=(150, 150),
            optimize=True
        )
        print(f"\n✅ 截图已保存: {output_img}")

        return user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online


    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        # 确保Excel进程正确关闭
        if app:
            app.display_alerts = True
            app.screen_updating = True
        if wb:
            wb.close()
        if app:
            try:
                app.quit()
            except:
                pass


def screenshot_value_4(excel_file_path, sheet_name, screenshot_putout):
   user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online= excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)
   return user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online

if __name__ == "__main__":
    # 建议测试时使用绝对路径
    excel_path = os.path.abspath("data.xlsx")
    screenshot_value_4(excel_path, "耀黑钻分析_MTD", "闪耀数据截图.png")