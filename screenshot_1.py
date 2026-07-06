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
from PIL import ImageGrab, Image
import time
import os
import numpy as np
import list_etl
import sheet_row_utils


def excel_range_to_image_with_validation(excel_path, sheet_name, output_img):
    app = None
    wb = None
    try:
        # ---------- Excel启动配置（兼容Mac/Windows） ----------
        app = xw.App(visible=True, add_book=False)
        app.display_alerts = False
        app.screen_updating = True
        wb = app.books.open(os.path.abspath(excel_path))
        sht = wb.sheets[sheet_name]
        sht.activate()
        time.sleep(3)  # 确保窗口渲染完成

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

        # -------------------------- 截图逻辑（适配A1:N21区域）--------------------------
        def capture_range(sht, range_addr):
            """优化后的截图函数，解决黑屏问题，兼容Mac/Windows"""
            sht.activate()
            time.sleep(2)

            target_range = sht.range(range_addr)
            target_range.select()
            time.sleep(3)

            # 调整窗口缩放（保证截图完整）
            try:
                window = sht.api.Parent.Windows[0]
                current_zoom = window.Zoom
                window.Zoom = 100
                time.sleep(1)
            except Exception as e:
                print(f"缩放调整提示：{e}（不影响截图）")
                current_zoom = 100

            # 复制图片到剪贴板
            try:
                target_range.copy_picture(
                    appearance='screen',
                    format='picture',
                    link=False
                )
            except:
                target_range.copy_picture(appearance='screen', format='bitmap')
            time.sleep(5)

            # 恢复缩放
            try:
                sht.api.Parent.Windows[0].Zoom = current_zoom
            except:
                pass

            # 抓取并校验图片
            img = ImageGrab.grabclipboard()
            if img is None:
                raise RuntimeError(f"截取 {range_addr} 区域失败，剪贴板无图片")

            # 修复黑屏/透明问题
            if img.mode != 'RGB':
                if img.mode == 'RGBA':
                    bg = Image.new('RGB', img.size, (255, 255, 255))
                    bg.paste(img, mask=img.split()[3])
                    img = bg
                else:
                    img = img.convert('RGB')

            # 校验是否全黑
            img_np = np.array(img)
            if np.all(img_np == 0):
                raise RuntimeError(f"截取 {range_addr} 区域为全黑图片，请确保Excel窗口未被遮挡")

            return img

        # ---------- 执行截图（A1:N21 区域，即A1、A21、N21、N1围成的区域）----------
        print("\n📸 开始截取图片...")
        img = capture_range(sht, f"A1:N{omni_row}")

        # 保存截图
        img.save(
            output_img,
            format='PNG',
            quality=95,
            dpi=(150, 150),
            optimize=True
        )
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

def screenshot_value_1(excel_file_path, sheet_name, screenshot_putout):
    """封装调用函数，保持原有接口"""
    gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13,gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13,gmv_num_total_online_e19, gmv_num_total_ratio_online_f19,gmv_num_member_online_g19, gmv_num_member_ratio_online_h19,region_list_gmv_total_offline, region_list_gmv_total_online = excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)

    return gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13,gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13,gmv_num_total_online_e19, gmv_num_total_ratio_online_f19,gmv_num_member_online_g19, gmv_num_member_ratio_online_h19,region_list_gmv_total_offline, region_list_gmv_total_online


if __name__ == "__main__":
    # 测试用绝对路径（请替换为你的Excel文件路径）
    excel_path = os.path.abspath("data.xlsx")
    # 调用函数（sheet名请根据实际修改）
    screenshot_value_1(excel_path, "会员运营指标_MTD", "总计数据截图.png")