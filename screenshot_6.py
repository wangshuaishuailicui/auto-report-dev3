# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import xlwings as xw
from PIL import ImageGrab, Image
import time
import os
import numpy as np  # 提前导入，避免截图校验时导入报错
# 保留你原有的list_etl模块引用
import list_etl
import sheet_row_utils


def excel_range_to_image_with_validation(excel_path, sheet_name, output_img):
    app = None
    wb = None
    try:
        # ---------- Mac系统下Excel启动配置 ----------
        app = xw.App(visible=True, add_book=False)
        app.display_alerts = False
        app.screen_updating = True
        wb = app.books.open(os.path.abspath(excel_path))
        sht = wb.sheets[sheet_name]
        sht.activate()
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

        # -------------------------- 格式化函数 --------------------------
        def safe_round_int(val):
            """将值四舍五入为整数，处理空值/非数字"""
            if val is None:
                return 0
            try:
                return round(float(val))
            except:
                return 0

        def safe_format_percent(val):
            """将小数格式的百分比还原为Excel显示的百分比字符串（如0.25→25%）"""
            if val is None:
                return "0%"
            try:
                num = float(val)
                return f"{round(num * 100)}%"
            except:
                return "0%"

        # -------------------------- 百分比判断 & 对比逻辑 --------------------------
        def is_percentage_value(val):
            """判断值是否为有效数字（用于识别百分比值）"""
            if val is None:
                return False
            try:
                float(val)
                return True
            except:
                return False

        def percentage_to_float(val):
            """将单元格值转为浮点数，失败返回None"""
            try:
                return float(val)
            except:
                return None

        def compare_ax_column(sht, compare_rows, base_row, group_name):
            """
            对比AX列指定行与基准行的值：
            - 大于基准值：保持颜色
            - 小于等于基准值：标红
            - 非百分比值：跳过
            - 返回：正常B列值列表、标红B列值列表
            """
            base_val = percentage_to_float(sht.range(f'AX{base_row}').value)
            if base_val is None:
                raise ValueError(f"{group_name} 基准值（AX{base_row}）无效")

            unchanged_b_vals = []  # 保持颜色的B列值
            changed_b_vals = []  # 标红的B列值

            for row in compare_rows:
                ax_cell_addr = f'AX{row}'
                b_cell_addr = f'B{row}'

                # 获取AX列值并判断是否为有效数字（百分比）
                current_val = percentage_to_float(sht.range(ax_cell_addr).value)
                if current_val is None:
                    print(f"⚠️ {ax_cell_addr} 非有效数字，跳过对比")
                    continue

                # 获取对应B列值
                b_col_val = sht.range(b_cell_addr).value

                # 对比逻辑：大于基准值正常，否则标红
                if current_val > base_val:
                    unchanged_b_vals.append(b_col_val)
                else:
                    sht.range(ax_cell_addr).font.color = (255, 0, 0)  # 标红
                    changed_b_vals.append(b_col_val)

            print(f"\n🔴 {group_name} 标红：{changed_b_vals}")
            print(f"⚪ {group_name} 正常：{unchanged_b_vals}")
            return unchanged_b_vals, changed_b_vals

        # ---------- 执行AX列对比 ----------
        print(f"=== 第一组对比：AX{offline_compare_rows.start}-AX{offline_compare_rows.stop - 1} vs AX{offline_row} ===")
        ax1_unchanged, ax1_changed = compare_ax_column(
            sht, offline_compare_rows, offline_row,
            f"AX{offline_compare_rows.start}-AX{offline_compare_rows.stop - 1} vs AX{offline_row}"
        )

        print(f"\n=== 第二组对比：AX{online_compare_rows.start}-AX{online_compare_rows.stop - 1} vs AX{online_row} ===")
        ax2_unchanged, ax2_changed = compare_ax_column(
            sht, online_compare_rows, online_row,
            f"AX{online_compare_rows.start}-AX{online_compare_rows.stop - 1} vs AX{online_row}"
        )

        # 按要求命名标红列表
        region_list_gmv_diamond_offline = ax1_changed
        region_list_gmv_diamond_online = ax2_changed

        # 保留原有ETL处理逻辑
        region_list_gmv_diamond_offline = list_etl.etl_list_to_text(region_list_gmv_diamond_offline)
        region_list_gmv_diamond_online = list_etl.etl_list_to_text(region_list_gmv_diamond_online)

        # -------------------------- 读取指定单元格值并格式化 --------------------------
        # 整数类型（四舍五入）：AU13、AW13、AU18、AW18
        user_num_diamond_offline_au13 = safe_round_int(sht.range(f'AU{offline_row}').value)
        gmv_num_diamond_offline_aw13 = safe_round_int(sht.range(f'AW{offline_row}').value)
        user_num_diamond_online_au19 = safe_round_int(sht.range(f'AU{online_row}').value)
        gmv_num_diamond_online_aw19 = safe_round_int(sht.range(f'AW{online_row}').value)

        user_num_diamond_ratio_offline_av13 = safe_format_percent(sht.range(f'AV{offline_row}').value)
        gmv_num_diamond_ratio_offline_ax13 = safe_format_percent(sht.range(f'AX{offline_row}').value)
        gmv_avg_spend_diamond_ratio_offline_az13 = safe_format_percent(sht.range(f'AZ{offline_row}').value)
        user_num_diamond_ratio_online_av19 = safe_format_percent(sht.range(f'AV{online_row}').value)
        gmv_num_diamond_ratio_online_ax19 = safe_format_percent(sht.range(f'AX{online_row}').value)
        gmv_avg_spend_diamond_ratio_offline_az19 = safe_format_percent(sht.range(f'AZ{online_row}').value)

        # -------------------------- 打印格式化后的值 --------------------------
        print("\n📋 最终输出（完全跟Excel显示一致）：")
        print(f"user_num_diamond_offline_au13        : {user_num_diamond_offline_au13}")
        print(f"user_num_diamond_ratio_offline_av13  : {user_num_diamond_ratio_offline_av13}")
        print(f"gmv_num_diamond_offline_aw13         : {gmv_num_diamond_offline_aw13}")
        print(f"gmv_num_diamond_ratio_offline_ax13   : {gmv_num_diamond_ratio_offline_ax13}")
        print(f"gmv_avg_spend_diamond_ratio_offline_az13 : {gmv_avg_spend_diamond_ratio_offline_az13}")
        print(f"user_num_diamond_online_au19         : {user_num_diamond_online_au19}")
        print(f"user_num_diamond_ratio_online_av19   : {user_num_diamond_ratio_online_av19}")
        print(f"gmv_num_diamond_online_aw19          : {gmv_num_diamond_online_aw19}")
        print(f"gmv_num_diamond_ratio_online_ax19    : {gmv_num_diamond_ratio_online_ax19}")
        print(f"gmv_avg_spend_diamond_ratio_offline_az19 : {gmv_avg_spend_diamond_ratio_offline_az19}")

        print(f"\nregion_list_gmv_diamond_offline: {region_list_gmv_diamond_offline}")
        print(f"region_list_gmv_diamond_online : {region_list_gmv_diamond_online}")

        # -------------------------- 截图逻辑（适配新区域）--------------------------
        def capture_range(sht, range_addr):
            """优化后的截图函数，解决黑屏+适配Mac"""
            sht.activate()
            time.sleep(2)

            target_range = sht.range(range_addr)
            target_range.select()
            time.sleep(3)

            # 调整窗口缩放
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

        # ---------- 执行截图（新区域：A1:D20 和 AU1:BH20）----------
        print("\n📸 开始截取图片...")
        img1 = capture_range(sht, f"A1:D{omni_row}")
        img2 = capture_range(sht, f"AU1:BH{omni_row}")

        # 拼接图片
        new_width = img1.width + img2.width
        new_height = max(img1.height, img2.height)
        combined_img = Image.new('RGB', (new_width, new_height), color=(255, 255, 255))
        combined_img.paste(img1, (0, 0))
        combined_img.paste(img2, (img1.width, 0))

        # 保存截图
        combined_img.save(
            output_img,
            format='PNG',
            quality=95,
            dpi=(150, 150),
            optimize=True
        )
        print(f"\n✅ 截图已保存: {output_img}")

        # 返回所有需要的结果
        return (user_num_diamond_offline_au13, user_num_diamond_ratio_offline_av13,
                gmv_num_diamond_offline_aw13, gmv_num_diamond_ratio_offline_ax13,
                gmv_avg_spend_diamond_ratio_offline_az13, user_num_diamond_online_au19,
                user_num_diamond_ratio_online_av19, gmv_num_diamond_online_aw19,
                gmv_num_diamond_ratio_online_ax19, gmv_avg_spend_diamond_ratio_offline_az19,
                region_list_gmv_diamond_offline, region_list_gmv_diamond_online)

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


def screenshot_value_6(excel_file_path, sheet_name, screenshot_putout):
    """封装调用函数，保持原有接口"""
    user_num_diamond_offline_au13, user_num_diamond_ratio_offline_av13,gmv_num_diamond_offline_aw13, gmv_num_diamond_ratio_offline_ax13,gmv_avg_spend_diamond_ratio_offline_az13, user_num_diamond_online_au19,user_num_diamond_ratio_online_av19, gmv_num_diamond_online_aw19,gmv_num_diamond_ratio_online_ax19, gmv_avg_spend_diamond_ratio_offline_az19,region_list_gmv_diamond_offline, region_list_gmv_diamond_online = excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)
    return user_num_diamond_offline_au13, user_num_diamond_ratio_offline_av13,gmv_num_diamond_offline_aw13, gmv_num_diamond_ratio_offline_ax13,gmv_avg_spend_diamond_ratio_offline_az13, user_num_diamond_online_au19,user_num_diamond_ratio_online_av19, gmv_num_diamond_online_aw19,gmv_num_diamond_ratio_online_ax19, gmv_avg_spend_diamond_ratio_offline_az19,region_list_gmv_diamond_offline, region_list_gmv_diamond_online


if __name__ == "__main__":
    # 测试用绝对路径
    excel_path = os.path.abspath("data.xlsx")
    # 调用函数（可根据实际sheet名修改）
    screenshot_value_6(excel_path, "耀黑钻分析_MTD", "钻卡数据截图.png")