import xlwings as xw
from PIL import ImageGrab, Image
import time
import os
# 注意：确保list_etl模块存在且etl_list_to_text函数可用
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
        time.sleep(1)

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

        FLOAT_CELLS = [
            f'U{offline_row}', f'AE{offline_row}', f'U{online_row}',
            f'P{offline_row}', f'AC{offline_row}', f'P{online_row}',
            f'AC{online_row}', f'AE{online_row}',
        ]

        # ---------- 精准格式化函数（按预设列表区分） ----------
        def format_numeric_value(val, cell_addr=None):
            """
            按预设规则格式化：
            1. 若单元格在FLOAT_CELLS列表中 → 仅四舍五入保留整数（纯数字）
            2. 其他单元格：
               - 百分比字符串（如"84.3%"）→ 四舍五入整数+%
               - 小数（如0.856）→ 转百分比+四舍五入整数
               - 非数值 → 原样返回
            """
            if val is None or val == "":  # 增加空值判断
                return ""

            # 规则1：预设float单元格 → 仅保留整数
            if cell_addr in FLOAT_CELLS:
                try:
                    num = float(val)
                    return f"{round(num)}"  # 仅四舍五入保留整数
                except (ValueError, TypeError):
                    return val  # 非数字则原样返回

            # 规则2：其他单元格 → 按百分比处理
            # 子规则2.1：百分比字符串
            if isinstance(val, str) and val.endswith('%'):
                try:
                    num = float(val.strip('%'))
                    return f"{round(num)}%"
                except (ValueError, TypeError):
                    return val
            # 子规则2.2：小数转百分比
            try:
                num = float(val)
                percentage_num = num * 100
                return f"{round(percentage_num)}%"
            except (ValueError, TypeError):
                return val

        # ---------- 辅助函数：值转换（用于逻辑判断） ----------
        def to_float(val):
            """
            增强版数值转换：
            - 百分比字符串转小数（84.3% → 0.843）
            - 普通数字转小数
            - 空值/非数值返回None
            """
            if val is None or val == "":  # 明确处理空单元格
                return None
            if isinstance(val, str):
                val = val.strip()  # 去除首尾空格
                if val.endswith('%'):
                    try:
                        return float(val.strip('%')) / 100
                    except (ValueError, TypeError):
                        return None
                # 非百分比字符串尝试转数字
                try:
                    return float(val)
                except (ValueError, TypeError):
                    return None
            # 非字符串类型尝试转数字
            try:
                return float(val)
            except (ValueError, TypeError):
                return None

        # ---------- 通用对比函数（对比列按百分比格式化） ----------
        def compare_column(sht, col, compare_rows, base_row, group_name):
            """
            增强版对比函数：
            - 严格判断基准值有效性
            - 跳过无有效数值的单元格
            - 清晰的日志输出
            """
            base_cell = sht.range(f'{col}{base_row}')
            base_cell_val = base_cell.value
            base_val = to_float(base_cell_val)

            # 基准值无效时给出明确提示并返回空列表
            if base_val is None:
                print(f"⚠️  {group_name}：基准单元格{col}{base_row}无有效数值（值为：{base_cell_val}），跳过该列对比")
                return [], []

            unchanged = []
            changed = []

            for row in compare_rows:
                cell_addr = f'{col}{row}'
                cell = sht.range(cell_addr)
                cell_val = cell.value
                numeric_val = to_float(cell_val)

                # 核心判断：无有效数值则跳过该单元格
                if numeric_val is None:
                    print(f"ℹ️  跳过单元格{cell_addr}：无有效数值（值为：{cell_val}）")
                    continue

                # 获取B列对应行的值用于展示
                b_val = sht.range(f'B{row}').value or "未知"
                formatted_val = format_numeric_value(cell_val, cell_addr)
                display_val = f"{b_val}({formatted_val})"

                # 数值小于基准值则标红
                if numeric_val < base_val:
                    cell.font.color = (255, 0, 0)  # 红色
                    changed.append(display_val)
                else:
                    unchanged.append(display_val)

            print(f"\n🔴 {group_name} 标红的项：{changed if changed else '无'}")
            print(f"⚪ {group_name} 保持原色的项：{unchanged if unchanged else '无'}")
            return unchanged, changed

        # ---------- 执行列对比（核心修改：对比范围改为3-13行） ----------
        print("=== R列对比 ===")
        r1_unchanged, r1_changed = compare_column(
            sht, 'R', offline_compare_rows, offline_row,
            f"R{offline_compare_rows.start}-R{offline_compare_rows.stop - 1} vs R{offline_row}"
        )
        r2_unchanged, r2_changed = compare_column(
            sht, 'R', online_compare_rows, online_row,
            f"R{online_compare_rows.start}-R{online_compare_rows.stop - 1} vs R{online_row}"
        )

        print("\n=== V列对比 ===")
        v1_unchanged, v1_changed = compare_column(
            sht, 'V', offline_compare_rows, offline_row,
            f"V{offline_compare_rows.start}-V{offline_compare_rows.stop - 1} vs V{offline_row}"
        )
        v2_unchanged, v2_changed = compare_column(
            sht, 'V', online_compare_rows, online_row,
            f"V{online_compare_rows.start}-V{online_compare_rows.stop - 1} vs V{online_row}"
        )

        print("\n=== AD列对比 ===")
        ad1_unchanged, ad1_changed = compare_column(
            sht, 'AD', offline_compare_rows, offline_row,
            f"AD{offline_compare_rows.start}-AD{offline_compare_rows.stop - 1} vs AD{offline_row}"
        )
        ad2_unchanged, ad2_changed = compare_column(
            sht, 'AD', online_compare_rows, online_row,
            f"AD{online_compare_rows.start}-AD{online_compare_rows.stop - 1} vs AD{online_row}"
        )

        print("\n=== AF列对比 ===")
        af1_unchanged, af1_changed = compare_column(
            sht, 'AF', offline_compare_rows, offline_row,
            f"AF{offline_compare_rows.start}-AF{offline_compare_rows.stop - 1} vs AF{offline_row}"
        )
        af2_unchanged, af2_changed = compare_column(
            sht, 'AF', online_compare_rows, online_row,
            f"AF{online_compare_rows.start}-AF{online_compare_rows.stop - 1} vs AF{online_row}"
        )

        # ---------- 标红列表重命名（全小写，按要求自定义命名） ----------
        region_list_gmv_new_member_offline = v1_changed  # V3-V12 vs V13 标红项
        region_list_gmv_old_member_offline = af1_changed  # AF3-AF12 vs AF13 标红项
        region_list_user_new_offline = r1_changed  # R3-R12 vs R13 标红项
        region_list_user_old_offline = ad1_changed  # AD3-AD12 vs AD13 标红项

        # ---------- 指定单元格值赋值（全小写自定义变量名） ----------
        # 线下新会员相关
        gmv_new_member_offline_u13 = format_numeric_value(sht.range(f'U{offline_row}').value, f'U{offline_row}')
        gmv_new_member_offline_ratio_v13 = format_numeric_value(sht.range(f'V{offline_row}').value, f'V{offline_row}')
        gmv_old_member_offline_ae13 = format_numeric_value(sht.range(f'AE{offline_row}').value, f'AE{offline_row}')
        gmv_old_member_offline_ratio_af13 = format_numeric_value(sht.range(f'AF{offline_row}').value, f'AF{offline_row}')
        gmv_new_member_online_u19 = format_numeric_value(sht.range(f'U{online_row}').value, f'U{online_row}')
        gmv_new_member_online_ratio_v19 = format_numeric_value(sht.range(f'V{online_row}').value, f'V{online_row}')
        gmv_old_member_online_ae19 = format_numeric_value(sht.range(f'AE{online_row}').value, f'AE{online_row}')
        gmv_old_member_online_ratio_af19 = format_numeric_value(sht.range(f'AF{online_row}').value, f'AF{online_row}')
        user_new_offline_p13 = format_numeric_value(sht.range(f'P{offline_row}').value, f'P{offline_row}')
        user_new_offline_ratio_r13 = format_numeric_value(sht.range(f'R{offline_row}').value, f'R{offline_row}')
        user_old_offline_ac13 = format_numeric_value(sht.range(f'AC{offline_row}').value, f'AC{offline_row}')
        user_old_offline_ratio_ad13 = format_numeric_value(sht.range(f'AD{offline_row}').value, f'AD{offline_row}')
        user_new_online_p19 = format_numeric_value(sht.range(f'P{online_row}').value, f'P{online_row}')
        user_new_online_ratio_r19 = format_numeric_value(sht.range(f'R{online_row}').value, f'R{online_row}')
        user_old_online_ac19 = format_numeric_value(sht.range(f'AC{online_row}').value, f'AC{online_row}')
        user_old_online_ratio_ad19 = format_numeric_value(sht.range(f'AD{online_row}').value, f'AD{online_row}')

        # ---------- 逐个打印全小写的自定义变量（非循环） ----------
        print("\n📋 自定义命名的单元格值（全小写）：")
        print(f"   gmv_new_member_offline_u13: {gmv_new_member_offline_u13}")
        print(f"   gmv_new_member_offline_ratio_v13: {gmv_new_member_offline_ratio_v13}")
        print(f"   gmv_old_member_offline_ae13: {gmv_old_member_offline_ae13}")
        print(f"   gmv_old_member_offline_ratio_af13: {gmv_old_member_offline_ratio_af13}")
        print(f"   gmv_new_member_online_u19: {gmv_new_member_online_u19}")
        print(f"   gmv_new_member_online_ratio_v19: {gmv_new_member_online_ratio_v19}")
        print(f"   gmv_old_member_online_ae19: {gmv_old_member_online_ae19}")
        print(f"   gmv_old_member_online_ratio_af19: {gmv_old_member_online_ratio_af19}")
        print(f"   user_new_offline_p13: {user_new_offline_p13}")
        print(f"   user_new_offline_ratio_r13: {user_new_offline_ratio_r13}")
        print(f"   user_old_offline_ac13: {user_old_offline_ac13}")
        print(f"   user_old_offline_ratio_ad13: {user_old_offline_ratio_ad13}")
        print(f"   user_new_online_p19: {user_new_online_p19}")
        print(f"   user_new_online_ratio_r19: {user_new_online_ratio_r19}")
        print(f"   user_old_online_ac19: {user_old_online_ac19}")
        print(f"   user_old_online_ratio_ad19: {user_old_online_ratio_ad19}")

        # ---------- 截图逻辑（保持稳定） ----------
        def capture_range(sht, range_addr):
            sht.activate()
            target_range = sht.range(range_addr)
            target_range.select()
            time.sleep(1.5)

            try:
                window = sht.api.Parent.Windows[0]
                current_zoom = window.Zoom
                window.Zoom = 100
                time.sleep(1)
            except Exception as e:
                print(f"缩放调整提示：{e}（不影响截图）")
                current_zoom = 100

            target_range.copy_picture(appearance='screen', format='bitmap')
            time.sleep(3)

            try:
                sht.api.Parent.Windows[0].Zoom = current_zoom
            except:
                pass

            img = ImageGrab.grabclipboard()
            if img is None:
                raise RuntimeError(f"截取 {range_addr} 区域失败，剪贴板无图片")

            if img.mode in ('RGBA', 'P'):
                bg = Image.new('RGB', img.size, (255, 255, 255))
                if img.mode == 'RGBA':
                    bg.paste(img, mask=img.split()[3])
                else:
                    bg.paste(img)
                img = bg
            return img

        # ---------- 执行截图与拼接 ----------
        print("\n📸 开始截取图片...")
        img1 = capture_range(sht, f"A1:D{omni_row}")
        img2 = capture_range(sht, f"O1:AL{omni_row}")

        new_width = img1.width + img2.width
        new_height = max(img1.height, img2.height)
        combined_img = Image.new('RGB', (new_width, new_height), (255, 255, 255))
        combined_img.paste(img1, (0, 0))
        combined_img.paste(img2, (img1.width, 0))

        combined_img.save(output_img, quality=95, dpi=(150, 150))
        print(f"✅ 拼接后的截图已保存至: {output_img}")

        # 处理标红列表（调用etl函数）
        region_list_gmv_new_member_offline = list_etl.etl_list_to_text(region_list_gmv_new_member_offline)
        region_list_gmv_old_member_offline = list_etl.etl_list_to_text(region_list_gmv_old_member_offline)
        region_list_user_new_offline = list_etl.etl_list_to_text(region_list_user_new_offline)
        region_list_user_old_offline = list_etl.etl_list_to_text(region_list_user_old_offline)

        print("\n📋 自定义命名的标红列表（全小写）：")
        print(f"   region_list_gmv_new_member_offline (V3-V12 vs V13标红项): {region_list_gmv_new_member_offline}")
        print(f"   region_list_gmv_old_member_offline (AF3-AF12 vs AF13标红项): {region_list_gmv_old_member_offline}")
        print(f"   region_list_user_new_offline (R3-R12 vs R13标红项): {region_list_user_new_offline}")
        print(f"   region_list_user_old_offline (AD3-AD12 vs AD13标红项): {region_list_user_old_offline}")

        # 返回所有需要的变量
        return (
            gmv_new_member_offline_u13, gmv_new_member_offline_ratio_v13,
            gmv_old_member_offline_ae13, gmv_old_member_offline_ratio_af13,
            gmv_new_member_online_u19, gmv_new_member_online_ratio_v19,
            gmv_old_member_online_ae19, gmv_old_member_online_ratio_af19,
            user_new_offline_p13, user_new_offline_ratio_r13,
            user_old_offline_ac13, user_old_offline_ratio_ad13,
            user_new_online_p19, user_new_online_ratio_r19,
            user_old_online_ac19, user_old_online_ratio_ad19,
            region_list_gmv_new_member_offline, region_list_gmv_old_member_offline,
            region_list_user_new_offline, region_list_user_old_offline
        )

    except Exception as e:
        print(f"\n❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        # 确保Excel进程正确关闭
        if wb:
            try:
                wb.close()
            except:
                pass
        if app:
            try:
                app.display_alerts = True
                app.screen_updating = True
                app.quit()
            except:
                pass


def screenshot_value_2(excel_file_path, sheet_name, screenshot_putout):
    """封装函数，保持原有调用方式兼容"""
    return excel_range_to_image_with_validation(excel_file_path, sheet_name, screenshot_putout)


if __name__ == "__main__":
    # 测试配置
    file_path = "data.xlsx"  # 确保路径正确
    sheet = "会员运营指标_MTD"  # 确保工作表名正确
    output = "新老会员截图.png"  # 输出路径

    # 调用函数并接收返回值
    result = excel_range_to_image_with_validation(file_path, sheet, output)

    # 打印返回值（可选）
    print("\n✅ 函数执行完成，返回值数量：", len(result))