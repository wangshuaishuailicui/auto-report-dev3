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
        time.sleep(3)  # 确保窗口渲染完成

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

        # -------------------------- 读取指定单元格值并格式化 --------------------------
        # 整数类型（四舍五入）：BI13、BK13、BM13、BI18、BK18、BM18
        user_num_gold_offline_bi13 = safe_round_int(sht.range('BI13').value)
        gmv_num_gold_offline_bk13 = safe_round_int(sht.range('BK13').value)
        gmv_avg_spend_gold_offline_bm13 = safe_round_int(sht.range('BM13').value)
        user_num_gold_online_bi19 = safe_round_int(sht.range('BI18').value)
        gmv_num_gold_online_bk19 = safe_round_int(sht.range('BK18').value)
        gmv_avg_spend_gold_online_bm19 = safe_round_int(sht.range('BM18').value)

        # 百分比类型（还原格式）
        user_num_gold_ratio_offline_bj13 = safe_format_percent(sht.range('BJ13').value)
        gmv_num_gold_ratio_offline_bl13 = safe_format_percent(sht.range('BL13').value)
        gmv_avg_spend_gold_ratio_offline_bn13 = safe_format_percent(sht.range('BN13').value)
        user_num_gold_ratio_online_bj19 = safe_format_percent(sht.range('BJ18').value)
        gmv_num_gold_ratio_online_bl19 = safe_format_percent(sht.range('BL18').value)
        gmv_avg_spend_gold_ratio_online_bn19 = safe_format_percent(sht.range('BN18').value)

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

        # ---------- 执行截图（新区域：A1:D20 和 BI1:BV20）----------
        print("\n📸 开始截取图片...")
        img1 = capture_range(sht, "A1:D19")  # 第一个截图区域（A1、A19、D19、D1）
        img2 = capture_range(sht, "BI1:BV19")  # 第二个截图区域（BI1、BI19、BV19、BV1）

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
        # 异常返回默认值，保证返回长度一致
        return (0, "0%", 0, "0%", 0, "0%", 0, "0%", 0, "0%", 0, "0%")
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