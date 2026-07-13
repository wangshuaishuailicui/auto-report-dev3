# -*- coding: utf-8 -*-
"""Excel 区域截图公共工具（兼容 Mac / Windows）。"""

import os
import time

import numpy as np
import xlwings as xw
from PIL import Image, ImageGrab


def create_excel_app(visible=True):
    app = xw.App(visible=visible, add_book=False)
    app.display_alerts = False
    app.screen_updating = True
    return app


def open_workbook(app, excel_path):
    return app.books.open(os.path.abspath(excel_path))


def prepare_sheet(wb, sheet_name, wait_seconds=3):
    sht = wb.sheets[sheet_name]
    sht.activate()
    time.sleep(wait_seconds)
    return sht


def close_excel(app, wb):
    if wb:
        try:
            wb.close()
        except Exception:
            pass
    if app:
        try:
            app.display_alerts = True
            app.screen_updating = True
            app.quit()
        except Exception:
            pass


def _to_rgb_image(img):
    if img.mode == 'RGB':
        return img
    if img.mode == 'RGBA':
        bg = Image.new('RGB', img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[3])
        return bg
    if img.mode == 'P':
        bg = Image.new('RGB', img.size, (255, 255, 255))
        bg.paste(img)
        return bg
    return img.convert('RGB')


def _capture_range_once(sht, range_addr):
    sht.activate()
    time.sleep(2)

    target_range = sht.range(range_addr)
    target_range.select()
    time.sleep(3)

    current_zoom = 100
    try:
        window = sht.api.Parent.Windows[0]
        current_zoom = window.Zoom
        window.Zoom = 100
        time.sleep(1)
    except Exception as e:
        print(f"缩放调整提示：{e}（不影响截图）")

    try:
        target_range.copy_picture(
            appearance='screen',
            format='picture',
            link=False,
        )
    except Exception:
        target_range.copy_picture(appearance='screen', format='bitmap')
    time.sleep(5)

    try:
        sht.api.Parent.Windows[0].Zoom = current_zoom
    except Exception:
        pass

    img = ImageGrab.grabclipboard()
    if img is None:
        raise RuntimeError(f"截取 {range_addr} 区域失败，剪贴板无图片")

    img = _to_rgb_image(img)

    img_np = np.array(img)
    if np.all(img_np == 0):
        raise RuntimeError(f"截取 {range_addr} 区域为全黑图片，请确保 Excel 窗口未被遮挡")

    return img


def capture_range(sht, range_addr, max_retries=3):
    last_error = None
    for attempt in range(1, max_retries + 1):
        try:
            return _capture_range_once(sht, range_addr)
        except RuntimeError as exc:
            last_error = exc
            if attempt < max_retries:
                print(f"截图重试 {attempt}/{max_retries - 1}：{range_addr}（{exc}）")
                time.sleep(2)
    raise last_error


def combine_images_horizontally(*images):
    if not images:
        raise ValueError("至少提供一张图片")
    new_width = sum(img.width for img in images)
    new_height = max(img.height for img in images)
    combined = Image.new('RGB', (new_width, new_height), color=(255, 255, 255))
    offset_x = 0
    for img in images:
        combined.paste(img, (offset_x, 0))
        offset_x += img.width
    return combined


def save_screenshot(img, output_path):
    img.save(
        output_path,
        format='PNG',
        quality=95,
        dpi=(150, 150),
        optimize=True,
    )
