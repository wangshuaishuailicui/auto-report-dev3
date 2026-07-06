# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""


import os
import shutil


def clear_folder(folder_path):
    """
    清空指定文件夹内的所有文件和空文件夹（保留非空文件夹结构）
    :param folder_path: 要清空的文件夹路径
    """
    # 安全校验：文件夹不存在则提示并返回
    if not os.path.exists(folder_path):
        print(f"⚠️  文件夹不存在：{folder_path}")
        return

    # 安全校验：避免误删系统关键路径（可根据需要添加更多禁止路径）
    forbidden_paths = ["/", "C:\\", "D:\\", os.path.expanduser("~")]
    for forbidden in forbidden_paths:
        if folder_path.startswith(forbidden) and folder_path != forbidden:
            print(f"❌ 禁止操作：{folder_path} 属于系统关键路径，避免误删！")
            return

    # 遍历文件夹内的所有项
    for item_name in os.listdir(folder_path):
        item_path = os.path.join(folder_path, item_name)

        try:
            # 如果是文件/快捷方式，直接删除
            if os.path.isfile(item_path) or os.path.islink(item_path):
                os.remove(item_path)
                print(f"✅ 删除文件：{item_path}")
            # 如果是文件夹，递归清空后删除空文件夹（可选：注释则保留子文件夹结构）
            elif os.path.isdir(item_path):
                # 递归清空子文件夹
                clear_folder(item_path)
                # 删除空的子文件夹（如需保留子文件夹结构，注释这行）
                os.rmdir(item_path)
                print(f"✅ 删除空文件夹：{item_path}")
        except Exception as e:
            print(f"❌ 处理 {item_path} 失败：{str(e)}")


def clear_multiple_folders(folder_list):
    """
    批量清空多个文件夹（直接执行，无确认提示）
    :param folder_list: 文件夹路径列表
    """
    # 关键修改：删除确认提示逻辑，直接遍历清空
    # 遍历并清空每个文件夹
    try :
        for folder in folder_list:
            print(f"\n开始清空文件夹：{folder}")
            clear_folder(folder)
        print("\n🎉 所有指定文件夹清空操作完成！")
        return 1
    except :
        return 2



if __name__ == "__main__":
    # 定义你要清空的四个文件夹路径（替换为实际路径）
    target_folders = [
        "./analyze_data",
        "./etl_data",
        "./raw_data",
        "./screenshot"
        # 示例：Windows路径 "C:\\data\\folder1"，Mac/Linux路径 "/Users/xxx/folder1"
    ]

    # 执行批量清空（直接执行，无确认）
    clear_multiple_folders(target_folders)