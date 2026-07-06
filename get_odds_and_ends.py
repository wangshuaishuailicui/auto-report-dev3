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
    :return: 1 成功，2 失败
    """
    if not os.path.exists(folder_path):
        print(f"⚠️  文件夹不存在，已自动创建：{folder_path}")
        os.makedirs(folder_path, exist_ok=True)
        return 1

    forbidden_paths = ["/", "C:\\", "D:\\", os.path.expanduser("~")]
    for forbidden in forbidden_paths:
        if folder_path.startswith(forbidden) and folder_path != forbidden:
            print(f"❌ 禁止操作：{folder_path} 属于系统关键路径，避免误删！")
            return 2

    has_error = False
    for item_name in os.listdir(folder_path):
        item_path = os.path.join(folder_path, item_name)

        try:
            if os.path.isfile(item_path) or os.path.islink(item_path):
                os.remove(item_path)
                print(f"✅ 删除文件：{item_path}")
            elif os.path.isdir(item_path):
                if clear_folder(item_path) == 2:
                    has_error = True
                os.rmdir(item_path)
                print(f"✅ 删除空文件夹：{item_path}")
        except Exception as e:
            has_error = True
            print(f"❌ 处理 {item_path} 失败：{str(e)}")

    return 2 if has_error else 1


def clear_multiple_folders(folder_list):
    """
    批量清空多个文件夹（直接执行，无确认提示）
    :param folder_list: 文件夹路径列表
    """
    has_error = False
    for folder in folder_list:
        print(f"\n开始清空文件夹：{folder}")
        if clear_folder(folder) != 1:
            has_error = True

    if has_error:
        print("\n⚠️ 部分文件夹清空遇到问题")
        return 2

    print("\n🎉 所有指定文件夹清空操作完成！")
    return 1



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