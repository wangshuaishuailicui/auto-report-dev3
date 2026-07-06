# -*- coding: utf-8 -*-
"""
自动化报表程序入口
- 业务逻辑：get_start_run.py
- 日志窗口：test.py
"""
import os
import sys
import threading
import queue
import tkinter as tk
from tkinter import scrolledtext

import get_odds_and_ends
import get_data_etl
import get_data_from_excel
import get_send_mail_test_test


def get_app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def setup_runtime():
    app_dir = get_app_dir()
    os.chdir(app_dir)
    for folder in ('raw_data', 'analyze_data', 'etl_data', 'screenshot'):
        os.makedirs(folder, exist_ok=True)
    return app_dir


class QueueRedirector:
    def __init__(self, msg_queue, original_stdout=None):
        self.msg_queue = msg_queue
        self.original_stdout = original_stdout

    def write(self, text):
        if text:
            self.msg_queue.put(text)
        if self.original_stdout:
            self.original_stdout.write(text)

    def flush(self):
        if self.original_stdout:
            self.original_stdout.flush()


class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("自动化报表 - 运行日志")
        self.root.geometry("800x500")
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.text_area = scrolledtext.ScrolledText(
            self.root, wrap=tk.WORD, state='normal', font=('Menlo', 11)
        )
        self.text_area.pack(expand=True, fill='both', padx=8, pady=8)

        self.msg_queue = queue.Queue()
        self.original_stdout = sys.stdout
        sys.stdout = QueueRedirector(self.msg_queue, self.original_stdout)

        self.poll_queue()
        self.start_backend_task()

    def start_backend_task(self):
        def task():
            try:
                run()
            except Exception as e:
                print(f"程序运行出错: {e}")
            finally:
                self.msg_queue.put(None)

        threading.Thread(target=task, daemon=True).start()

    def poll_queue(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                if msg is None:
                    self.text_area.insert(tk.END, "\n[程序运行完毕]\n")
                    self.text_area.see(tk.END)
                    break
                self.text_area.insert(tk.END, msg)
                self.text_area.see(tk.END)
        except queue.Empty:
            pass
        self.root.after(100, self.poll_queue)

    def on_closing(self):
        sys.stdout = self.original_stdout
        self.root.destroy()

    def run(self):
        self.root.mainloop()


def run():
    print("程序启动开始作业")
    print(f"工作目录: {os.getcwd()}")

    print("清空文件夹中的历史数据")
    target_folders = [
        "./analyze_data",
        "./etl_data",
        "./screenshot"
    ]
    result_mark = get_odds_and_ends.clear_multiple_folders(target_folders)
    if result_mark == 1:
        print("数据删除完毕，开始下载新数据")
    else:
        print("数据删除过程遇到部分问题，程序执行停止")
        return

    print("开始处理 raw_data 中的 Excel 数据")
    result_mark = get_data_etl.data_etl_total()
    if result_mark == 1:
        print("数据处理完毕，开始分析数据")
    else:
        print("数据处理过程遇到部分问题，程序执行停止")
        return

    data = get_data_from_excel.data_from_excel()
    if not data:
        print("数据分析失败，程序执行停止")
        return

    print("所有的数据获取成功，现在进入组装邮件阶段")
    result_mark = get_send_mail_test_test.send_combined_email(data)
    if result_mark == 1:
        print("邮件发送成功。。。。程序结束")
    else:
        print("邮件发送失败。。。。需要检查")


if __name__ == '__main__':
    setup_runtime()
    App().run()
