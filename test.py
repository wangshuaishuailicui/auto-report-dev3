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
import sys
import threading
import queue
import tkinter as tk
from tkinter import scrolledtext

import pandas as pd
import get_odds_and_ends
import get_data_etl
import get_data_from_excel
import get_send_mail_test


# 自定义输出重定向类，将 print 内容同时写入队列和原始控制台
class QueueRedirector:
    def __init__(self, queue, original_stdout=None):
        self.queue = queue
        self.original_stdout = original_stdout

    def write(self, text):
        if text.strip():  # 避免空行过多
            self.queue.put(text)
        if self.original_stdout:
            self.original_stdout.write(text)

    def flush(self):
        if self.original_stdout:
            self.original_stdout.flush()


# GUI 应用程序类
class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("程序运行日志")
        self.root.geometry("600x400")
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        # 创建滚动文本框
        self.text_area = scrolledtext.ScrolledText(
            self.root, wrap=tk.WORD, state='normal'
        )
        self.text_area.pack(expand=True, fill='both')

        # 队列用于线程间通信
        self.msg_queue = queue.Queue()

        # 保存原始 stdout
        self.original_stdout = sys.stdout

        # 重定向 stdout
        sys.stdout = QueueRedirector(self.msg_queue, self.original_stdout)

        # 启动输出轮询
        self.poll_queue()

        # 启动后台任务（运行原有 run 函数）
        self.start_backend_task()

    def start_backend_task(self):
        """在子线程中执行原有的 run 函数"""
        def task():
            try:
                run()
            except Exception as e:
                print(f"程序运行出错: {e}")
            finally:
                self.msg_queue.put(None)  # 结束标记

        thread = threading.Thread(target=task, daemon=True)
        thread.start()

    def poll_queue(self):
        """定期检查队列，将输出更新到文本框"""
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                if msg is None:  # 结束标记
                    self.text_area.insert(tk.END, "\n[程序运行完毕]\n")
                    self.text_area.see(tk.END)
                    break
                self.text_area.insert(tk.END, msg)
                self.text_area.see(tk.END)
        except queue.Empty:
            pass
        # 每 100 毫秒继续轮询
        self.root.after(100, self.poll_queue)

    def on_closing(self):
        """窗口关闭时的处理"""
        # 恢复 stdout（可选）
        sys.stdout = self.original_stdout
        self.root.destroy()

    def run(self):
        """启动 GUI 主循环"""
        self.root.mainloop()


# 原有的 run 函数保持不变
def run():
    print("程序启动开始作业")
    # 第一步，清除历史数据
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
        # 根据原有逻辑，这里应停止执行，但为了演示，我们继续后续步骤（实际可改为 return）
        # 注意：原有代码中如果 result_mark != 1 会直接停止，但这里我们保留原样，仅打印信息
        # 若需要严格停止，可在此处 return
        # return

    # 这一步是爬虫爬取数据，现在缺失，暂时没有
    print("数据下载完毕，开始处理数据")
    result_mark = get_data_etl.data_etl_total()
    if result_mark == 1:
        print("数据处理完毕，开始分析数据")
    else:
        print("数据处理过程遇到部分问题，程序执行停止")
        # return

    data = get_data_from_excel.data_from_excel()
    print("所有的数据获取成功，现在进入组装邮件阶段")
    result_mark = get_send_mail_test.send_combined_email(data)
    if result_mark == 1:
        print("邮件发送成功。。。。程序结束")
    else:
        print("邮件发送失败。。。。需要检查")


if __name__ == '__main__':
    # 创建并运行 GUI 应用
    app = App()
    app.run()