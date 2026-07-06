# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import get_odds_and_ends
import get_data_etl
import get_data_from_excel
import get_send_mail_test_test
import sys

def run():
     print("程序启动开始作业")
     #第一步，清除历史数据
     print("清空文件夹中的历史数据")
     target_folders = [
         "./analyze_data",
         "./etl_data",
         "./screenshot"
     ]
     result_mark = get_odds_and_ends.clear_multiple_folders(target_folders)
     if result_mark == 1:
         print("数据删除完毕，开始下载新数据")
     else :
         print("数据删除过程遇到部分问题，程序执行停止")
         sys.exit(0)

     #这一步是爬虫爬取数据，现在缺失，暂时没有

     print("开始处理 raw_data 中的 Excel 数据")
     result_mark = get_data_etl.data_etl_total()
     if result_mark ==1:
         print("数据处理完毕，开始分析数据")
     else:
         print("数据处理过程遇到部分问题，程序执行停止")
         sys.exit(0)
     data = get_data_from_excel.data_from_excel()
     if not data:
         print("数据分析失败，程序执行停止")
         sys.exit(0)

     print("所有的数据获取成功，现在进入组装邮件阶段")
     result_mark = get_send_mail_test_test.send_combined_email(data)
     if result_mark == 1:
         print("邮件发送成功。。。。程序结束")
     else :
         print("邮件发送失败。。。。需要检查")


if __name__ == '__main__':
    run()