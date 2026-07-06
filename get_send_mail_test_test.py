# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import base64
import smtplib
import re
import datetime
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.header import Header
import pandas as pd

# -------------------------- 公共配置（请根据实际情况修改）--------------------------
SMTP_SERVER = "smtp.qq.com"
SMTP_PORT = 465
SENDER_EMAIL = "2273302010@qq.com"
SENDER_PASSWORD = "kluxxufdewpydhjd"  # 授权码
# 统一日期（全局使用）
today = datetime.datetime.now()
year_month_day = today.strftime("%Y-%m-%d")
year = today.strftime("%Y")
month = today.strftime("%m")
day = today.strftime("%d")
yesterday = today - datetime.timedelta(days=1)
year_month_day_1 = yesterday.strftime("%Y-%m-%d")
day_1 = str(yesterday.day)
month_mtd = str(yesterday.month)

def load_email_list(excel_path="email_list.xlsx"):
    """读取Excel，返回 (收件人列表, 抄送列表)"""
    try:
        df = pd.read_excel(excel_path, sheet_name=0, dtype=str)
        # 清理列名：去除首尾空格
        df.columns = df.columns.str.strip()
        print("实际列名：", list(df.columns))  # 调试用

        receivers = []
        ccs = []
        # 使用可能的列名变体进行匹配
        receiver_col = next((col for col in df.columns if col.strip() == 'RECEIVER_EMAILS'), None)
        cc_col = next((col for col in df.columns if col.strip() == 'CC_EMAILS'), None)

        if receiver_col:
            for cell in df[receiver_col].dropna():
                emails = [e.strip() for e in str(cell).split(',') if e.strip()]
                receivers.extend(emails)
        else:
            print("警告：未找到 RECEIVER_EMAILS 列")

        if cc_col:
            for cell in df[cc_col].dropna():
                emails = [e.strip() for e in str(cell).split(',') if e.strip()]
                ccs.extend(emails)
        else:
            print("警告：未找到 CC_EMAILS 列")

        # 去重
        receivers = list(dict.fromkeys(receivers))
        ccs = list(dict.fromkeys(ccs))

        # 如果读取结果为空，则使用默认邮箱
        if not receivers:
            print("警告：收件人列表为空，将使用默认邮箱")
            receivers = ["2273302010@qq.com"]
        if not ccs:
            ccs = ["2273302010@qq.com"]

        return receivers, ccs
    except Exception as e:
        print(f"读取邮箱列表失败：{e}，将使用默认邮箱")
        return ["2273302010@qq.com"], ["2273302010@qq.com"]

RECEIVER_EMAILS, CC_EMAILS = load_email_list()

# ====================== 各部分的格式化函数（图片改为Base64内嵌）=======================

def image_to_data_url(image_path):
    """将图片文件转换为 Base64 的 Data URL（默认使用 PNG 格式）"""
    ext = os.path.splitext(image_path)[1].lower()
    mime_type = {
        '.png': 'image/png',
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.gif': 'image/gif',
        '.bmp': 'image/bmp'
    }.get(ext, 'image/png')  # 默认 PNG
    with open(image_path, 'rb') as f:
        data = base64.b64encode(f.read()).decode('utf-8')
    return f"data:{mime_type};base64,{data}"

# 第一部分
def part1_format_num_with_thousand_bold(num):
    try:
        num_int = int(num)
        formatted_num = f"{num_int:,}"
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">0</span>'

def part1_format_percent_with_color_bold(percent_str):
    try:
        percent_num = float(re.sub(r"%", "", percent_str))
        if percent_num > 0:
            sign = "+"
            color = "#008000"
        elif percent_num < 0:
            sign = "-"
            color = "#FF0000"
        else:
            sign = ""
            color = "#000000"
        abs_num = int(abs(percent_num))
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: #000000; font-weight: bold;">0%</span>'

def part1_format_text_bold(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{text}</span>'

def part1_format_normal_text(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{text}</span>'

def generate_part1_html(data):
    d = data['part1']
    img_data_url = image_to_data_url(d['image_path'])
    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.8;">
        <p style="margin: 0; padding: 0;">{normal_text_hi}</p>
        <p style="margin: 8px 0; padding: 0;">{normal_text_summary}</p>
        <p style="margin: 8px 0; padding: 0;">{normal_text_1}</p>
        <p style="margin: 8px 0 20px 0; padding: 0;">
          {normal_text_content}
          {gmv_num_total_offline_e14}元，同比{gmv_num_total_ratio_offline_f14}；其中会员销售达{gmv_num_member_offline_g14}元，同比{gmv_num_member_ratio_offline_h14}，{region_list_gmv_total_offline}同比增速低于线下整体；线上TTL销售达到{gmv_num_total_online_e20}元，同比{gmv_num_total_ratio_online_f20}；其中会员销售达{gmv_num_member_online_g20}元，同比{gmv_num_member_ratio_online_h20}，{region_list_gmv_total_online}同比增速低于线上整体；
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        normal_text_hi=part1_format_normal_text("Hi Sandra & Sharon,"),
        normal_text_summary=part1_format_normal_text(f"截至{year_month_day_1}的运营周报数据请参考附件，主要信息点概括如下:"),
        normal_text_1=part1_format_text_bold("一．整体表现"),
        normal_text_content=part1_format_normal_text(f"1. MTD截至{month_mtd}.{day_1}，线下TTL销售达到"),
        gmv_num_total_offline_e14=part1_format_num_with_thousand_bold(d['gmv_num_total_offline_e14']),
        gmv_num_total_ratio_offline_f14=part1_format_percent_with_color_bold(d['gmv_num_total_ratio_offline_f14']),
        gmv_num_member_offline_g14=part1_format_num_with_thousand_bold(d['gmv_num_member_offline_g14']),
        gmv_num_member_ratio_offline_h14=part1_format_percent_with_color_bold(d['gmv_num_member_ratio_offline_h14']),
        region_list_gmv_total_offline=part1_format_text_bold(d['region_list_gmv_total_offline']),
        gmv_num_total_online_e20=part1_format_num_with_thousand_bold(d['gmv_num_total_online_e20']),
        gmv_num_total_ratio_online_f20=part1_format_percent_with_color_bold(d['gmv_num_total_ratio_online_f20']),
        gmv_num_member_online_g20=part1_format_num_with_thousand_bold(d['gmv_num_member_online_g20']),
        gmv_num_member_ratio_online_h20=part1_format_percent_with_color_bold(d['gmv_num_member_ratio_online_h20']),
        region_list_gmv_total_online=part1_format_text_bold(d['region_list_gmv_total_online']),
        img_src=img_data_url
    )
    return html

# 第二部分
def part2_safe_convert_to_number(val):
    if val is None or val == "":
        return 0
    try:
        if isinstance(val, str) and "%" in val:
            return float(val.replace("%", ""))
        return float(val)
    except (ValueError, TypeError):
        return 0

def part2_format_number(num):
    num = part2_safe_convert_to_number(num)
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{int(num):,}</span>'

def part2_format_rate(rate_num):
    rate_num = part2_safe_convert_to_number(rate_num)
    if rate_num > 0:
        sign = "+"
        color = "#008000"
    elif rate_num < 0:
        sign = "-"
        color = "#FF0000"
    else:
        sign = ""
        color = "#000000"
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs(int(rate_num))}%</span>'

def part2_format_bold_text(text):
    if isinstance(text, list):
        text = "、".join(text) if text else "无"
    if not text:
        text = "无"
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{text}</span>'

def generate_part2_html(data):
    d = data['part2']
    img_data_url = image_to_data_url(d['image_path'])
    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.5;">
        <p style="font-family: 'Microsoft YaHei', sans-serif;">
          2.MTD截至{month}.{day}，线下新会员销售达到{gmv_new_member_offline}元，同比{gmv_new_member_offline_ratio}
          {bracket_start}{direct_operation}{region_list_gmv_new_member_offline}{growth_desc}{bracket_end}；
          老会员销售达到{gmv_old_member_offline}元，同比{gmv_old_member_offline_ratio}
          {bracket_start}{direct_operation}{region_list_gmv_old_member_offline}{growth_desc}{bracket_end}。
          线上新会员销售达{gmv_new_member_online}元，同比{gmv_new_member_online_ratio}，
          线上老会员销售达{gmv_old_member_online}元，同比{gmv_old_member_online_ratio}。
        </p>
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin-top: 16px;">
          MTD截至{month}.{day}，线下有效招新达{user_new_offline}人，同比{user_new_offline_ratio}
          {bracket_start}{direct_operation}{region_list_user_new_offline}{growth_desc}{bracket_end}；
          老会员消费人数{user_old_offline}，同比{user_old_offline_ratio}
          {bracket_start}{direct_operation}{region_list_user_old_offline}{growth_desc}{bracket_end}。
          线上有效招新达{user_new_online}人，同比{user_new_online_ratio}；
          老会员消费人数{user_old_online}人，同比{user_old_online_ratio}。
        </p>
        <img src="{img_src}" style="font-family: 'Microsoft YaHei', sans-serif; margin-top: 16px; width: auto; max-width: 100%; height: auto;"/>
      </body>
    </html>
    """
    html = template.format(
        month=month, day=day_1,
        gmv_new_member_offline=part2_format_number(d['gmv_new_member_offline_u14']),
        gmv_new_member_offline_ratio=part2_format_rate(d['gmv_new_member_offline_ratio_v14']),
        gmv_old_member_offline=part2_format_number(d['gmv_old_member_offline_ae14']),
        gmv_old_member_offline_ratio=part2_format_rate(d['gmv_old_member_offline_ratio_af14']),
        gmv_new_member_online=part2_format_number(d['gmv_new_member_online_u20']),
        gmv_new_member_online_ratio=part2_format_rate(d['gmv_new_member_online_ratio_v20']),
        gmv_old_member_online=part2_format_number(d['gmv_old_member_online_ae20']),
        gmv_old_member_online_ratio=part2_format_rate(d['gmv_old_member_online_ratio_af20']),
        user_new_offline=part2_format_number(d['user_new_offline_p14']),
        user_new_offline_ratio=part2_format_rate(d['user_new_offline_ratio_r14']),
        user_old_offline=part2_format_number(d['user_old_offline_ac14']),
        user_old_offline_ratio=part2_format_rate(d['user_old_offline_ratio_ad14']),
        user_new_online=part2_format_number(d['user_new_online_p20']),
        user_new_online_ratio=part2_format_rate(d['user_new_online_ratio_r20']),
        user_old_online=part2_format_number(d['user_old_online_ac20']),
        user_old_online_ratio=part2_format_rate(d['user_old_online_ratio_ad20']),
        direct_operation=part2_format_bold_text("直营中"),
        growth_desc=part2_format_bold_text("增幅低于线下整体"),
        bracket_start=part2_format_bold_text("（"),
        bracket_end=part2_format_bold_text("）"),
        region_list_gmv_new_member_offline=part2_format_bold_text(d['region_list_gmv_new_member_offline']),
        region_list_gmv_old_member_offline=part2_format_bold_text(d['region_list_gmv_old_member_offline']),
        region_list_user_new_offline=part2_format_bold_text(d['region_list_user_new_offline']),
        region_list_user_old_offline=part2_format_bold_text(d['region_list_user_old_offline']),
        img_src=img_data_url
    )
    return html

# 第三部分
def part3_format_number_with_bold(num):
    try:
        num = float(num) if "." in str(num) else int(num)
    except (ValueError, TypeError):
        num = 0
    formatted_num = f"{num:,}"
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'

def part3_format_rate_with_style(rate_str):
    rate_num = float(re.sub(r"%", "", rate_str))
    abs_num = int(abs(rate_num))
    if rate_num > 0:
        sign = "+"
        color = "#008000"
    elif rate_num < 0:
        sign = "-"
        color = "#FF0000"
    else:
        sign = ""
        color = "#000000"
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'

def part3_process_analysis_content(content):
    if not content:
        return ""
    pattern = r'([+-]?\d+)%'
    matches = re.findall(pattern, content)
    formatted_content = content
    for match in matches:
        original_str = f"{match}%"
        formatted_str = part3_format_rate_with_style(original_str)
        formatted_content = formatted_content.replace(original_str, formatted_str)
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{formatted_content}</span>'

def generate_part3_html(data):
    d = data['part3']
    img_data_url = image_to_data_url(d['image_path'])
    # 计算分析内容
    tag_number_num_gmv_offline_ratio_h13 = float(d['num_gmv_offline_ratio_h13'].replace("%", "")) / 100
    tag_number_num_user_offline_ratio_f13 = float(d['num_user_offline_ratio_f13'].replace("%", "")) / 100
    tag_number_num_avg_spend_offline_ratio_j13 = float(d['num_avg_spend_offline_ratio_j13'].replace("%", "")) / 100

    analysis_content = "销售额变化无明显单一驱动因素"
    if tag_number_num_gmv_offline_ratio_h13 > 0 and tag_number_num_user_offline_ratio_f13 > 0 and tag_number_num_avg_spend_offline_ratio_j13 > 0:
        analysis_content = f"销售额的上升主要由人数增长推动，人均消费同比{d['num_avg_spend_offline_ratio_j13']}"
    elif tag_number_num_gmv_offline_ratio_h13 > 0 and tag_number_num_user_offline_ratio_f13 < 0 and tag_number_num_avg_spend_offline_ratio_j13 > 0:
        analysis_content = f"销售额的上升主要由人均消费增长推动，人均消费同比{d['num_avg_spend_offline_ratio_j13']}"
    elif tag_number_num_gmv_offline_ratio_h13 > 0 and tag_number_num_user_offline_ratio_f13 > 0 and tag_number_num_avg_spend_offline_ratio_j13 < 0:
        analysis_content = f"销售额的上升主要由消费人数增长推动，消费人数同比{d['num_user_offline_ratio_f13']}"
    elif tag_number_num_gmv_offline_ratio_h13 < 0 and tag_number_num_user_offline_ratio_f13 < 0 and tag_number_num_avg_spend_offline_ratio_j13 < 0:
        analysis_content = f"销售额的下降主要由人数下降导致，人均消费同比{d['num_avg_spend_offline_ratio_j13']}"
    elif tag_number_num_gmv_offline_ratio_h13 < 0 and tag_number_num_user_offline_ratio_f13 > 0 and tag_number_num_avg_spend_offline_ratio_j13 < 0:
        analysis_content = f"销售额的下降主要由人均消费下降导致，人均消费同比{d['num_avg_spend_offline_ratio_j13']}"
    elif tag_number_num_gmv_offline_ratio_h13 < 0 and tag_number_num_user_offline_ratio_f13 < 0 and tag_number_num_avg_spend_offline_ratio_j13 > 0:
        analysis_content = f"销售额的下降主要由消费人数下降导致，消费人数同比{d['num_user_offline_ratio_f13']}"

    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.6;">
        <div style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; font-weight: bold; margin-bottom: 20px;">二．耀黑钻表现</div>
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin: 0;">
          1. 整体表现：线下整体耀黑钻消费人数{num_user_offline_e13}人，同比{num_user_offline_ratio_f13}；耀黑钻销售额{num_gmv_offline_g13}元，同比{num_gmv_offline_ratio_h13}，耀黑钻销售额同比下降或低于线下平均值的区域有：<span style="font-family: 'Microsoft YaHei', sans-serif; font-weight: bold;">{gmv_ttl_offline_red_list}</span>；{analysis_content}。线上耀黑钻消费人数{num_user_online_e19}，同比{num_user_online_ratio_f19}；耀黑钻销售额{num_gmv_online_g19}元，同比{num_gmv_online_ratio_h19}，耀黑钻销售额同比下降或低于线上平均值的渠道有：<span style="font-family: 'Microsoft YaHei', sans-serif; font-weight: bold;">{gmv_ttl_online_red_list}</span>；线上人均消费同比{num_avg_spend_online_ratio_j19}。
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        num_user_offline_e13=part3_format_number_with_bold(d['num_user_offline_e13']),
        num_user_offline_ratio_f13=part3_format_rate_with_style(d['num_user_offline_ratio_f13']),
        num_gmv_offline_g13=part3_format_number_with_bold(d['num_gmv_offline_g13']),
        num_gmv_offline_ratio_h13=part3_format_rate_with_style(d['num_gmv_offline_ratio_h13']),
        gmv_ttl_offline_red_list=d['gmv_ttl_offline_red_list'],
        analysis_content=part3_process_analysis_content(analysis_content),
        num_user_online_e19=part3_format_number_with_bold(d['num_user_online_e19']),
        num_user_online_ratio_f19=part3_format_rate_with_style(d['num_user_online_ratio_f19']),
        num_gmv_online_g19=part3_format_number_with_bold(d['num_gmv_online_g19']),
        num_gmv_online_ratio_h19=part3_format_rate_with_style(d['num_gmv_online_ratio_h19']),
        gmv_ttl_online_red_list=d['gmv_ttl_online_red_list'],
        num_avg_spend_online_ratio_j19=part3_format_rate_with_style(d['num_avg_spend_online_ratio_j19']),
        img_src=img_data_url
    )
    return html

# 第四部分
def part4_format_num_with_thousand_bold(num):
    try:
        num_int = int(num)
        formatted_num = f"{num_int:,}"
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">0</span>'

def part4_format_percent_with_color_bold(percent_str):
    try:
        percent_num = float(re.sub(r"%", "", percent_str))
        if percent_num > 0:
            sign = "+"
            color = "#008000"
        elif percent_num < 0:
            sign = "-"
            color = "#FF0000"
        else:
            sign = ""
            color = "#000000"
        abs_num = int(abs(percent_num))
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: #000000; font-weight: bold;">0%</span>'

def part4_format_text_bold(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{text}</span>'

def part4_format_normal_text(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{text}</span>'

def generate_part4_html(data):
    d = data['part4']
    img_data_url = image_to_data_url(d['image_path'])
    # 计算分析内容
    tag_user_num_shine_ratio_offline_t13 = float(d['user_num_shine_ratio_offline_t13'].replace("%", "")) / 100
    tag_gmv_num_shine_ratio_offline_v13 = float(d['gmv_num_shine_ratio_offline_v13'].replace("%", "")) / 100
    tag_gmv_avg_speed_shine_ratio_offline_x13 = float(d['gmv_avg_speed_shine_ratio_offline_x13'].replace("%", "")) / 100

    if tag_gmv_num_shine_ratio_offline_v13 > 0 and tag_user_num_shine_ratio_offline_t13 > 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 > 0:
        analysis_content = "销售额的上升主要由人数增长推动"
    elif tag_gmv_num_shine_ratio_offline_v13 > 0 and tag_user_num_shine_ratio_offline_t13 < 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 > 0:
        analysis_content = "销售额的上升主要由人均消费增长推动"
    elif tag_gmv_num_shine_ratio_offline_v13 > 0 and tag_user_num_shine_ratio_offline_t13 > 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 < 0:
        analysis_content = "销售额的上升主要由人数增长推动"
    elif tag_gmv_num_shine_ratio_offline_v13 < 0 and tag_user_num_shine_ratio_offline_t13 < 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 < 0:
        analysis_content = "销售额的下降主要由人数下降导致"
    elif tag_gmv_num_shine_ratio_offline_v13 < 0 and tag_user_num_shine_ratio_offline_t13 > 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 < 0:
        analysis_content = "销售额的下降主要由人均消费下降导致"
    elif tag_gmv_num_shine_ratio_offline_v13 < 0 and tag_user_num_shine_ratio_offline_t13 < 0 and tag_gmv_avg_speed_shine_ratio_offline_x13 > 0:
        analysis_content = "销售额的下降主要由人数下降导致"
    else:
        analysis_content = ""

    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.8;">
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin: 0; padding: 0;">
          2. 耀黑卡表现：线下耀黑卡消费人数{user_num_shine_offline_s13}人，同比{user_num_shine_ratio_offline_t13}；耀黑卡销售额{gmv_num_shine_offline_u13}元，同比{gmv_num_shine_ratio_offline_v13}，耀黑卡销售额同比下降或低于线下平均值的区域有：{region_list_gmv_shine_offline}；{analysis_content}。线上耀黑卡消费人数{user_num_shine_online_s19}，销售额{gmv_num_shine_online_u19}元，同比{gmv_num_shine_ratio_online_v19}。
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        user_num_shine_offline_s13=part4_format_num_with_thousand_bold(d['user_num_shine_offline_s13']),
        user_num_shine_ratio_offline_t13=part4_format_percent_with_color_bold(d['user_num_shine_ratio_offline_t13']),
        gmv_num_shine_offline_u13=part4_format_num_with_thousand_bold(d['gmv_num_shine_offline_u13']),
        gmv_num_shine_ratio_offline_v13=part4_format_percent_with_color_bold(d['gmv_num_shine_ratio_offline_v13']),
        region_list_gmv_shine_offline=part4_format_text_bold(d['region_list_gmv_shine_offline']),
        analysis_content=part4_format_normal_text(analysis_content),
        user_num_shine_online_s19=part4_format_num_with_thousand_bold(d['user_num_shine_online_s19']),
        gmv_num_shine_online_u19=part4_format_num_with_thousand_bold(d['gmv_num_shine_online_u19']),
        gmv_num_shine_ratio_online_v19=part4_format_percent_with_color_bold(d['gmv_num_shine_ratio_online_v19']),
        img_src=img_data_url
    )
    return html

# 第五部分
def part5_format_num_with_thousand_bold(num):
    try:
        num_int = int(num)
        formatted_num = f"{num_int:,}"
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">0</span>'

def part5_format_percent_with_color_bold(percent_str):
    try:
        percent_num = float(re.sub(r"%", "", percent_str))
        if percent_num > 0:
            sign = "+"
            color = "#008000"
        elif percent_num < 0:
            sign = "-"
            color = "#FF0000"
        else:
            sign = ""
            color = "#000000"
        abs_num = int(abs(percent_num))
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: #000000; font-weight: bold;">0%</span>'

def part5_format_text_bold(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{text}</span>'

def part5_format_normal_text(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{text}</span>'

def generate_part5_html(data):
    d = data['part5']
    img_data_url = image_to_data_url(d['image_path'])
    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.8;">
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin: 0; padding: 0;">
          {normal_text_prefix}
          线下黑卡消费人数{user_num_black_offline_ag13}人，同比{user_num_black_ratio_offline_ah13}；黑卡销售额{gmv_num_black_offline_ai13}元，同比{gmv_num_black_ratio_offline_aj13}，黑卡销售额同比下降或低于线下平均值的区域有：{region_list_gmv_black_offline}，线下渠道人均消费同比{gmv_avg_spend_black_ratio_offline_al13}；线上黑卡消费人数{user_num_black_online_ag19}人，同比{user_num_black_ratio_online_ah19}，销售额{gmv_num_black_online_ai19}元，同比{gmv_num_black_ratio_online_aj19}，黑卡销售额同比下降或低于线上平均值的渠道有：{region_list_gmv_black_online}；线上渠道人均消费同比{gmv_avg_spend_black_ratio_offline_al19}。
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        normal_text_prefix=part5_format_normal_text("3. 黑卡表现："),
        user_num_black_offline_ag13=part5_format_num_with_thousand_bold(d['user_num_black_offline_ag13']),
        user_num_black_ratio_offline_ah13=part5_format_percent_with_color_bold(d['user_num_black_ratio_offline_ah13']),
        gmv_num_black_offline_ai13=part5_format_num_with_thousand_bold(d['gmv_num_black_offline_ai13']),
        gmv_num_black_ratio_offline_aj13=part5_format_percent_with_color_bold(d['gmv_num_black_ratio_offline_aj13']),
        region_list_gmv_black_offline=part5_format_text_bold(d['region_list_gmv_black_offline']),
        gmv_avg_spend_black_ratio_offline_al13=part5_format_percent_with_color_bold(d['gmv_avg_spend_black_ratio_offline_al13']),
        user_num_black_online_ag19=part5_format_num_with_thousand_bold(d['user_num_black_online_ag19']),
        user_num_black_ratio_online_ah19=part5_format_percent_with_color_bold(d['user_num_black_ratio_online_ah19']),
        gmv_num_black_online_ai19=part5_format_num_with_thousand_bold(d['gmv_num_black_online_ai19']),
        gmv_num_black_ratio_online_aj19=part5_format_percent_with_color_bold(d['gmv_num_black_ratio_online_aj19']),
        region_list_gmv_black_online=part5_format_text_bold(d['region_list_gmv_black_online']),
        gmv_avg_spend_black_ratio_offline_al19=part5_format_percent_with_color_bold(d['gmv_avg_spend_black_ratio_offline_al19']),
        img_src=img_data_url
    )
    return html

# 第六部分
def part6_format_num_with_thousand_bold(num):
    try:
        num_int = int(num)
        formatted_num = f"{num_int:,}"
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">0</span>'

def part6_format_percent_with_color_bold(percent_str):
    try:
        percent_num = float(re.sub(r"%", "", percent_str))
        if percent_num > 0:
            sign = "+"
            color = "#008000"
        elif percent_num < 0:
            sign = "-"
            color = "#FF0000"
        else:
            sign = ""
            color = "#000000"
        abs_num = int(abs(percent_num))
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: #000000; font-weight: bold;">0%</span>'

def part6_format_text_bold(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{text}</span>'

def part6_format_normal_text(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{text}</span>'

def generate_part6_html(data):
    d = data['part6']
    img_data_url = image_to_data_url(d['image_path'])
    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.8;">
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin: 0; padding: 0;">
          {normal_text_prefix}
          线下钻卡消费人数{user_num_diamond_offline_au13}人，同比{user_num_diamond_ratio_offline_av13}；销售额{gmv_num_diamond_offline_aw13}元，同比{gmv_num_diamond_ratio_offline_ax13}，钻卡销售额同比下降或低于线下平均值的区域有：{region_list_gmv_diamond_offline}，线下渠道人均消费同比{gmv_avg_spend_diamond_ratio_offline_az13}；线上钻卡消费人数{user_num_diamond_online_au19}，同比{user_num_diamond_ratio_online_av19}；销售额{gmv_num_diamond_online_aw19}元，同比{gmv_num_diamond_ratio_online_ax19}，钻卡销售额同比下降或低于线上平均值的渠道有：{region_list_gmv_diamond_online}；线上渠道人均消费同比{gmv_avg_spend_diamond_ratio_offline_az19}。
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        normal_text_prefix=part6_format_normal_text("4. 钻卡表现："),
        user_num_diamond_offline_au13=part6_format_num_with_thousand_bold(d['user_num_diamond_offline_au13']),
        user_num_diamond_ratio_offline_av13=part6_format_percent_with_color_bold(d['user_num_diamond_ratio_offline_av13']),
        gmv_num_diamond_offline_aw13=part6_format_num_with_thousand_bold(d['gmv_num_diamond_offline_aw13']),
        gmv_num_diamond_ratio_offline_ax13=part6_format_percent_with_color_bold(d['gmv_num_diamond_ratio_offline_ax13']),
        region_list_gmv_diamond_offline=part6_format_text_bold(d['region_list_gmv_diamond_offline']),
        gmv_avg_spend_diamond_ratio_offline_az13=part6_format_percent_with_color_bold(d['gmv_avg_spend_diamond_ratio_offline_az13']),
        user_num_diamond_online_au19=part6_format_num_with_thousand_bold(d['user_num_diamond_online_au19']),
        user_num_diamond_ratio_online_av19=part6_format_percent_with_color_bold(d['user_num_diamond_ratio_online_av19']),
        gmv_num_diamond_online_aw19=part6_format_num_with_thousand_bold(d['gmv_num_diamond_online_aw19']),
        gmv_num_diamond_ratio_online_ax19=part6_format_percent_with_color_bold(d['gmv_num_diamond_ratio_online_ax19']),
        region_list_gmv_diamond_online=part6_format_text_bold(d['region_list_gmv_diamond_online']),
        gmv_avg_spend_diamond_ratio_offline_az19=part6_format_percent_with_color_bold(d['gmv_avg_spend_diamond_ratio_offline_az19']),
        img_src=img_data_url
    )
    return html

# 第七部分
def part7_format_num_with_thousand_bold(num):
    try:
        num_int = int(num)
        formatted_num = f"{num_int:,}"
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">{formatted_num}</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; font-weight: bold;">0</span>'

def part7_format_percent_with_color_bold(percent_str):
    try:
        percent_num = float(re.sub(r"%", "", percent_str))
        if percent_num > 0:
            sign = "+"
            color = "#008000"
        elif percent_num < 0:
            sign = "-"
            color = "#FF0000"
        else:
            sign = ""
            color = "#000000"
        abs_num = int(abs(percent_num))
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: {color}; font-weight: bold;">{sign}{abs_num}%</span>'
    except (ValueError, TypeError):
        return f'<span style="font-family: \'Microsoft YaHei\', sans-serif; color: #000000; font-weight: bold;">0%</span>'

def part7_format_normal_text(text):
    if not text:
        text = ""
    return f'<span style="font-family: \'Microsoft YaHei\', sans-serif;">{text}</span>'

def generate_part7_html(data):
    d = data['part7']
    img_data_url = image_to_data_url(d['image_path'])
    template = """
    <html>
      <body style="font-family: 'Microsoft YaHei', sans-serif; font-size: 14px; line-height: 1.8;">
        <p style="font-family: 'Microsoft YaHei', sans-serif; margin: 0; padding: 0;">
          {normal_text_prefix}
          线下金卡消费人数{user_num_gold_offline_bi13}人，同比{user_num_gold_ratio_offline_bj13}；金卡销售额{gmv_num_gold_offline_bk13}元，同比{gmv_num_gold_ratio_offline_bl13}。金卡人均消费{gmv_avg_spend_gold_offline_bm13}元，同比{gmv_avg_spend_gold_ratio_offline_bn13}。线上范围内，金卡消费人数{user_num_gold_online_bi19}，同比{user_num_gold_ratio_online_bj19}，销售额{gmv_num_gold_online_bk19}元，同比{gmv_num_gold_ratio_online_bl19}。人均消费同比{gmv_avg_spend_gold_ratio_online_bn19}。
        </p>
        <img src="{img_src}" style="width: auto; height: auto; margin-top: 20px;"/>
      </body>
    </html>
    """
    html = template.format(
        normal_text_prefix=part7_format_normal_text("5.金卡表现："),
        user_num_gold_offline_bi13=part7_format_num_with_thousand_bold(d['user_num_gold_offline_bi13']),
        user_num_gold_ratio_offline_bj13=part7_format_percent_with_color_bold(d['user_num_gold_ratio_offline_bj13']),
        gmv_num_gold_offline_bk13=part7_format_num_with_thousand_bold(d['gmv_num_gold_offline_bk13']),
        gmv_num_gold_ratio_offline_bl13=part7_format_percent_with_color_bold(d['gmv_num_gold_ratio_offline_bl13']),
        gmv_avg_spend_gold_offline_bm13=part7_format_num_with_thousand_bold(d['gmv_avg_spend_gold_offline_bm13']),
        gmv_avg_spend_gold_ratio_offline_bn13=part7_format_percent_with_color_bold(d['gmv_avg_spend_gold_ratio_offline_bn13']),
        user_num_gold_online_bi19=part7_format_num_with_thousand_bold(d['user_num_gold_online_bi19']),
        user_num_gold_ratio_online_bj19=part7_format_percent_with_color_bold(d['user_num_gold_ratio_online_bj19']),
        gmv_num_gold_online_bk19=part7_format_num_with_thousand_bold(d['gmv_num_gold_online_bk19']),
        gmv_num_gold_ratio_online_bl19=part7_format_percent_with_color_bold(d['gmv_num_gold_ratio_online_bl19']),
        gmv_avg_spend_gold_ratio_online_bn19=part7_format_percent_with_color_bold(d['gmv_avg_spend_gold_ratio_online_bn19']),
        img_src=img_data_url
    )
    return html

# ============================== 合并邮件并发送 ==============================
def send_combined_email(data=None):
    """
    发送合并邮件。如果不传入data，则使用内部定义的默认数据。
    """
    if data is None:
        # ====================== 第一部分：整体表现 ======================
        gmv_num_total_offline_e14 = 417010307
        gmv_num_total_ratio_offline_f14 = "198%"
        gmv_num_member_offline_g14 = 407807249
        gmv_num_member_ratio_offline_h14 = "199%"
        gmv_num_total_online_e20 = 104335876
        gmv_num_total_ratio_online_f20 = "198%"
        gmv_num_member_online_g20 = 23088251
        gmv_num_member_ratio_online_h20 = "38%"
        region_list_gmv_total_offline = "东北、华西、华南、安徽、西北"
        region_list_gmv_total_online = "天猫、抖音"
        image_path_1 = "总计数据截图.png"

        # ====================== 第二部分：新老会员表现 ======================
        gmv_new_member_offline_u14 = 185120310
        gmv_new_member_offline_ratio_v14 = "179%"
        gmv_old_member_offline_ae14 = 222686939
        gmv_old_member_offline_ratio_af14 = "219%"
        gmv_new_member_online_u20 = 12093556
        gmv_new_member_online_ratio_v20 = "31%"
        gmv_old_member_online_ae20 = 10994694
        gmv_old_member_online_ratio_af20 = "45%"
        user_new_offline_p14 = 54609
        user_new_offline_ratio_r14 = "152%"
        user_old_offline_ac14 = 67360
        user_old_offline_ratio_ad14 = "177%"
        user_new_online_p20 = 6393
        user_new_online_ratio_r20 = "26%"
        user_old_online_ac20 = 6211
        user_old_online_ratio_ad20 = "42%"
        region_list_gmv_new_member_offline = "东北(+133%)、华西(+99%)、华南(+82%)、安徽(+119%)、西北(+137%)"
        region_list_gmv_old_member_offline = "东北(+178%)、华西(+167%)、华南(+126%)、安徽(+200%)"
        region_list_user_new_offline = "东北(+118%)、华西(+71%)、华南(+63%)"
        region_list_user_old_offline = "东北(+150%)、华西(+130%)、华南(+119%)、安徽(+162%)"
        image_path_2 = "新老会员截图.png"

        # ====================== 第三部分：耀黑钻表现 ======================
        gmv_ttl_offline_red_list = "东北、华西、华南、安徽、西北"
        gmv_ttl_online_red_list = "天猫、抖音"
        num_user_offline_e13 = 25907
        num_user_offline_ratio_f13 = "179%"
        num_gmv_offline_g13 = 121367637
        num_gmv_offline_ratio_h13 = "240%"
        num_avg_spend_offline_ratio_j13 = "22%"
        num_user_online_e19 = 1525
        num_user_online_ratio_f19 = "57%"
        num_gmv_online_g19 = 3630308
        num_gmv_online_ratio_h19 = "65%"
        num_avg_spend_online_ratio_j19 = "5%"
        image_path_3 = "TTL耀黑钻卡.png"

        # ====================== 第四部分：耀黑卡表现 ======================
        user_num_shine_offline_s13 = 321
        user_num_shine_ratio_offline_t13 = "296%"
        gmv_num_shine_offline_u13 = 6406030
        gmv_num_shine_ratio_offline_v13 = "509%"
        gmv_avg_speed_shine_ratio_offline_x13 = "54%"
        region_list_gmv_shine_offline = "东北、华北、新疆"
        user_num_shine_online_s19 = 102
        gmv_num_shine_online_u19 = 574436
        gmv_num_shine_ratio_online_v19 = "49%"
        image_path_4 = "闪耀数据截图.png"

        # ====================== 第五部分：黑卡表现 ======================
        user_num_black_offline_ag13 = 769
        user_num_black_ratio_offline_ah13 = "186%"
        gmv_num_black_offline_ai13 = 5764623
        gmv_num_black_ratio_offline_aj13 = "351%"
        gmv_avg_spend_black_ratio_offline_al13 = "58%"
        user_num_black_online_ag19 = 56
        user_num_black_ratio_online_ah19 = "65%"
        gmv_num_black_online_ai19 = 226998
        gmv_num_black_ratio_online_aj19 = "27%"
        gmv_avg_spend_black_ratio_offline_al19 = "-23%"
        region_list_gmv_black_offline = "东北、华西、安徽、新疆、西北"
        region_list_gmv_black_online = "京东、天猫、抖音"
        image_path_5 = "黑卡数据截图.png"

        # ====================== 第六部分：钻卡表现 ======================
        user_num_diamond_offline_au13 = 24817
        user_num_diamond_ratio_offline_av13 = "177%"
        gmv_num_diamond_offline_aw13 = 109196984
        gmv_num_diamond_ratio_offline_ax13 = "228%"
        gmv_avg_spend_diamond_ratio_offline_az13 = "18%"
        user_num_diamond_online_au19 = 1367
        user_num_diamond_ratio_online_av19 = "51%"
        gmv_num_diamond_online_aw19 = 2828874
        gmv_num_diamond_ratio_online_ax19 = "73%"
        gmv_avg_spend_diamond_ratio_offline_az19 = "15%"
        region_list_gmv_diamond_offline = "东北、华西、华南、安徽、西北"
        region_list_gmv_diamond_online = "天猫、抖音"
        image_path_6 = "钻石数据截图.png"

        # ====================== 第七部分：金卡表现 ======================
        user_num_gold_offline_bi13 = 41889
        user_num_gold_ratio_offline_bj13 = "184%"
        gmv_num_gold_offline_bk13 = 169556778
        gmv_num_gold_ratio_offline_bl13 = "209%"
        gmv_avg_spend_gold_offline_bm13 = 4048
        gmv_avg_spend_gold_ratio_offline_bn13 = "9%"
        user_num_gold_online_bi19 = 2750
        user_num_gold_ratio_online_bj19 = "76%"
        gmv_num_gold_online_bk19 = 5499871
        gmv_num_gold_ratio_online_bl19 = "98%"
        gmv_avg_spend_gold_ratio_online_bn19 = "12%"
        image_path_7 = "金卡数据截图.png"

        data = {
            'part1': {
                'gmv_num_total_offline_e14': gmv_num_total_offline_e14,
                'gmv_num_total_ratio_offline_f14': gmv_num_total_ratio_offline_f14,
                'gmv_num_member_offline_g14': gmv_num_member_offline_g14,
                'gmv_num_member_ratio_offline_h14': gmv_num_member_ratio_offline_h14,
                'gmv_num_total_online_e20': gmv_num_total_online_e20,
                'gmv_num_total_ratio_online_f20': gmv_num_total_ratio_online_f20,
                'gmv_num_member_online_g20': gmv_num_member_online_g20,
                'gmv_num_member_ratio_online_h20': gmv_num_member_ratio_online_h20,
                'region_list_gmv_total_offline': region_list_gmv_total_offline,
                'region_list_gmv_total_online': region_list_gmv_total_online,
                'image_path': image_path_1
            },
            'part2': {
                'gmv_new_member_offline_u14': gmv_new_member_offline_u14,
                'gmv_new_member_offline_ratio_v14': gmv_new_member_offline_ratio_v14,
                'gmv_old_member_offline_ae14': gmv_old_member_offline_ae14,
                'gmv_old_member_offline_ratio_af14': gmv_old_member_offline_ratio_af14,
                'gmv_new_member_online_u20': gmv_new_member_online_u20,
                'gmv_new_member_online_ratio_v20': gmv_new_member_online_ratio_v20,
                'gmv_old_member_online_ae20': gmv_old_member_online_ae20,
                'gmv_old_member_online_ratio_af20': gmv_old_member_online_ratio_af20,
                'user_new_offline_p14': user_new_offline_p14,
                'user_new_offline_ratio_r14': user_new_offline_ratio_r14,
                'user_old_offline_ac14': user_old_offline_ac14,
                'user_old_offline_ratio_ad14': user_old_offline_ratio_ad14,
                'user_new_online_p20': user_new_online_p20,
                'user_new_online_ratio_r20': user_new_online_ratio_r20,
                'user_old_online_ac20': user_old_online_ac20,
                'user_old_online_ratio_ad20': user_old_online_ratio_ad20,
                'region_list_gmv_new_member_offline': region_list_gmv_new_member_offline,
                'region_list_gmv_old_member_offline': region_list_gmv_old_member_offline,
                'region_list_user_new_offline': region_list_user_new_offline,
                'region_list_user_old_offline': region_list_user_old_offline,
                'image_path': image_path_2
            },
            'part3': {
                'gmv_ttl_offline_red_list': gmv_ttl_offline_red_list,
                'gmv_ttl_online_red_list': gmv_ttl_online_red_list,
                'num_user_offline_e13': num_user_offline_e13,
                'num_user_offline_ratio_f13': num_user_offline_ratio_f13,
                'num_gmv_offline_g13': num_gmv_offline_g13,
                'num_gmv_offline_ratio_h13': num_gmv_offline_ratio_h13,
                'num_avg_spend_offline_ratio_j13': num_avg_spend_offline_ratio_j13,
                'num_user_online_e19': num_user_online_e19,
                'num_user_online_ratio_f19': num_user_online_ratio_f19,
                'num_gmv_online_g19': num_gmv_online_g19,
                'num_gmv_online_ratio_h19': num_gmv_online_ratio_h19,
                'num_avg_spend_online_ratio_j19': num_avg_spend_online_ratio_j19,
                'image_path': image_path_3
            },
            'part4': {
                'user_num_shine_offline_s13': user_num_shine_offline_s13,
                'user_num_shine_ratio_offline_t13': user_num_shine_ratio_offline_t13,
                'gmv_num_shine_offline_u13': gmv_num_shine_offline_u13,
                'gmv_num_shine_ratio_offline_v13': gmv_num_shine_ratio_offline_v13,
                'gmv_avg_speed_shine_ratio_offline_x13': gmv_avg_speed_shine_ratio_offline_x13,
                'region_list_gmv_shine_offline': region_list_gmv_shine_offline,
                'user_num_shine_online_s19': user_num_shine_online_s19,
                'gmv_num_shine_online_u19': gmv_num_shine_online_u19,
                'gmv_num_shine_ratio_online_v19': gmv_num_shine_ratio_online_v19,
                'image_path': image_path_4
            },
            'part5': {
                'user_num_black_offline_ag13': user_num_black_offline_ag13,
                'user_num_black_ratio_offline_ah13': user_num_black_ratio_offline_ah13,
                'gmv_num_black_offline_ai13': gmv_num_black_offline_ai13,
                'gmv_num_black_ratio_offline_aj13': gmv_num_black_ratio_offline_aj13,
                'gmv_avg_spend_black_ratio_offline_al13': gmv_avg_spend_black_ratio_offline_al13,
                'user_num_black_online_ag19': user_num_black_online_ag19,
                'user_num_black_ratio_online_ah19': user_num_black_ratio_online_ah19,
                'gmv_num_black_online_ai19': gmv_num_black_online_ai19,
                'gmv_num_black_ratio_online_aj19': gmv_num_black_ratio_online_aj19,
                'gmv_avg_spend_black_ratio_offline_al19': gmv_avg_spend_black_ratio_offline_al19,
                'region_list_gmv_black_offline': region_list_gmv_black_offline,
                'region_list_gmv_black_online': region_list_gmv_black_online,
                'image_path': image_path_5
            },
            'part6': {
                'user_num_diamond_offline_au13': user_num_diamond_offline_au13,
                'user_num_diamond_ratio_offline_av13': user_num_diamond_ratio_offline_av13,
                'gmv_num_diamond_offline_aw13': gmv_num_diamond_offline_aw13,
                'gmv_num_diamond_ratio_offline_ax13': gmv_num_diamond_ratio_offline_ax13,
                'gmv_avg_spend_diamond_ratio_offline_az13': gmv_avg_spend_diamond_ratio_offline_az13,
                'user_num_diamond_online_au19': user_num_diamond_online_au19,
                'user_num_diamond_ratio_online_av19': user_num_diamond_ratio_online_av19,
                'gmv_num_diamond_online_aw19': gmv_num_diamond_online_aw19,
                'gmv_num_diamond_ratio_online_ax19': gmv_num_diamond_ratio_online_ax19,
                'gmv_avg_spend_diamond_ratio_offline_az19': gmv_avg_spend_diamond_ratio_offline_az19,
                'region_list_gmv_diamond_offline': region_list_gmv_diamond_offline,
                'region_list_gmv_diamond_online': region_list_gmv_diamond_online,
                'image_path': image_path_6
            },
            'part7': {
                'user_num_gold_offline_bi13': user_num_gold_offline_bi13,
                'user_num_gold_ratio_offline_bj13': user_num_gold_ratio_offline_bj13,
                'gmv_num_gold_offline_bk13': gmv_num_gold_offline_bk13,
                'gmv_num_gold_ratio_offline_bl13': gmv_num_gold_ratio_offline_bl13,
                'gmv_avg_spend_gold_offline_bm13': gmv_avg_spend_gold_offline_bm13,
                'gmv_avg_spend_gold_ratio_offline_bn13': gmv_avg_spend_gold_ratio_offline_bn13,
                'user_num_gold_online_bi19': user_num_gold_online_bi19,
                'user_num_gold_ratio_online_bj19': user_num_gold_ratio_online_bj19,
                'gmv_num_gold_online_bk19': gmv_num_gold_online_bk19,
                'gmv_num_gold_ratio_online_bl19': gmv_num_gold_ratio_online_bl19,
                'gmv_avg_spend_gold_ratio_online_bn19': gmv_avg_spend_gold_ratio_online_bn19,
                'image_path': image_path_7
            }
        }

    # 生成各部分的HTML
    parts_html = [
        generate_part1_html(data),
        generate_part2_html(data),
        generate_part3_html(data),
        generate_part4_html(data),
        generate_part5_html(data),
        generate_part6_html(data),
        generate_part7_html(data)
    ]

    # 拼接所有HTML片段，每部分之间插入一个空行
    combined_html_parts = []
    for i, html in enumerate(parts_html):
        combined_html_parts.append(html)
        if i < len(parts_html) - 1:
            combined_html_parts.append('<p><br></p>')  # 空行

    # 添加结尾三行
    combined_html_parts.append('<p></p>')
    combined_html_parts.append('<p>以上</p>')
    combined_html_parts.append('<p>BR，</p>')
    combined_html_parts.append('<p>Vanky</p>')

    combined_html = '\n'.join(combined_html_parts)
    print("邮件组装成功，准备发送。。。。。")

    # 创建根邮件容器
    msg_root = MIMEMultipart('mixed')
    msg_root['From'] = SENDER_EMAIL
    msg_root['To'] = ", ".join(RECEIVER_EMAILS)
    if CC_EMAILS:
        msg_root['Cc'] = ", ".join(CC_EMAILS)
    msg_root['Subject'] = Header(f"【常规报告】CRM运营周报_{year}{month}{day}", 'utf-8')

    # 直接附加 HTML 正文（图片已内嵌）
    msg_root.attach(MIMEText(combined_html, 'html', 'utf-8'))

    # 添加Excel附件
    attachment_dir = "etl_data"
    if os.path.exists(attachment_dir) and os.path.isdir(attachment_dir):
        excel_files = [f for f in os.listdir(attachment_dir) if f.lower().endswith(('.xlsx', '.xls'))]
        if len(excel_files) == 0:
            print("警告：etl_data文件夹中没有找到Excel文件")
        else:
            for filename in excel_files:
                file_path = os.path.join(attachment_dir, filename)
                try:
                    with open(file_path, 'rb') as f:
                        part = MIMEApplication(f.read(), Name=filename)
                        part['Content-Disposition'] = f'attachment; filename="{filename}"'
                        msg_root.attach(part)
                    print(f"已添加附件：{filename}")
                except Exception as e:
                    print(f"添加附件 {filename} 失败：{e}")
    else:
        print(f"警告：文件夹 {attachment_dir} 不存在")

    # 发送邮件
    try:
        with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.sendmail(SENDER_EMAIL, RECEIVER_EMAILS + CC_EMAILS, msg_root.as_string())
            print(RECEIVER_EMAILS)
            print(CC_EMAILS)
        print("✅ 邮件发送成功！")
        return 1
    except Exception as e:
        print(f"❌ 邮件发送失败：{str(e)}")
        import traceback
        traceback.print_exc()
        return 2

if __name__ == "__main__":
    send_combined_email()