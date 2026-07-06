

import re

def etl_list_to_text(original_list):

    # 原始列表
    # original_list = ['可隆-东北(150%)', '可隆-华西(130%)', '可隆-华南(119%)', '可隆-安徽(162%)']
    # # 新增负数测试项（验证括号保留+负号逻辑）
    # # original_list.append('可隆-华北(-5%)')

    processed_list = []

    # 正则表达式：匹配括号内的百分比数字（支持正负号）
    # 匹配规则：\( 匹配左括号，([-+]?\d+) 匹配可选的正负号+数字，% 匹配百分号，\) 匹配右括号
    pattern = re.compile(r'\(([-+]?\d+)%\)')

    for item in original_list:
        # 第一步：去除固定前缀"可隆-"
        without_prefix = item.replace('可隆-', '')

        # 第二步：提取并处理百分比（保留括号）
        match = pattern.search(without_prefix)
        if match:
            # 提取括号内的数字（字符串转整数）
            num = int(match.group(1))
            # 处理符号：正数加+，负数/0保持原符号，且保留括号
            if num > 0:
                new_percent = f'(+{num}%)'  # 关键修改：保留括号，仅在数字前加+
            else:
                new_percent = f'({num}%)'  # 负数/0直接保留括号和原符号
            # 替换原百分比部分
            processed_item = pattern.sub(new_percent, without_prefix)
            processed_list.append(processed_item)
        else:
            # 异常处理：若未匹配到百分比，保留去除前缀后的内容
            processed_list.append(without_prefix)

    # 第三步：转为顿号分隔的字符串
    result_str = '、'.join(processed_list)

    # 输出结果
    # print("处理后的字符串：", result_str)
    return result_str